import boto3
import io
import logging
import json
import email
import zipfile
import xml.etree.ElementTree as ET
import csv
import openpyxl
from openpyxl.utils import column_index_from_string
from datetime import datetime

# AWS clients
s3 = boto3.client("s3")
sns_client = boto3.client("sns")

# Logging
logger = logging.getLogger()
logger.setLevel(logging.INFO)

# Config
CSV_BUCKET = "rollcall-s3-csv"
NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


# =========================
# New Logic
# =========================
#Idea, we take the first two files and make copies of them and place them inside the s3 bucket. 
#Then for NEW IT contractor report, we take the open and closed sheets and make copies of them and place them inside the s3 bucket.
def process_fileNEW(filename, file_content):
    try:
        if not filename.lower().endswith(".xlsx"):
            logger.info("Skipping unsupported file in process_fileNEW: %s", filename)
            return []

        timestamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        base_name = filename.rsplit(".", 1)[0]
        clean_base = base_name.split(" 2")[0].split("-2")[0].rstrip("- ")

        results = []

        #For NEW-IT Contractor report, split the two sheets into two seperate excel files Open and Closed
        if filename.startswith("NEW-IT Contractor-VG-Vendor Req Report"):
            for sheet in ("Open", "Closed"):
                logger.info("Processing sheet '%s' (NEW-IT) from: %s", sheet, filename)

                # Extract the sheet into a standalone XLSX
                sheet_bytes = extract_sheet_to_xlsx_bytes(file_content, sheet)
                if not sheet_bytes:
                    logger.warning("No rows or sheet '%s' not found in %s", sheet, filename)
                    continue

                xlsx_key = f"{clean_base}-{sheet}-{timestamp}.xlsx"
                s3.put_object(
                    Bucket=CSV_BUCKET,
                    Key=xlsx_key,
                    Body=sheet_bytes,
                    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                logger.info("Uploaded XLSX (NEW-IT): %s/%s", CSV_BUCKET, xlsx_key)
                results.append(xlsx_key)

            return results

        # Default behavior: create a timestamped copy of the incoming file in the CSV bucket
        copy_key = f"{clean_base}-copy-{timestamp}.xlsx"
        s3.put_object(
            Bucket=CSV_BUCKET,
            Key=copy_key,
            Body=file_content,
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        logger.info("Uploaded copy: %s/%s", CSV_BUCKET, copy_key)
        results.append(copy_key)
        return results

    except Exception as e:
        logger.error("Error in process_fileNEW %s: %s", filename, e)
        return []
    
def extract_sheet_to_xlsx_bytes(xlsx_bytes, sheet_name):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
        if sheet_name not in wb.sheetnames:
            return None

        src = wb[sheet_name]
        new_wb = openpyxl.Workbook()
        dst = new_wb.active
        dst.title = src.title

        # Copy cells with values and basic styles/number formats
        for row in src.iter_rows():
            for cell in row:
                # Determine column index safely
                col_idx = getattr(cell, 'col_idx', None)
                if col_idx is None:
                    try:
                        col_idx = column_index_from_string(cell.column)
                    except Exception:
                        continue

                dcell = dst.cell(row=cell.row, column=col_idx, value=cell.value)
                try:
                    dcell.number_format = cell.number_format
                    if getattr(cell, 'has_style', False):
                        dcell.font = cell.font
                        dcell.fill = cell.fill
                        dcell.border = cell.border
                        dcell.alignment = cell.alignment
                        dcell.protection = cell.protection
                except Exception:
                    pass

        # Copy column widths
        try:
            for col_letter, dim in src.column_dimensions.items():
                if dim.width is not None:
                    new_wb.active.column_dimensions[col_letter].width = dim.width
        except Exception:
            pass

        # Copy row heights
        try:
            for idx, dim in src.row_dimensions.items():
                if getattr(dim, 'height', None) is not None:
                    new_wb.active.row_dimensions[idx].height = dim.height
        except Exception:
            pass

        # Copy merged cells
        try:
            for merged in src.merged_cells.ranges:
                dst.merge_cells(str(merged))
        except Exception:
            pass

        # Freeze panes
        try:
            if src.freeze_panes:
                dst.freeze_panes = src.freeze_panes
        except Exception:
            pass

        buf = io.BytesIO()
        new_wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    except Exception as e:
        logger.error("Error extracting sheet %s: %s", sheet_name, e)
        return None




# =========================
# XLSX Parsing Helper
# =========================
def col_letter_to_index(col):
    index = 0
    for char in col:
        index = index * 26 + (ord(char.upper()) - ord('A') + 1)
    return index - 1

def parse_xlsx_to_rows(xlsx_bytes, sheet_name=None): #Issue is here
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as z:
        shared_strings = []

        # Load shared strings
        if "xl/sharedStrings.xml" in z.namelist():
            current_si_text = []
            for event, elem in ET.iterparse(z.open("xl/sharedStrings.xml"), events=("start", "end")):
                if event == "start" and elem.tag.endswith("}si"):
                    current_si_text = []
                elif event == "end" and elem.tag.endswith("}t"):
                    current_si_text.append(elem.text or "")
                elif event == "end" and elem.tag.endswith("}si"):
                    shared_strings.append("".join(current_si_text))
                elem.clear()

        # =========================
        # Read workbook.xml to get correct sheet order and rId mapping
        # =========================
        sheet_name_to_rid = {}
        rid_to_file = {}

        wb_xml = ET.parse(z.open("xl/workbook.xml"))
        wb_ns = {"ns": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        for sheet_elem in wb_xml.findall(".//ns:sheet", wb_ns):
            name = sheet_elem.attrib.get("name", "")
            rid  = sheet_elem.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", "")
            sheet_name_to_rid[name] = rid

        # Read workbook rels to map rId -> actual xml file
        rels_path = "xl/_rels/workbook.xml.rels"
        if rels_path in z.namelist():
            rels_xml = ET.parse(z.open(rels_path))
            for rel in rels_xml.findall(".//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"):
                rid_to_file[rel.attrib["Id"]] = "xl/" + rel.attrib["Target"].lstrip("/")

        # Pick the right sheet file
        if sheet_name and sheet_name in sheet_name_to_rid:
            rid = sheet_name_to_rid[sheet_name]
            sheet_file = rid_to_file.get(rid)
        else:
            # Default: first sheet in workbook order
            first_sheet_name = next(iter(sheet_name_to_rid))
            rid = sheet_name_to_rid[first_sheet_name]
            sheet_file = rid_to_file.get(rid)

        if not sheet_file or sheet_file not in z.namelist():
            logger.error(f"Sheet file not found: {sheet_file}")
            return []

        logger.info(f"Reading sheet file: {sheet_file}")

        # =========================
        # Parse the sheet rows (unchanged from original)
        # =========================
        rows = []
        current_row = {}
        max_col = 0

        for event, elem in ET.iterparse(z.open(sheet_file), events=("start", "end")):
            if event == "start" and elem.tag.endswith("row"):
                current_row = {}
                max_col = 0

            elif event == "end" and elem.tag.endswith("c"):
                ref = elem.attrib.get("r", "")
                col_letters = ''.join(filter(str.isalpha, ref))
                col_idx = col_letter_to_index(col_letters) if col_letters else 0

                value = ""
                cell_type = elem.attrib.get("t")
                v = elem.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")

                if v is not None:
                    if cell_type == "s":
                        idx = int(v.text)
                        value = shared_strings[idx] if idx < len(shared_strings) else ""
                    else:
                        value = v.text or ""
                elif cell_type == "inlineStr":
                    t_elem = elem.find(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                    value = t_elem.text if t_elem is not None else ""

                current_row[col_idx] = value
                max_col = max(max_col, col_idx)
                elem.clear()

            elif event == "end" and elem.tag.endswith("row"):
                full_row = [current_row.get(i, "") for i in range(max_col + 1)]
                rows.append(full_row)
                elem.clear()

        return rows

# =========================
# CSV Parsing
# =========================
def parse_csv_to_rows(csv_bytes):
    try:
        text = csv_bytes.decode("utf-8")
    except UnicodeDecodeError:
        text = csv_bytes.decode("latin1")

    reader = csv.reader(io.StringIO(text))
    return list(reader)


# =========================
# SNS Publisher
# =========================
def publish_to_sns(object_key: str):
    topic_arn = "arn:aws:sns:us-east-1:844905860028:dataReceived"

    message = {
        "status": "processed",
        "bucket": CSV_BUCKET,
        "retAddr": object_key
    }

    try:
        response = sns_client.publish(
            TopicArn=topic_arn,
            Message=json.dumps(message),
            Subject="New XLSX File Processed"
        )
        logger.info("Published SNS message: %s", response["MessageId"])

    except Exception as e:
        logger.error("Error publishing to SNS: %s", e)


# =========================
# File Processor
# =========================
SHEET_CONFIG = {
    "ES&F_GR&S Unfilled Requisition Report": [("Sheet1", None)],
    "GR&S Candidate Flow Weekly Report":      [("Sheet1", None)],
    "NEW-IT Contractor-VG-Vendor Req Report": [("Open", "Open"), ("Closed", "Closed")],
}

def process_file(filename, file_content):
    try:
        if not filename.lower().endswith(".xlsx"):
            logger.info("Skipping unsupported file: %s", filename)
            return []

        # Find matching sheet config
        sheet_config = None
        for prefix, config in SHEET_CONFIG.items():
            if filename.startswith(prefix):
                sheet_config = config
                break

        if sheet_config is None:
            logger.warning(f"No sheet config found for: {filename} — using first sheet")
            sheet_config = [(None, None)]

        results = []
        for sheet_name, suffix in sheet_config:
            logger.info(f"Processing sheet '{sheet_name}' from: {filename}")
            rows = parse_xlsx_to_rows(file_content, sheet_name=sheet_name)

            if not rows:
                logger.warning(f"No rows in sheet '{sheet_name}' of {filename}")
                continue

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet"
            for row in rows:
                ws.append(row)

            xlsx_buffer = io.BytesIO()
            wb.save(xlsx_buffer)
            xlsx_buffer.seek(0)

            timestamp = datetime.utcnow().strftime("%Y%m%d-%H%M%S-%f")
            base_name = filename.rsplit(".", 1)[0]
            suffix_str = f"-{suffix}" if suffix else ""
            clean_base = base_name.split(" 2")[0].split("-2")[0].rstrip("- ")
            xlsx_key = f"{clean_base}{suffix_str}-{timestamp}.xlsx"

            s3.put_object(
                Bucket=CSV_BUCKET,
                Key=xlsx_key,
                Body=xlsx_buffer.getvalue(),
                ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            logger.info(f"Uploaded XLSX: {CSV_BUCKET}/{xlsx_key}")
            results.append(xlsx_key)

        return results

    except Exception as e:
        logger.error("Error processing %s: %s", filename, e)
        return []
    


def wipe_buckets():
    s3_resource = boto3.resource("s3")
    bucket = s3_resource.Bucket("rollcall-s3-csv")
    bucket.objects.all().delete()


# =========================
# Lambda Handler
# =========================
def lambda_handler(event, context):
    # Delete all objects before putting news ones in it
    wipe_buckets()

    logger.info(f"Event received: {json.dumps(event, indent=2)}")
    sender_email =json.loads(json.loads(event["Records"][0]["body"])["Message"])["mail"]["source"]
    logger.info(f"Email source detected: {sender_email}")
    total_files = 0
    processed_files = []

    for record in event.get("Records", []):
        sns_message = record["body"]
        message = json.loads(sns_message)["Message"]
        mail_obj = json.loads(message)

        s3_info = mail_obj["receipt"]["action"]
        bucket_name = s3_info["bucketName"]
        object_key = s3_info["objectKey"]

        logger.info("Processing email: %s/%s", bucket_name, object_key)

        email_obj = s3.get_object(Bucket=bucket_name, Key=object_key)
        msg = email.message_from_binary_file(email_obj["Body"])

        for part in msg.walk():
            if "attachment" not in part.get("Content-Disposition", ""):
                continue
            if part.get_content_maintype() == "multipart":
                continue

            filename = part.get_filename()
            if not filename:
                continue

            file_content = part.get_payload(decode=True)
            total_files += 1

            results = process_fileNEW(filename, file_content)
            processed_files.extend(results)

            del file_content

    logger.info("Processed %d/%d files", len(processed_files), total_files)
    publish_to_sns(sender_email)

    return {
        "status": "success",
        "processed_files": processed_files,
        "total_files": total_files
    }