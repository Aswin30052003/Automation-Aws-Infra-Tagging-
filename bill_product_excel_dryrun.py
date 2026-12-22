import csv
import os
import re
import boto3
import openpyxl
from botocore.exceptions import ClientError, BotoCoreError
from email.message import EmailMessage

EXCEL_FILE = "new tag values.xlsx"
OUTPUT_FILE = "bill_product_excel_dryrun.csv"

# Configure these environment variables before running:
# SES_SENDER_EMAIL = verified SES sender address
# TAGGING_REPORT_RECIPIENT = recipient (defaults to aswin.g@ei.study)
# SES_REGION = SES region (defaults to ap-south-1)
SES_SENDER_EMAIL = os.getenv("SES_SENDER_EMAIL", "").strip()
EMAIL_RECIPIENT = os.getenv("TAGGING_REPORT_RECIPIENT", "aswin.g@ei.study").strip()
SES_REGION = os.getenv("SES_REGION", "ap-south-1").strip()

REQUIRED_COLUMNS = [
    "Service Name", "Resource Type", "Region", "Resource ID", "Resource ARN",
    "Tag: Bill-Product", "Tag: Component_Type",
    "Tag: Environment_Type", "Tag: Name",
]
TAG_COLUMNS = {
    "Tag: Bill-Product": "Bill-Product",
    "Tag: Component_Type": "Component_Type",
    "Tag: Environment_Type": "Environment_Type",
    "Tag: Name": "Name",
}


def clean(value):
    return "" if value is None else str(value).strip()


def send_report_email(subject, body, attachment_path):
    """Send the CSV report through Amazon SES. Email errors do not delete the CSV."""
    if not SES_SENDER_EMAIL:
        print("[EMAIL NOT SENT] Set SES_SENDER_EMAIL to a verified SES sender.")
        return False
    try:
        message = EmailMessage()
        message["Subject"] = subject
        message["From"] = SES_SENDER_EMAIL
        message["To"] = EMAIL_RECIPIENT
        message.set_content(body)
        with open(attachment_path, "rb") as report_file:
            message.add_attachment(
                report_file.read(),
                maintype="text",
                subtype="csv",
                filename=os.path.basename(attachment_path),
            )
        ses = boto3.client("ses", region_name=SES_REGION)
        response = ses.send_raw_email(
            Source=SES_SENDER_EMAIL,
            Destinations=[EMAIL_RECIPIENT],
            RawMessage={"Data": message.as_bytes()},
        )
        print(f"[EMAIL SENT] MessageId: {response.get('MessageId', 'unknown')}")
        return True
    except (ClientError, BotoCoreError, OSError, Exception) as exc:
        print(f"[EMAIL FAILED] {exc}")
        return False


def get_current_tags(ec2, resource_type, resource_id):
    try:
        if resource_type == "Instance":
            response = ec2.describe_instances(InstanceIds=[resource_id])
            reservations = response.get("Reservations", [])
            if not reservations or not reservations[0].get("Instances"):
                return {}
            item = reservations[0]["Instances"][0]
            tag_list = item.get("Tags", [])
        elif resource_type == "Volume":
            response = ec2.describe_volumes(VolumeIds=[resource_id])
            items = response.get("Volumes", [])
            if not items:
                return {}
            tag_list = items[0].get("Tags", [])
        elif resource_type == "Snapshot":
            response = ec2.describe_snapshots(OwnerIds=["self"], SnapshotIds=[resource_id])
            items = response.get("Snapshots", [])
            if not items:
                return {}
            tag_list = items[0].get("Tags", [])
        elif resource_type == "Network Interface":
            response = ec2.describe_network_interfaces(NetworkInterfaceIds=[resource_id])
            items = response.get("NetworkInterfaces", [])
            if not items:
                return {}
            tag_list = items[0].get("TagSet", [])
        elif resource_type == "Subnet":
            response = ec2.describe_subnets(SubnetIds=[resource_id])
            items = response.get("Subnets", [])
            if not items:
                return {}
            tag_list = items[0].get("Tags", [])
        elif resource_type == "AMI":
            response = ec2.describe_images(Owners=["self"], ImageIds=[resource_id])
            items = response.get("Images", [])
            if not items:
                return {}
            tag_list = items[0].get("Tags", [])
        else:
            return None
        return {tag["Key"]: tag.get("Value", "") for tag in tag_list}
    except (ClientError, BotoCoreError) as exc:
        print(f"[ERROR] {resource_type} {resource_id}: {exc}")
        return None


def main():
    print("=" * 80)
    print("EXCEL BILL-PRODUCT TAGGING - DRY RUN")
    print("READ-ONLY: this script will not update AWS tags.")
    print("=" * 80)

    try:
        workbook = openpyxl.load_workbook(EXCEL_FILE, read_only=True, data_only=True)
        worksheet = workbook.active
        row_iter = worksheet.iter_rows(values_only=True)
        headers = [clean(v) for v in next(row_iter, [])]
    except Exception as exc:
        print(f"[ERROR] Unable to open Excel file '{EXCEL_FILE}': {exc}")
        raise SystemExit(1)

    missing = [col for col in REQUIRED_COLUMNS if col not in headers]
    if missing:
        print("[ERROR] Missing Excel columns: " + ", ".join(missing))
        workbook.close()
        raise SystemExit(1)

    index = {header: i for i, header in enumerate(headers)}
    output_headers = [
        "Excel Row", "Region", "Service Name", "Resource Type", "Resource ID",
        "Resource ARN", "Current Bill-Product", "Excel Bill-Product",
        "Excel Component_Type", "Excel Environment_Type", "Excel Name",
        "Status", "Reason",
    ]
    output_rows = []
    total = ready = already_correct = review = errors = skipped = 0

    for row_number, raw_row in enumerate(row_iter, start=2):
        values = [clean(v) for v in raw_row]
        if not any(values):
            continue
        total += 1
        service = values[index["Service Name"]]
        resource_type = values[index["Resource Type"]]
        region = values[index["Region"]]
        resource_id = values[index["Resource ID"]]
        arn = values[index["Resource ARN"]]
        desired = {
            aws_key: values[index[excel_col]]
            for excel_col, aws_key in TAG_COLUMNS.items()
            if values[index[excel_col]]
        }
        current_bill = ""
        status, reason = "", ""

        print(f"\n[{total}] row {row_number}: {region} | {service} | {resource_type} | {resource_id}")
        if not region or not resource_id:
            status, reason = "REVIEW_REQUIRED", "Missing Region or Resource ID"
            review += 1
        elif service.upper() != "EC2":
            status, reason = "SKIPPED", f"Service '{service}' is not supported by this EC2-only script"
            skipped += 1
        elif resource_type not in {"Instance", "Volume", "Snapshot", "Network Interface", "Subnet", "AMI"}:
            status, reason = "REVIEW_REQUIRED", f"Unsupported EC2 resource type: {resource_type}"
            review += 1
        else:
            try:
                ec2 = boto3.client("ec2", region_name=region)
                current = get_current_tags(ec2, resource_type, resource_id)
                if current is None:
                    status, reason = "ERROR", "Unable to read tags or unsupported resource type"
                    errors += 1
                else:
                    current_bill = current.get("Bill-Product", "")
                    differences = [
                        f"{key}: '{current.get(key, '')}' -> '{value}'"
                        for key, value in desired.items()
                        if current.get(key, "") != value
                    ]
                    if not differences:
                        status, reason = "ALREADY_CORRECT", "AWS tags already match the non-empty Excel tag values"
                        already_correct += 1
                    else:
                        status, reason = "READY_TO_APPLY", "; ".join(differences)
                        ready += 1
                    print(f"[{status}] {reason}")
            except Exception as exc:
                status, reason = "ERROR", str(exc)
                errors += 1
                print(f"[ERROR] {exc}")

        output_rows.append([
            row_number, region, service, resource_type, resource_id, arn,
            current_bill, desired.get("Bill-Product", ""),
            desired.get("Component_Type", ""), desired.get("Environment_Type", ""),
            desired.get("Name", ""), status, reason,
        ])

    workbook.close()
    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8") as report:
        writer = csv.writer(report)
        writer.writerow(output_headers)
        writer.writerows(output_rows)

    summary = (
        "Bill-Product tagging DRY-RUN report\n\n"
        f"Excel file: {EXCEL_FILE}\n"
        f"Rows checked: {total}\n"
        f"Ready to apply: {ready}\n"
        f"Already correct: {already_correct}\n"
        f"Review required: {review}\n"
        f"Errors: {errors}\n"
        f"Skipped: {skipped}\n\n"
        "NO AWS TAGS WERE UPDATED. This is a read-only comparison.\n"
        f"CSV report attached: {OUTPUT_FILE}\n"
    )
    print("\n" + "=" * 80)
    print(summary)
    print("=" * 80)
    send_report_email(
        f"[AWS Tagging DRY RUN] {ready} ready, {errors} errors",
        summary,
        OUTPUT_FILE,
    )


if __name__ == "__main__":
    main()
