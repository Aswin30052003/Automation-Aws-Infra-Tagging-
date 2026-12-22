import csv
import os
import re
import sys
import boto3
import openpyxl
from botocore.exceptions import ClientError, BotoCoreError
from email.message import EmailMessage

EXCEL_FILE = "new tag values.xlsx"
OUTPUT_FILE = "bill_product_excel_apply_report.csv"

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
SUPPORTED_RESOURCE_TYPES = {"Instance", "Volume", "Snapshot", "Network Interface", "Subnet", "AMI"}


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
    except Exception as exc:
        print(f"[EMAIL FAILED] {exc}")
        return False


def get_current_tags(ec2, resource_type, resource_id):
    try:
        if resource_type == "Instance":
            response = ec2.describe_instances(InstanceIds=[resource_id])
            items = response.get("Reservations", [])
            if not items or not items[0].get("Instances"):
                return None
            tag_list = items[0]["Instances"][0].get("Tags", [])
        elif resource_type == "Volume":
            response = ec2.describe_volumes(VolumeIds=[resource_id])
            items = response.get("Volumes", [])
            if not items:
                return None
            tag_list = items[0].get("Tags", [])
        elif resource_type == "Snapshot":
            response = ec2.describe_snapshots(OwnerIds=["self"], SnapshotIds=[resource_id])
            items = response.get("Snapshots", [])
            if not items:
                return None
            tag_list = items[0].get("Tags", [])
        elif resource_type == "Network Interface":
            response = ec2.describe_network_interfaces(NetworkInterfaceIds=[resource_id])
            items = response.get("NetworkInterfaces", [])
            if not items:
                return None
            tag_list = items[0].get("TagSet", [])
        elif resource_type == "Subnet":
            response = ec2.describe_subnets(SubnetIds=[resource_id])
            items = response.get("Subnets", [])
            if not items:
                return None
            tag_list = items[0].get("Tags", [])
        elif resource_type == "AMI":
            response = ec2.describe_images(Owners=["self"], ImageIds=[resource_id])
            items = response.get("Images", [])
            if not items:
                return None
            tag_list = items[0].get("Tags", [])
        else:
            return None
        return {tag["Key"]: tag.get("Value", "") for tag in tag_list}
    except (ClientError, BotoCoreError) as exc:
        print(f"[ERROR] Reading {resource_type} {resource_id}: {exc}")
        return None


def main():
    print("=" * 80)
    print("EXCEL BILL-PRODUCT TAGGING - APPLY")
    print("This script can modify AWS tags and will verify changes.")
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

    # Preflight: compare account IDs present in the Excel ARNs to active AWS identity.
    expected_accounts = set()
    for raw_row in row_iter:
        vals = [clean(v) for v in raw_row]
        if not any(vals):
            continue
        arn = vals[index["Resource ARN"]]
        match = re.match(r"^arn:[^:]+:[^:]*:[^:]*:(\d{12}):", arn)
        if match:
            expected_accounts.add(match.group(1))
    workbook.close()

    if expected_accounts:
        try:
            identity = boto3.client("sts").get_caller_identity()
            active_account = identity.get("Account", "")
            print(f"\nActive AWS account: {active_account}")
            print(f"Account(s) in Excel ARNs: {', '.join(sorted(expected_accounts))}")
            if expected_accounts != {active_account}:
                print("[ABORTED] Active AWS account does not match the account in the Excel ARN(s).")
                print("Switch to the intended account/role and run again. No tags were changed.")
                raise SystemExit(2)
        except (ClientError, BotoCoreError) as exc:
            print(f"[ABORTED] Could not verify active AWS account: {exc}")
            print("No tags were changed.")
            raise SystemExit(2)

    print("\nWARNING: this script WILL modify AWS tags.")
    confirmation = input("Type APPLY to continue: ").strip()
    if confirmation != "APPLY":
        print("Cancelled. NO AWS TAGS WERE UPDATED.")
        raise SystemExit(0)

    # Reopen workbook after preflight so processing starts at row 2.
    workbook = openpyxl.load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    worksheet = workbook.active
    row_iter = worksheet.iter_rows(values_only=True)
    headers = [clean(v) for v in next(row_iter, [])]
    index = {header: i for i, header in enumerate(headers)}

    output_headers = [
        "Excel Row", "Region", "Service Name", "Resource Type", "Resource ID",
        "Resource ARN", "Requested Bill-Product", "Requested Component_Type",
        "Requested Environment_Type", "Requested Name", "Status", "Reason",
    ]
    output_rows = []
    total = success = already_correct = failed = skipped = 0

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
        tags = {
            aws_key: values[index[excel_col]]
            for excel_col, aws_key in TAG_COLUMNS.items()
            if values[index[excel_col]]
        }
        status, reason = "", ""
        print(f"\nRow {row_number}: {region} | {service} | {resource_type} | {resource_id}")

        if not region or not resource_id:
            status, reason = "SKIPPED", "Missing Region or Resource ID"
            skipped += 1
        elif service.upper() != "EC2":
            status, reason = "SKIPPED", f"Service '{service}' is not supported by this EC2-only script"
            skipped += 1
        elif resource_type not in SUPPORTED_RESOURCE_TYPES:
            status, reason = "SKIPPED", f"Unsupported EC2 resource type: {resource_type}"
            skipped += 1
        elif not tags:
            status, reason = "SKIPPED", "No non-empty tag values supplied in Excel"
            skipped += 1
        else:
            try:
                ec2 = boto3.client("ec2", region_name=region)
                current = get_current_tags(ec2, resource_type, resource_id)
                if current is None:
                    status, reason = "FAILED", "Could not read resource/current tags; no update attempted"
                    failed += 1
                else:
                    differences = {
                        key: value for key, value in tags.items()
                        if current.get(key, "") != value
                    }
                    if not differences:
                        status, reason = "ALREADY_CORRECT", "All non-empty requested tag values already match"
                        already_correct += 1
                    else:
                        ec2.create_tags(
                            Resources=[resource_id],
                            Tags=[{"Key": key, "Value": value} for key, value in differences.items()],
                        )
                        # Verify the update by reading the resource tags again.
                        verified = get_current_tags(ec2, resource_type, resource_id)
                        if verified is not None and all(verified.get(k, "") == v for k, v in differences.items()):
                            status, reason = "UPDATED_AND_VERIFIED", "; ".join(
                                f"{key}='{value}'" for key, value in differences.items()
                            )
                            success += 1
                        else:
                            status, reason = "VERIFY_FAILED", "Update call returned, but one or more tags could not be verified"
                            failed += 1
            except Exception as exc:
                status, reason = "FAILED", str(exc)
                failed += 1
                print(f"[FAILED] {exc}")

        print(f"[{status}] {reason}")
        output_rows.append([
            row_number, region, service, resource_type, resource_id, arn,
            tags.get("Bill-Product", ""), tags.get("Component_Type", ""),
            tags.get("Environment_Type", ""), tags.get("Name", ""), status, reason,
        ])

    workbook.close()
    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8") as report:
        writer = csv.writer(report)
        writer.writerow(output_headers)
        writer.writerows(output_rows)

    summary = (
        "Bill-Product tagging APPLY report\n\n"
        f"Excel file: {EXCEL_FILE}\n"
        f"Rows processed: {total}\n"
        f"Updated and verified: {success}\n"
        f"Already correct: {already_correct}\n"
        f"Failed / verification failed: {failed}\n"
        f"Skipped: {skipped}\n\n"
        "Only EC2 resources in the supported resource-type list are processed by this script.\n"
        f"CSV report attached: {OUTPUT_FILE}\n"
    )
    print("\n" + "=" * 80)
    print(summary)
    print("=" * 80)
    send_report_email(
        f"[AWS Tagging APPLY] {success} updated, {failed} failed",
        summary,
        OUTPUT_FILE,
    )


if __name__ == "__main__":
    main()
