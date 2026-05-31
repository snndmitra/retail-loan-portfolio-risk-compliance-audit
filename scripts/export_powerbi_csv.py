"""Export Power BI-ready CSV files from the portfolio Excel workbook.

The workbook is an OOXML package, so this script uses only the Python standard
library. It mirrors the reporting logic in the Excel model and does not require
Excel, pandas, or openpyxl.
"""

from __future__ import annotations

import csv
import re
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "retail_loan_risk_compliance_PORTFOLIO_FIXED.xlsx"
OUTPUT_DIR = ROOT / "powerbi" / "data"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": MAIN_NS, "r": REL_NS}
EXCEL_EPOCH = datetime(1899, 12, 30)


def excel_date(value: str) -> date | None:
    if not value:
        return None
    try:
        return (EXCEL_EPOCH + timedelta(days=float(value))).date()
    except ValueError:
        try:
            return date.fromisoformat(value[:10])
        except ValueError:
            return None


def iso_date(value: str) -> str:
    parsed = excel_date(value)
    return parsed.isoformat() if parsed else ""


def number(value: str) -> float:
    cleaned = str(value or "").replace("INR ", "").replace(",", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def integer(value: str) -> int:
    return int(number(value))


def clean_text(value: str) -> str:
    return str(value or "").strip()


def proper(value: str) -> str:
    return clean_text(value).title()


def add_months(source: date, months: int) -> date:
    month_index = source.month - 1 + months
    year = source.year + month_index // 12
    month = month_index % 12 + 1
    month_end = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]
    return date(year, month, min(source.day, month_end))


class WorkbookReader:
    def __init__(self, workbook: Path) -> None:
        self.archive = ZipFile(workbook)
        workbook_xml = ET.fromstring(self.archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(self.archive.read("xl/_rels/workbook.xml.rels"))
        relation_map = {
            item.attrib["Id"]: item.attrib["Target"].lstrip("/")
            for item in relationships
        }
        self.sheet_paths = {
            sheet.attrib["name"]: relation_map[sheet.attrib[f"{{{REL_NS}}}id"]]
            for sheet in workbook_xml.find("m:sheets", NS)
        }

    def close(self) -> None:
        self.archive.close()

    @staticmethod
    def column_number(reference: str) -> int:
        column = re.match(r"[A-Z]+", reference).group(0)
        result = 0
        for character in column:
            result = result * 26 + ord(character) - 64
        return result

    @staticmethod
    def value(cell: ET.Element) -> str:
        if cell.attrib.get("t") == "inlineStr":
            node = cell.find("m:is", NS)
            return "".join(text.text or "" for text in node.iter(f"{{{MAIN_NS}}}t")) if node is not None else ""
        node = cell.find("m:v", NS)
        return node.text if node is not None else ""

    def matrix(self, sheet_name: str) -> list[list[str]]:
        root = ET.fromstring(self.archive.read(self.sheet_paths[sheet_name]))
        xml_rows = root.findall(".//m:sheetData/m:row", NS)
        if not xml_rows:
            return []
        matrix: list[list[str]] = []
        for row in xml_rows:
            cells = row.findall("m:c", NS)
            width = max((self.column_number(cell.attrib["r"]) for cell in cells), default=0)
            values = [""] * width
            for cell in cells:
                values[self.column_number(cell.attrib["r"]) - 1] = self.value(cell)
            matrix.append(values)
        return matrix

    def rows(self, sheet_name: str) -> list[dict[str, str]]:
        matrix = self.matrix(sheet_name)
        if not matrix:
            return []
        headers = matrix[0]
        return [
            {header: values[index] if index < len(values) else "" for index, header in enumerate(headers) if header}
            for values in matrix[1:]
        ]


def write_csv(name: str, rows: list[dict[str, object]]) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    target = OUTPUT_DIR / name
    headers = list(rows[0]) if rows else []
    with target.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=headers)
        writer.writeheader()
        writer.writerows(rows)
    print(f"{target.relative_to(ROOT)}: {len(rows)} rows")


def main() -> None:
    reader = WorkbookReader(WORKBOOK)
    try:
        controls = reader.matrix("00_Project_Control")
        reporting_date = excel_date(next(row[1] for row in controls if row[0] == "Project reporting date"))
        branches_raw = reader.rows("Branch_Master_Raw")
        customers_raw = reader.rows("Customer_Master_Raw")
        loans_raw = reader.rows("Loan_Accounts_Raw")
        cases_raw = reader.rows("KYC_AML_Cases_Raw")
        collateral_raw = reader.rows("Collateral_Valuation_Raw")
        collections_raw = reader.rows("Repayment_Collections_Raw")
        rules_raw = reader.rows("08_Risk_Rules")
    finally:
        reader.close()

    branches: list[dict[str, object]] = []
    branch_by_id: dict[str, dict[str, object]] = {}
    for row in branches_raw:
        branch_id = clean_text(row["Branch_ID"]).upper()
        branch = {
            "Branch_ID": branch_id,
            "Branch_Name": proper(row["Branch_Name"]),
            "City": proper(row["City"]),
            "State": proper(row["State"]),
            "Region": proper(row["Region"]) or "Missing",
            "Branch_Type": proper(row["Branch_Type"]),
            "Active_Flag": clean_text(row["Active_Flag"]).upper(),
        }
        branches.append(branch)
        branch_by_id.setdefault(branch_id, branch)

    customer_by_id: dict[str, dict[str, object]] = {}
    for row in customers_raw:
        customer_id = clean_text(row["Customer_ID"]).upper()
        risk = proper(row["Customer_Risk"]) or "Missing"
        last_updated = excel_date(row["KYC_Last_Updated"])
        months = {"High": 24, "Medium": 96, "Low": 120}.get(risk, 96)
        next_due = add_months(last_updated, months) if last_updated else None
        if not next_due:
            status = "MISSING"
        elif next_due <= reporting_date:
            status = "EXPIRED"
        elif next_due <= reporting_date + timedelta(days=30):
            status = "DUE SOON"
        else:
            status = "VALID"
        customer_by_id.setdefault(customer_id, {
            "Customer_Risk": risk,
            "KYC_Status": status,
        })

    collection_by_loan: dict[str, dict[str, object]] = defaultdict(lambda: {
        "Loan_ID": "",
        "Total_EMI_Due": 0.0,
        "Total_Collected": 0.0,
        "Bounce_Count": 0,
        "Partial_Count": 0,
        "PTP_Breach_Count": 0,
    })
    for row in collections_raw:
        loan_id = clean_text(row["Loan_ID"])
        summary = collection_by_loan[loan_id]
        summary["Loan_ID"] = loan_id
        summary["Total_EMI_Due"] += number(row["EMI_Amount_Due"])
        summary["Total_Collected"] += number(row["Amount_Collected"])
        status = proper(row["Collection_Status"])
        summary["Bounce_Count"] += status == "Bounced"
        summary["Partial_Count"] += status == "Partial"
        ptp_date = excel_date(row["PTP_Date"])
        due_date = excel_date(row["EMI_Due_Date"])
        collected = number(row["Amount_Collected"])
        breached = bool(ptp_date and due_date and ptp_date < due_date)
        breached = breached or bool(ptp_date and ptp_date < reporting_date and collected == 0)
        summary["PTP_Breach_Count"] += breached
    collection_rows: list[dict[str, object]] = []
    for summary in collection_by_loan.values():
        due = summary["Total_EMI_Due"]
        summary["Collection_Efficiency"] = round(summary["Total_Collected"] / due, 4) if due else 0
        collection_rows.append(summary)

    compliance_by_customer: dict[str, dict[str, int]] = defaultdict(lambda: {
        "AML_Open_Count": 0,
        "STR_Recommended_Count": 0,
    })
    compliance_cases: list[dict[str, object]] = []
    for row in cases_raw:
        customer_id = clean_text(row["Customer_ID"]).upper()
        case_type = clean_text(row["Case_Type"])
        case_status = clean_text(row["Case_Status"])
        compliance_by_customer[customer_id]["AML_Open_Count"] += case_type == "AML Alert" and case_status != "Closed"
        compliance_by_customer[customer_id]["STR_Recommended_Count"] += clean_text(row["STR_Recommended"]).upper() == "Y"
        compliance_cases.append({
            "Case_ID": row["Case_ID"],
            "Customer_ID": customer_id,
            "Loan_ID": clean_text(row["Loan_ID"]),
            "Case_Date": iso_date(row["Case_Date"]),
            "Case_Type": case_type,
            "Trigger": clean_text(row["Trigger"]),
            "Severity": clean_text(row["Severity"]),
            "Case_Status": case_status,
            "Resolution_Date": iso_date(row["Resolution_Date"]),
            "Regulatory_Indicator": clean_text(row["Regulatory_Indicator"]),
            "STR_Recommended": clean_text(row["STR_Recommended"]).upper(),
        })

    collateral_by_loan: dict[str, dict[str, object]] = {}
    for row in collateral_raw:
        loan_id = clean_text(row["Loan_ID"]).upper()
        expiry = excel_date(row["Insurance_Expiry"])
        collateral_by_loan.setdefault(loan_id, {
            "Market_Value": number(row["Market_Value"]),
            "Insurance_Status": "Expired" if expiry and expiry < reporting_date else "Valid",
            "Legal_Exception_Flag": "Exception" if clean_text(row["Legal_Clearance_Status"]) in {"Pending", "Exception"} else "Clear",
        })

    rules = {
        row["DPD_Bucket"]: {
            "Provision_Rate": number(row["Provision_Rate"]),
            "Default_Action": row["Default_Action"],
        }
        for row in rules_raw
    }
    model_rows: list[dict[str, object]] = []
    exceptions: list[dict[str, object]] = []
    for row in loans_raw:
        loan_id = clean_text(row["Loan_ID"]).upper()
        customer_id = clean_text(row["Customer_ID"]).upper()
        branch_id = clean_text(row["Branch_ID"]).upper()
        outstanding = number(row["Outstanding_Principal"])
        dpd = integer(row["DPD"])
        if dpd <= 0:
            bucket = "CURRENT"
        elif dpd <= 30:
            bucket = "SMA-0"
        elif dpd <= 60:
            bucket = "SMA-1"
        elif dpd <= 90:
            bucket = "SMA-2"
        else:
            bucket = "NPA"
        asset_class = "NPA" if dpd > 90 else "STANDARD"
        stage = "STAGE-1" if dpd <= 30 else "STAGE-2" if dpd <= 90 else "STAGE-3"
        customer = customer_by_id.get(customer_id, {"Customer_Risk": "Missing", "KYC_Status": "Missing"})
        branch = branch_by_id.get(branch_id, {"Region": "Missing"})
        collections = collection_by_loan.get(loan_id, {})
        compliance = compliance_by_customer.get(customer_id, {})
        collateral = collateral_by_loan.get(loan_id, {})
        credit_score = integer(row["Credit_Score"])
        market_value = collateral.get("Market_Value", 0)
        ltv = outstanding / market_value if market_value else 0
        insurance = collateral.get("Insurance_Status", "Missing")
        legal_flag = collateral.get("Legal_Exception_Flag", "Missing")
        provision_rate = rules[bucket]["Provision_Rate"]
        bounce_count = collections.get("Bounce_Count", 0)
        aml_open = compliance.get("AML_Open_Count", 0)
        risk_score = (
            (dpd > 90) * 40 + (dpd > 60) * 20 + (customer["KYC_Status"] == "EXPIRED") * 15
            + (aml_open > 0) * 20 + (bounce_count >= 2) * 10 + (credit_score < 600) * 15
            + (ltv > 0.85) * 10 + (legal_flag == "Exception") * 10
        )
        if asset_class == "NPA":
            action = "Recovery/NPA Review"
        elif customer["KYC_Status"] == "EXPIRED":
            action = "KYC Update Required"
        elif aml_open > 0:
            action = "Compliance Review"
        elif dpd > 30:
            action = "Collections Follow-up"
        elif ltv > 0.85:
            action = "Collateral Review"
        else:
            action = "Monitor"
        reasons = []
        if dpd > 30:
            reasons.append("DPD > 30")
        if customer["KYC_Status"] == "EXPIRED":
            reasons.append("KYC expired")
        if aml_open > 0:
            reasons.append("Open AML case")
        if risk_score >= 50:
            reasons.append("Risk score >= 50")
        if ltv > 0.85:
            reasons.append("High LTV")
        if legal_flag == "Exception":
            reasons.append("Legal exception")
        model = {
            "Report_Date": reporting_date.isoformat(),
            "Loan_ID": loan_id,
            "Customer_ID": customer_id,
            "Branch_ID": branch_id,
            "Product": proper(row["Product"]),
            "Outstanding_Num": round(outstanding, 2),
            "DPD_Num": dpd,
            "DPD_Bucket": bucket,
            "Asset_Class": asset_class,
            "Simplified_Stage": stage,
            "Customer_Risk": customer["Customer_Risk"],
            "KYC_Status": customer["KYC_Status"],
            "Branch_Region": branch["Region"],
            "Bounce_Count": bounce_count,
            "Partial_Count": collections.get("Partial_Count", 0),
            "PTP_Breach_Count": collections.get("PTP_Breach_Count", 0),
            "AML_Open_Count": aml_open,
            "STR_Recommended_Count": compliance.get("STR_Recommended_Count", 0),
            "Credit_Score": credit_score,
            "Market_Value": round(market_value, 2),
            "LTV": round(ltv, 4),
            "Insurance_Status": insurance,
            "Legal_Exception_Flag": legal_flag,
            "Provision_Rate": provision_rate,
            "Provision_Amount": round(outstanding * provision_rate, 2),
            "Risk_Score": risk_score,
            "Priority_Action": action,
            "Exception_Reason": "; ".join(reasons),
        }
        model_rows.append(model)
        if dpd > 30 or customer["KYC_Status"] == "EXPIRED" or aml_open > 0 or risk_score >= 50:
            exceptions.append(model)

    write_csv("branch_master.csv", branches)
    write_csv("collections_summary.csv", sorted(collection_rows, key=lambda item: item["Loan_ID"]))
    write_csv("kyc_aml_cases.csv", compliance_cases)
    write_csv("model_base.csv", model_rows)
    write_csv("exception_register.csv", exceptions)


if __name__ == "__main__":
    main()
