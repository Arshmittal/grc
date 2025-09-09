"""
Direct Word document generation utility.

Features:
- Load Agent 5-like JSON from:
  1) an input JSON file path, or
  2) a built-in minimal sample (if --use-sample is passed)
- Generate .docx files locally using PolicyDocumentGenerator
- Optionally upload to Google Drive (and convert to Google Docs)

Usage examples:
- python generate_docs_direct.py --input c:\path\to\agent5.json --output-dir c:\out\policies
- python generate_docs_direct.py --use-sample --no-drive
- python generate_docs_direct.py --input agent5.json
"""

import argparse
import datetime
import json
import logging
import os
import sys
from typing import Any, Dict, List, Optional, Tuple

from word_document_generator import (
    PolicyDocumentGenerator,
    GoogleDriveUploader,
)
from excel_report_generator import CyberSecurityExcelReportGenerator

logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
logger = logging.getLogger("generate_docs_direct")

from datetime import datetime

current_time = datetime.now()

def load_input_data(args: argparse.Namespace) -> Dict[str, Any]:
    """Load Agent 5-like JSON from file or use sample."""
    if args.input:
        path = args.input
        if not os.path.exists(path):
            raise FileNotFoundError(f"Input file not found: {path}")
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)

    if args.use_sample:
        # Richer sample to exercise both Word and Excel generators
        return {
            "policy_suite": {"suite_name": "Test Policy Suite"},
            "policy_documents": [
                {
                    "policy_name": "Access Control Policy",
                    "policy_id": "ACP-001",
                    "document_type": "Policy",
                    "owner": "CISO",
                    "version": "1.0",
                    "sections": [
                        {"title": "Purpose", "content": "Define access control requirements to protect information assets."},
                        {"title": "Scope", "content": "All employees, contractors, and third parties with access to company systems."},
                        {"title": "Policy Statements", "content": "Access is granted on a least-privilege basis and reviewed quarterly."},
                    ],
                    "appendices": [{"title": "Glossary", "items": ["Access", "Authentication", "Authorization"]}],
                },
                {
                    "policy_name": "Incident Response Policy",
                    "policy_id": "IRP-001",
                    "document_type": "Policy",
                    "owner": "SOC Lead",
                    "version": "1.0",
                    "sections": [
                        {"title": "Purpose", "content": "Establish a structured approach to detect, respond, and recover from security incidents."},
                        {"title": "Roles & Responsibilities", "content": "SOC, IT Ops, Legal, and Communications teams."},
                        {"title": "Response Phases", "content": "Preparation, Identification, Containment, Eradication, Recovery, Lessons Learned."},
                    ],
                    "appendices": [{"title": "Severity Matrix", "items": ["Low", "Medium", "High", "Critical"]}],
                },
            ],
            # Minimal structures that the Excel generator can showcase
            "parsed_output": {
                "extracted_data": {
                    "regulations": [
                        {
                            "name": "GDPR",
                            "abbreviation": "GDPR",
                            "enforcement_agency": "EDPB",
                            "key_requirements": ["Lawful basis", "Data subject rights", "Breach notification"],
                            "penalties": "Up to 4% of annual global turnover",
                            "compliance_deadline": "Ongoing",
                        }
                    ],
                    "frameworks": [
                        {
                            "name": "NIST CSF",
                            "version": "2.0",
                            "scope": "Identify, Protect, Detect, Respond, Recover",
                            "key_controls": ["Access Control", "Asset Management", "Incident Response"],
                            "industry_applicability": "All",
                            "certification_available": False,
                        }
                    ],
                    "maturity_controls": [
                        {"level": "Level 3 - Defined", "controls": ["Document procedures", "Train staff"]},
                        {"level": "Level 4 - Managed", "controls": ["Metrics collection", "Automated monitoring"]},
                        {"level": "Level 5 - Continuously Improving", "controls": ["Continuous feedback", "Adaptive controls"]},
                    ],
                }
            },
        }

    raise ValueError("No input provided. Use --input <file.json> or --use-sample")


def ensure_output_dir(base_dir: Optional[str], created_paths: List[str]) -> str:
    """Determine an output directory: use provided or infer from first created path."""
    if base_dir:
        os.makedirs(base_dir, exist_ok=True)
        return base_dir
    # If generator creates its own folder, return its directory from first file
    if created_paths:
        return os.path.dirname(created_paths[0])
    # Fallback
    out = os.path.abspath("Policy_Suite_Output")
    os.makedirs(out, exist_ok=True)
    return out


def upload_to_drive_if_enabled(local_dir: str, args: argparse.Namespace) -> Optional[Tuple[str, List[Dict[str, Any]]]]:
    if args.no_drive:
        logger.info("Drive upload disabled (--no-drive). Skipping upload.")
        return None
    try:
        folder_name = os.path.basename(local_dir)
        parent_id = args.drive_parent or os.getenv("GOOGLE_DRIVE_PARENT_FOLDER_ID")
        logger.info(f"Uploading .docx from '{local_dir}' to Google Drive folder '{folder_name}'...")
        uploader = GoogleDriveUploader(credentials_path=args.credentials)
        folder_id, uploaded_files = uploader.upload_directory(local_dir, folder_name=folder_name, parent_id=parent_id)
        logger.info(f"Drive folder ready: {folder_id}")
        if uploaded_files:
            logger.info("Uploaded files (Google Docs):")
            for f in uploaded_files:
                logger.info(f" - {f.get('name')} | id={f.get('id')} | webViewLink={f.get('webViewLink')}")
        else:
            logger.warning("No files uploaded to Drive (no .docx found?)")
        return folder_id, uploaded_files
    except Exception as e:
        logger.error(f"Drive upload failed: {e}")
        return None


def generate_documents(agent_data: Dict[str, Any], output_dir: Optional[str]) -> List[str]:
    generator = PolicyDocumentGenerator()
    # If output_dir is provided, generator will still create its own subfolder based on suite name and timestamp.
    # To force generation into a specific folder, we can pass that as output_path to the generator. Here we do that
    # to give the user deterministic placement when --output-dir is used.
    document_paths = generator.create_document_from_agent5_output(agent_data, output_path=output_dir)
    return document_paths


def generate_excel_report(agent_data: Dict[str, Any], output_dir: Optional[str], industry: str = "Generic", country: str = "Global") -> Optional[str]:
    """Generate an Excel report from the provided (or sample) data using the Excel generator."""
    try:
        excel_gen = CyberSecurityExcelReportGenerator()
        # Build a minimal agent_results list that the Excel generator expects
        # We'll map our sample parsed_output/extracted_data into Agent 1..5 style inputs
        extracted = agent_data.get("parsed_output", {}).get("extracted_data", {}) if isinstance(agent_data, dict) else {}
        agent_results = [
            {
                "agent_number": 1,
                "agent_role": "Regulatory Intelligence & Compliance",
                "parsed_output": {"extracted_data": {"regulations": extracted.get("regulations", [])}},
                "output": json.dumps(extracted.get("regulations", [])),
            },
            {
                "agent_number": 2,
                "agent_role": "Standards & Frameworks Mapping",
                "parsed_output": {"extracted_data": {"frameworks": extracted.get("frameworks", [])}},
                "output": json.dumps(extracted.get("frameworks", [])),
            },
            {
                "agent_number": 3,
                "agent_role": "Maturity Controls (Levels 3-5)",
                "parsed_output": {"extracted_data": {"maturity_controls": extracted.get("maturity_controls", [])}},
                "output": json.dumps(extracted.get("maturity_controls", [])),
            },
            # Stubs for Agents 4 and 5 to keep the summary consistent
            {"agent_number": 4, "agent_role": "Documentation & Evidence Requirements", "parsed_output": {}, "output": ""},
            {"agent_number": 5, "agent_role": "Policy Content Creation", "parsed_output": {}, "output": ""},
        ]

        # Determine output path
        os.makedirs(output_dir or ".", exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        suite_name = (agent_data.get("policy_suite", {}) or {}).get("suite_name", "Policy_Suite")
        base_name = f"Excel_Report_{suite_name.replace(' ', '_')}_{timestamp}.xlsx"
        path = os.path.join(output_dir or os.getcwd(), base_name)

        return excel_gen.create_comprehensive_report(agent_results, industry=industry, country=country, output_path=path)
    except Exception as e:
        logger.error(f"Excel report generation failed: {e}")
        return None


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate Word policy documents directly from Agent 5 JSON")
    src = parser.add_mutually_exclusive_group(required=False)
    src.add_argument("--input", help="Path to Agent 5-style JSON file")
    src.add_argument("--use-sample", action="store_true", help="Use built-in sample JSON")

    parser.add_argument("--output-dir", help="Directory to write generated documents (optional)")
    parser.add_argument("--no-drive", action="store_true", help="Disable Google Drive upload")
    parser.add_argument("--credentials", default="credientials.json", help="Path to Google API credentials JSON")
    parser.add_argument("--drive-parent", help="Google Drive parent folder ID (overrides env)")
    parser.add_argument("--excel", action="store_true", help="Also generate an Excel report from the same data")
    parser.add_argument("--industry", default="Generic", help="Industry label for Excel report")
    parser.add_argument("--country", default="Global", help="Country/Region label for Excel report")

    args = parser.parse_args(argv)

    try:
        data = load_input_data(args)
        logger.info("Generating Word documents locally...")
        doc_paths = generate_documents(data, args.output_dir)
        logger.info(f"Local documents created: {len(doc_paths)}")
        for p in doc_paths:
            logger.info(f" - {p} (exists={os.path.exists(p)})")

        # Determine local directory and optionally upload
        local_dir = ensure_output_dir(args.output_dir, doc_paths)
        upload_to_drive_if_enabled(local_dir, args)

        excel_path = None
        if args.excel:
            logger.info("Generating Excel report...")
            excel_path = generate_excel_report(data, local_dir, industry=args.industry, country=args.country)
            if excel_path:
                logger.info(f"Excel report created: {excel_path}")

        # Print paths to stdout for programmatic consumption
        print(json.dumps({"documents": doc_paths, "local_dir": local_dir, "excel": excel_path}, ensure_ascii=False))
        return 0
    except Exception as e:
        logger.error(f"Failed to generate documents: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())