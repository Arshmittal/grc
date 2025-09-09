import pandas as pd
import json
import logging
from datetime import datetime
from typing import Dict, Any, List, Optional
import os
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo
import re

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class CyberSecurityExcelReportGenerator:
    """Generate comprehensive Excel reports from cybersecurity research agent results"""
    
    def __init__(self):
        self.workbook = None
        self.report_metadata = {}
        
        # Define styling
        self.header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        self.header_font = Font(color="FFFFFF", bold=True, size=12)
        self.subheader_fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
        self.subheader_font = Font(color="FFFFFF", bold=True, size=11)
        self.data_font = Font(size=10)
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
    def create_comprehensive_report(self, agent_results: List[Dict], industry: str, country: str, output_path: str = None) -> str:
        """Create comprehensive Excel report with separate sheets for each agent"""
        
        if not output_path:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = f"cybersecurity_report_{industry}_{country}_{timestamp}.xlsx"
        
        self.workbook = Workbook()
        
        # Remove default sheet
        self.workbook.remove(self.workbook.active)
        
        # Store metadata
        self.report_metadata = {
            "industry": industry,
            "country": country,
            "generated_at": datetime.now(),
            "total_agents": len(agent_results),
            "successful_agents": len([r for r in agent_results if "error" not in r])
        }
        
        # Create Executive Summary sheet first
        self._create_executive_summary_sheet(agent_results)
        
        # Process each agent result
        for result in agent_results:
            if "error" not in result:
                self._process_agent_result(result)
        
        # Create Implementation Timeline sheet
        self._create_implementation_timeline_sheet(agent_results)
        
        # Create Compliance Matrix sheet
        self._create_compliance_matrix_sheet(agent_results)
        
        # Save the workbook
        self.workbook.save(output_path)
        logger.info(f"Excel report saved to: {output_path}")
        
        return output_path
    
    def _create_executive_summary_sheet(self, agent_results: List[Dict]):
        """Create executive summary sheet"""
        ws = self.workbook.create_sheet("Executive Summary", 0)
        
        # Title
        ws['A1'] = f"Cybersecurity Compliance Report - {self.report_metadata['industry']} ({self.report_metadata['country']})"
        ws['A1'].font = Font(size=16, bold=True)
        ws.merge_cells('A1:F1')
        
        # Metadata
        row = 3
        metadata_items = [
            ("Industry:", self.report_metadata['industry']),
            ("Country/Region:", self.report_metadata['country']),
            ("Report Generated:", self.report_metadata['generated_at'].strftime("%Y-%m-%d %H:%M:%S")),
            ("Total Agents Executed:", self.report_metadata['total_agents']),
            ("Successful Agents:", self.report_metadata['successful_agents'])
        ]
        
        for label, value in metadata_items:
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = str(value)
            row += 1
        
        # Agent Summary
        row += 1
        ws[f'A{row}'] = "Agent Execution Summary"
        ws[f'A{row}'].font = Font(size=14, bold=True)
        row += 1
        
        headers = ["Agent #", "Agent Role", "Status", "Output Length", "Key Focus"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=header)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = Alignment(horizontal='center')
        
        row += 1
        for result in agent_results:
            if "error" not in result:
                ws.cell(row=row, column=1, value=result.get('agent_number', 'N/A'))
                # Show full agent role without forced ellipsis for clarity
                ws.cell(row=row, column=2, value=result.get('agent_role', 'N/A'))
                ws.cell(row=row, column=3, value="Completed")
                ws.cell(row=row, column=4, value=len(str(result.get('output', ''))))
                ws.cell(row=row, column=5, value=self._get_agent_focus(result.get('agent_number')))
                row += 1
        
        # Auto-fit columns
        for column in ws.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            from openpyxl.utils import get_column_letter
            col_idx = list(ws.columns).index(tuple(column)) + 1
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    def _get_agent_focus(self, agent_number: int) -> str:
        """Get focus area for each agent"""
        focus_areas = {
            1: "Regulatory Intelligence & Compliance",
            2: "Standards & Frameworks Mapping",
            3: "Maturity Controls (Levels 3-5)",
            4: "Documentation & Evidence Requirements",
            5: "Policy Content Creation"
        }
        return focus_areas.get(agent_number, "Unknown")
    
    def _process_agent_result(self, result: Dict):
        """Process individual agent result and create dedicated sheet"""
        agent_number = result.get('agent_number')
        agent_role = result.get('agent_role', f'Agent {agent_number}')
        
        # Create sheet name
        sheet_name = f"Agent {agent_number} - {self._get_agent_focus(agent_number)[:20]}"
        ws = self.workbook.create_sheet(sheet_name)
        
        # Parse the agent output
        parsed_data = result.get('parsed_output', {})
        raw_output = result.get('output', '')
        
        # Sheet header
        ws['A1'] = f"Agent {agent_number}: {agent_role}"
        ws['A1'].font = Font(size=14, bold=True)
        ws.merge_cells('A1:F1')
        
        row = 3
        
        # Process based on agent type
        if agent_number == 1:
            row = self._process_agent_1_data(ws, parsed_data, raw_output, row)
        elif agent_number == 2:
            row = self._process_agent_2_data(ws, parsed_data, raw_output, row)
        elif agent_number == 3:
            row = self._process_agent_3_data(ws, parsed_data, raw_output, row)
        elif agent_number == 4:
            row = self._process_agent_4_data(ws, parsed_data, raw_output, row)
        elif agent_number == 5:
            row = self._process_agent_5_data(ws, parsed_data, raw_output, row)
        
        # Add raw output section at the bottom
        row += 2
        ws[f'A{row}'] = "Raw Agent Output"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 1
        
        # Split raw output into manageable chunks
        output_chunks = [raw_output[i:i+32000] for i in range(0, len(raw_output), 32000)]
        for chunk in output_chunks:
            ws[f'A{row}'] = chunk
            ws[f'A{row}'].alignment = Alignment(wrap_text=True, vertical='top')
            ws.row_dimensions[row].height = min(200, len(chunk) / 50)
            row += 1
        
        # Auto-fit columns
        for column in ws.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 80)
            from openpyxl.utils import get_column_letter
            col_idx = list(ws.columns).index(tuple(column)) + 1
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    def _process_agent_1_data(self, ws, parsed_data: Dict, raw_output: str, start_row: int) -> int:
        """Process Agent 1 (Regulatory Intelligence) data"""
        row = start_row
        
        # Extract regulations from parsed data or raw output
        regulations = []
        if parsed_data and "extracted_data" in parsed_data:
            regulations = parsed_data["extracted_data"].get("regulations", [])
        
        # If no structured data, try to extract from raw output
        if not regulations:
            regulations = self._extract_regulations_from_text(raw_output)
        
        # Create regulations table
        ws[f'A{row}'] = "Identified Regulations & Compliance Requirements"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 2
        
        if regulations:
            headers = [
                "Regulation Name",
                "Abbreviation",
                "Enforcement Agency",
                "Key Requirements",
                "Penalties",
                "Compliance Deadline",
                "Last Updated",
                "Official Source"
            ]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col, value=header)
                cell.fill = self.header_fill
                cell.font = self.header_font
                cell.alignment = Alignment(horizontal='center')
            row += 1
            
            for reg in regulations:
                ws.cell(row=row, column=1, value=reg.get('name', 'N/A'))
                ws.cell(row=row, column=2, value=reg.get('abbreviation', 'N/A'))
                ws.cell(row=row, column=3, value=reg.get('enforcement_agency', 'N/A'))
                # Do not force ellipsis; join lists into readable strings
                kr = reg.get('key_requirements', [])
                ws.cell(row=row, column=4, value=", ".join(kr) if isinstance(kr, list) else str(kr))
                ws.cell(row=row, column=5, value=reg.get('penalties', 'N/A'))
                ws.cell(row=row, column=6, value=reg.get('compliance_deadline', 'N/A'))
                ws.cell(row=row, column=7, value=reg.get('last_updated', 'N/A'))
                ws.cell(row=row, column=8, value=reg.get('official_source', 'N/A'))
                row += 1
        else:
            ws[f'A{row}'] = "No structured regulatory data found. Please check raw output below."
            row += 1
        
        return row
    
    def _process_agent_2_data(self, ws, parsed_data: Dict, raw_output: str, start_row: int) -> int:
        """Process Agent 2 (Standards Framework) data"""
        row = start_row
        
        # Extract frameworks
        frameworks = []
        if parsed_data and "extracted_data" in parsed_data:
            frameworks = parsed_data["extracted_data"].get("frameworks", [])
        
        if not frameworks:
            frameworks = self._extract_frameworks_from_text(raw_output)
        
        # Create frameworks table
        ws[f'A{row}'] = "Cybersecurity Frameworks & Standards"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 2
        
        if frameworks:
            headers = [
                "Framework Name",
                "Version",
                "Scope",
                "Key Controls",
                "Industry Applicability",
                "Certification Available",
                "Certification Body",
                "Regulatory Mapping",
                "Regulatory Alignment",
                "Official Source"
            ]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col, value=header)
                cell.fill = self.header_fill
                cell.font = self.header_font
                cell.alignment = Alignment(horizontal='center')
            row += 1
            
            for framework in frameworks:
                ws.cell(row=row, column=1, value=framework.get('name', 'N/A'))
                ws.cell(row=row, column=2, value=framework.get('version', 'N/A'))
                ws.cell(row=row, column=3, value=framework.get('scope', 'N/A'))
                controls = framework.get('key_controls', [])
                ws.cell(row=row, column=4, value=", ".join(controls) if isinstance(controls, list) else str(controls))
                ws.cell(row=row, column=5, value=framework.get('industry_applicability', 'N/A'))
                ws.cell(row=row, column=6, value=str(framework.get('certification_available', 'N/A')))
                ws.cell(row=row, column=7, value=framework.get('certification_body', 'N/A'))
                reg_map = framework.get('regulatory_mapping', [])
                ws.cell(row=row, column=8, value=", ".join(reg_map) if isinstance(reg_map, list) else str(reg_map))
                ws.cell(row=row, column=9, value=framework.get('regulatory_alignment', 'N/A'))
                ws.cell(row=row, column=10, value=framework.get('official_source', 'N/A'))
                row += 1
        else:
            ws[f'A{row}'] = "No structured framework data found. Please check raw output below."
            row += 1
        
        return row
    
    def _process_agent_3_data(self, ws, parsed_data: Dict, raw_output: str, start_row: int) -> int:
        """Process Agent 3 (Multi-Level Maturity Controls) data"""
        row = start_row
        
        # Extract maturity controls
        controls = []
        if parsed_data and "extracted_data" in parsed_data:
            controls = parsed_data["extracted_data"].get("maturity_controls", [])
        
        if not controls:
            controls = self._extract_maturity_controls_from_text(raw_output)
        
        # Create maturity controls section
        ws[f'A{row}'] = "Multi-Level Maturity Controls (Levels 3-5)"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 2
        
        if controls:
            # Support two structures:
            # 1) Detailed controls with level_3_defined/level_4_managed/level_5_optimizing blocks
            # 2) Simplified items: {"level": "Level X - ...", "controls": ["..."]}
            detailed = any(
                isinstance(c, dict) and (
                    'level_3_defined' in c or 'level_4_managed' in c or 'level_5_optimizing' in c
                ) for c in controls
            )

            if detailed:
                # Create table for each maturity level
                for level in ["Level 3 - Defined", "Level 4 - Managed", "Level 5 - Continuously Improving"]:
                    ws[f'A{row}'] = level
                    ws[f'A{row}'].font = Font(size=11, bold=True)
                    ws[f'A{row}'].fill = self.subheader_fill
                    row += 1
                    
                    headers = ["Control Name", "Technical Config", "Organizational Processes", "Measurement Criteria", "Implementation Effort"]
                    for col, header in enumerate(headers, 1):
                        cell = ws.cell(row=row, column=col, value=header)
                        cell.fill = self.header_fill
                        cell.font = self.header_font
                        cell.alignment = Alignment(horizontal='center')
                    row += 1
                    
                    for control in controls:
                        level_key = (
                            'level_3_defined' if level.startswith('Level 3') else (
                                'level_4_managed' if level.startswith('Level 4') else 'level_5_optimizing'
                            )
                        )
                        control_data = control.get(level_key, {})
                        
                        if control_data:
                            ws.cell(row=row, column=1, value=control.get('control_name', 'N/A'))
                            ws.cell(row=row, column=2, value=str(control_data.get('technical_config', 'N/A')))
                            ws.cell(row=row, column=3, value=str(control_data.get('organizational_processes', 'N/A')))
                            ws.cell(row=row, column=4, value=str(control_data.get('measurement_criteria', 'N/A')))
                            ws.cell(row=row, column=5, value=control_data.get('implementation_effort', 'N/A'))
                            row += 1
                    
                    row += 1  # Add space between levels
            else:
                # Simplified structure rendering
                for lvl in ["Level 3 - Defined", "Level 4 - Managed", "Level 5 - Continuously Improving"]:
                    ws[f'A{row}'] = lvl
                    ws[f'A{row}'].font = Font(size=11, bold=True)
                    ws[f'A{row}'].fill = self.subheader_fill
                    row += 1

                    headers = ["Controls"]
                    for col, header in enumerate(headers, 1):
                        cell = ws.cell(row=row, column=col, value=header)
                        cell.fill = self.header_fill
                        cell.font = self.header_font
                        cell.alignment = Alignment(horizontal='center')
                    row += 1

                    for item in controls:
                        if isinstance(item, dict) and item.get('level') == lvl:
                            ctrl_list = item.get('controls', [])
                            for ctrl in ctrl_list:
                                ws.cell(row=row, column=1, value=str(ctrl))
                                row += 1
                    row += 1
        else:
            ws[f'A{row}'] = "No structured maturity controls data found. Please check raw output below."
            row += 1
        
        return row
    
    def _process_agent_4_data(self, ws, parsed_data: Dict, raw_output: str, start_row: int) -> int:
        """Process Agent 4 (Documentation Expert) data"""
        row = start_row
        
        # Extract deliverables
        deliverables = []
        if parsed_data and "extracted_data" in parsed_data:
            deliverables = parsed_data["extracted_data"].get("deliverable_requirements", [])
        
        if not deliverables:
            deliverables = self._extract_deliverables_from_text(raw_output)
        
        # Create deliverables table
        ws[f'A{row}'] = "Documentation Requirements & Deliverables"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 2
        
        if deliverables:
            headers = ["Deliverable ID", "Document Name", "Type", "Priority", "Regulatory Alignment", "Review Frequency", "Retention Period"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col, value=header)
                cell.fill = self.header_fill
                cell.font = self.header_font
                cell.alignment = Alignment(horizontal='center')
            row += 1
            
            for deliverable in deliverables:
                ws.cell(row=row, column=1, value=deliverable.get('deliverable_id', 'N/A'))
                ws.cell(row=row, column=2, value=deliverable.get('deliverable_name', 'N/A'))
                ws.cell(row=row, column=3, value=deliverable.get('deliverable_type', 'N/A'))
                ws.cell(row=row, column=4, value=deliverable.get('priority_level', 'N/A'))
                alignment = deliverable.get('regulatory_alignment', [])
                ws.cell(row=row, column=5, value=str(alignment)[:100] + '...' if alignment else 'N/A')
                evidence_spec = deliverable.get('evidence_specifications', {})
                ws.cell(row=row, column=6, value=evidence_spec.get('review_frequency', 'N/A'))
                ws.cell(row=row, column=7, value=evidence_spec.get('retention_period', 'N/A'))
                row += 1
        else:
            ws[f'A{row}'] = "No structured deliverables data found. Please check raw output below."
            row += 1
        
        return row
    
    def _process_agent_5_data(self, ws, parsed_data: Dict, raw_output: str, start_row: int) -> int:
        """Process Agent 5 (Content Creator) data"""
        row = start_row
        
        # Extract policy documents
        policies = []
        if parsed_data and "extracted_data" in parsed_data:
            policy_suite = parsed_data["extracted_data"].get("policy_suite", {})
            policies = policy_suite.get("policy_documents", [])
        
        if not policies:
            policies = self._extract_policies_from_text(raw_output)
        
        # Create policies table
        ws[f'A{row}'] = "Generated Policy Documents"
        ws[f'A{row}'].font = Font(size=12, bold=True)
        row += 2
        
        if policies:
            headers = ["Policy ID", "Policy Name", "Document Type", "Version", "Effective Date", "Review Date", "Owner", "Approval Authority"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col, value=header)
                cell.fill = self.header_fill
                cell.font = self.header_font
                cell.alignment = Alignment(horizontal='center')
            row += 1
            
            for policy in policies:
                ws.cell(row=row, column=1, value=policy.get('policy_id', 'N/A'))
                ws.cell(row=row, column=2, value=policy.get('policy_name', 'N/A'))
                ws.cell(row=row, column=3, value=policy.get('document_type', 'N/A'))
                ws.cell(row=row, column=4, value=policy.get('version', 'N/A'))
                ws.cell(row=row, column=5, value=policy.get('effective_date', 'N/A'))
                ws.cell(row=row, column=6, value=policy.get('next_review_date', 'N/A'))
                ws.cell(row=row, column=7, value=policy.get('document_owner', 'N/A'))
                ws.cell(row=row, column=8, value=policy.get('approval_authority', 'N/A'))
                row += 1
                
                # Add implementation checklist if available
                checklist = policy.get('implementation_checklist', [])
                if checklist:
                    row += 1
                    ws[f'A{row}'] = f"Implementation Checklist for {policy.get('policy_name', 'Policy')}"
                    ws[f'A{row}'].font = Font(size=10, bold=True)
                    row += 1
                    
                    checklist_headers = ["Task", "Responsibility", "Timeline", "Success Criteria"]
                    for col, header in enumerate(checklist_headers, 1):
                        cell = ws.cell(row=row, column=col, value=header)
                        cell.fill = self.subheader_fill
                        cell.font = self.subheader_font
                    row += 1
                    
                    for task in checklist:
                        ws.cell(row=row, column=1, value=str(task.get('task', 'N/A'))[:200] + '...')
                        ws.cell(row=row, column=2, value=task.get('responsibility', 'N/A'))
                        ws.cell(row=row, column=3, value=task.get('timeline', 'N/A'))
                        ws.cell(row=row, column=4, value=str(task.get('success_criteria', 'N/A'))[:150] + '...')
                        row += 1
                    row += 1
        else:
            ws[f'A{row}'] = "No structured policy data found. Please check raw output below."
            row += 1
        
        return row
    
    def _create_implementation_timeline_sheet(self, agent_results: List[Dict]):
        """Create implementation timeline and roadmap sheet"""
        ws = self.workbook.create_sheet("Implementation Timeline")
        
        # Title
        ws['A1'] = "Implementation Timeline & Roadmap"
        ws['A1'].font = Font(size=14, bold=True)
        ws.merge_cells('A1:F1')
        
        row = 3
        
        # Phase-based implementation
        phases = [
            {
                "phase": "Phase 1: Foundation (Months 1-3)",
                "focus": "Regulatory Compliance & Basic Controls",
                "deliverables": ["Regulatory mapping", "Basic policies", "Level 3 controls"],
                "agents": [1, 4, 5]
            },
            {
                "phase": "Phase 2: Framework Implementation (Months 4-6)",
                "focus": "Standards Alignment & Level 4 Controls",
                "deliverables": ["Framework mapping", "Advanced monitoring", "Level 4 controls"],
                "agents": [2, 3]
            },
            {
                "phase": "Phase 3: Optimization (Months 7-12)",
                "focus": "Level 5 Maturity & Continuous Improvement",
                "deliverables": ["AI/ML integration", "Predictive analytics", "Level 5 controls"],
                "agents": [3]
            }
        ]
        
        headers = ["Phase", "Duration", "Primary Focus", "Key Deliverables", "Responsible Agents", "Success Criteria"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=header)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = Alignment(horizontal='center')
        row += 1
        
        for phase_data in phases:
            ws.cell(row=row, column=1, value=phase_data["phase"])
            ws.cell(row=row, column=2, value=phase_data["phase"].split("(")[1].replace(")", ""))
            ws.cell(row=row, column=3, value=phase_data["focus"])
            ws.cell(row=row, column=4, value=", ".join(phase_data["deliverables"]))
            ws.cell(row=row, column=5, value=", ".join([f"Agent {a}" for a in phase_data["agents"]]))
            ws.cell(row=row, column=6, value="95% completion of deliverables, stakeholder approval")
            row += 1
        
        # Auto-fit columns
        for column in ws.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 60)
            from openpyxl.utils import get_column_letter
            col_idx = list(ws.columns).index(tuple(column)) + 1
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    def _create_compliance_matrix_sheet(self, agent_results: List[Dict]):
        """Create compliance matrix showing regulation-to-control mapping"""
        ws = self.workbook.create_sheet("Compliance Matrix")
        
        # Title
        ws['A1'] = "Regulatory Compliance Matrix"
        ws['A1'].font = Font(size=14, bold=True)
        ws.merge_cells('A1:F1')
        
        row = 3
        
        # Sample compliance matrix structure
        regulations = ["GDPR", "ISO 27001", "SOC 2", "NIST CSF", "Industry Specific"]
        control_areas = ["Access Control", "Data Protection", "Incident Response", "Risk Management", "Training"]
        
        # Create matrix headers
        ws.cell(row=row, column=1, value="Control Areas / Regulations")
        ws.cell(row=row, column=1).fill = self.header_fill
        ws.cell(row=row, column=1).font = self.header_font
        
        for col, reg in enumerate(regulations, 2):
            cell = ws.cell(row=row, column=col, value=reg)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = Alignment(horizontal='center')
        row += 1
        
        # Fill matrix
        for control_area in control_areas:
            ws.cell(row=row, column=1, value=control_area)
            ws.cell(row=row, column=1).font = Font(bold=True)
            
            for col in range(2, len(regulations) + 2):
                # Mark applicable regulations with checkmarks
                ws.cell(row=row, column=col, value="✓")
                ws.cell(row=row, column=col).alignment = Alignment(horizontal='center')
                ws.cell(row=row, column=col).fill = PatternFill(start_color="D5E8D4", end_color="D5E8D4", fill_type="solid")
            row += 1
        
        # Auto-fit columns
        for column in ws.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 5, 25)
            from openpyxl.utils import get_column_letter
            col_idx = list(ws.columns).index(tuple(column)) + 1
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    def _extract_regulations_from_text(self, text: str) -> List[Dict]:
        """Extract regulation information from text"""
        regulations = []
        # This is a simplified extraction - in practice, you'd use more sophisticated parsing
        lines = text.split('\n')
        current_reg = {}
        
        for line in lines:
            line = line.strip()
            if any(keyword in line.lower() for keyword in ['gdpr', 'regulation', 'act', 'law', 'compliance']):
                if current_reg:
                    regulations.append(current_reg)
                current_reg = {'name': line[:100], 'abbreviation': 'TBD', 'enforcement_agency': 'TBD'}
        
        if current_reg:
            regulations.append(current_reg)
        
        return regulations[:10]  # Limit to first 10
    
    def _extract_frameworks_from_text(self, text: str) -> List[Dict]:
        """Extract framework information from text"""
        frameworks = []
        framework_keywords = ['iso', 'nist', 'cobit', 'coso', 'framework', 'standard']
        
        lines = text.split('\n')
        for line in lines:
            line = line.strip()
            if any(keyword in line.lower() for keyword in framework_keywords):
                frameworks.append({
                    'name': line[:100],
                    'version': 'Latest',
                    'scope': 'Cybersecurity',
                    'industry_applicability': 'Universal'
                })
        
        return frameworks[:10]  # Limit to first 10
    
    def _extract_maturity_controls_from_text(self, text: str) -> List[Dict]:
        """Extract maturity controls from text"""
        controls = []
        control_keywords = ['control', 'level', 'maturity', 'implementation']
        
        lines = text.split('\n')
        for line in lines:
            line = line.strip()
            if any(keyword in line.lower() for keyword in control_keywords) and len(line) > 20:
                controls.append({
                    'control_name': line[:50],
                    'level_3_defined': {'technical_config': 'Basic implementation', 'organizational_processes': 'Documented procedures'},
                    'level_4_managed': {'technical_config': 'Monitored implementation', 'organizational_processes': 'Measured procedures'},
                    'level_5_continuously': {'technical_config': 'Optimized implementation', 'organizational_processes': 'Self-improving procedures'}
                })
        
        return controls[:15]  # Limit to first 15
    
    def _extract_deliverables_from_text(self, text: str) -> List[Dict]:
        """Extract deliverable information from text"""
        deliverables = []
        deliverable_keywords = ['policy', 'procedure', 'document', 'deliverable', 'requirement']
        
        lines = text.split('\n')
        for i, line in enumerate(lines):
            line = line.strip()
            if any(keyword in line.lower() for keyword in deliverable_keywords) and len(line) > 15:
                deliverables.append({
                    'deliverable_id': f'DOC-{i+1:03d}',
                    'deliverable_name': line[:100],
                    'deliverable_type': 'policy',
                    'priority_level': 'high',
                    'evidence_specifications': {
                        'review_frequency': 'annual',
                        'retention_period': '7 years'
                    }
                })
        
        return deliverables[:20]  # Limit to first 20
    
    def _extract_policies_from_text(self, text: str) -> List[Dict]:
        """Extract policy information from text"""
        policies = []
        policy_keywords = ['policy', 'information security', 'data protection', 'access control']
        
        lines = text.split('\n')
        for i, line in enumerate(lines):
            line = line.strip()
            if any(keyword in line.lower() for keyword in policy_keywords) and len(line) > 10:
                policies.append({
                    'policy_id': f'POL-{i+1:03d}',
                    'policy_name': line[:100],
                    'document_type': 'Master Policy',
                    'version': '1.0',
                    'effective_date': '2024-01-01',
                    'next_review_date': '2025-01-01',
                    'document_owner': 'CISO',
                    'approval_authority': 'CEO'
                })
        
        return policies[:10]  # Limit to first 10


def create_excel_report_from_mongo_results(mongo_results: List[Dict], industry: str, country: str, output_dir: str = "reports") -> str:
    """
    Create Excel report from MongoDB results
    
    Args:
        mongo_results: List of MongoDB documents containing agent results
        industry: Industry name
        country: Country/region name
        output_dir: Output directory for the report
    
    Returns:
        str: Path to the generated Excel file
    """
    # Create output directory if it doesn't exist
    os.makedirs(output_dir, exist_ok=True)
    
    # Convert MongoDB results to agent results format
    agent_results = []
    for mongo_doc in mongo_results:
        if mongo_doc.get('type') != 'research_summary':  # Skip summary documents
            agent_result = {
                'agent_number': mongo_doc.get('agent_number'),
                'agent_role': mongo_doc.get('agent_role', ''),
                'output': mongo_doc.get('output', ''),
                'parsed_output': mongo_doc.get('parsed_output', {})
            }
            agent_results.append(agent_result)
    
    # Sort by agent number
    agent_results.sort(key=lambda x: x.get('agent_number', 0))
    
    # Generate report
    generator = CyberSecurityExcelReportGenerator()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(output_dir, f"cybersecurity_report_{industry}_{country}_{timestamp}.xlsx")
    
    return generator.create_comprehensive_report(agent_results, industry, country, output_path)


def create_excel_report_from_consolidated_id(mongo_collection, consolidated_id: str, output_dir: str = "reports") -> str:
    """
    Create Excel report from consolidated MongoDB document ID
    
    Args:
        mongo_collection: MongoDB collection object
        consolidated_id: ID of the consolidated research summary document
        output_dir: Output directory for the report
    
    Returns:
        str: Path to the generated Excel file
    """
    from bson.objectid import ObjectId
    
    # Get consolidated document
    consolidated_doc = mongo_collection.find_one({"_id": ObjectId(consolidated_id)})
    if not consolidated_doc:
        raise ValueError(f"Consolidated document with ID {consolidated_id} not found")
    
    industry = consolidated_doc.get('industry', 'Unknown')
    country = consolidated_doc.get('country', 'Unknown')
    
    # Get individual agent result IDs
    individual_results = consolidated_doc.get('individual_results', [])
    agent_doc_ids = [ObjectId(result['document_id']) for result in individual_results if 'document_id' in result]
    
    # Fetch individual agent documents
    agent_docs = list(mongo_collection.find({"_id": {"$in": agent_doc_ids}}))
    
    return create_excel_report_from_mongo_results(agent_docs, industry, country, output_dir)