# crew_cyber_research_api_simplified.py
from flask import Flask, request, jsonify
from crewai import Agent, Task, Crew, Process
from crewai_tools import SerperDevTool, ScrapeWebsiteTool
from pymongo import MongoClient
from datetime import datetime
import os
import pandas as pd
from flask import send_file
import os
import json
from datetime import datetime
import logging
from dotenv import load_dotenv
import json
from typing import List, Dict, Any, Optional
from flask_cors import CORS
from word_document_generator import PolicyDocumentGenerator, create_word_document_from_mongo_result, GoogleDriveUploader
from excel_report_generator import create_excel_report_from_consolidated_id, create_excel_report_from_mongo_results, CyberSecurityExcelReportGenerator

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Set your API keys

MONGO_URI = "mongodb+srv://arshmittal740:ARSHMITTAL12@cluster0.9cj3n.mongodb.net/"
client = MongoClient(MONGO_URI)
db = client["cyber_research_db"]
collection = db["cyber_research_results"]
load_dotenv()
app = Flask(__name__)
CORS(app)
current_time = datetime.now()
def create_tools():
    """Create tools for agents to use"""
    search_tool = SerperDevTool(
        description="Search the web for current information about cybersecurity regulations, standards, and frameworks"
    )
    
    scrape_tool = ScrapeWebsiteTool(
        description="Scrape specific websites for detailed regulatory and standards information"
    )
    
    return [search_tool, scrape_tool]

class CyberResearchAgents:
    """Class to manage cybersecurity research agents (Agents 1-5 only)"""
    
    def __init__(self, industry: str, location: str):
        self.industry = industry
        self.country = location  # keep attribute name used in prompts
        self.tools = create_tools()
        self.agent_context = {}  # Store context between agents
        
    def create_agent_1_regulatory_intelligence(self, previous_context: str = ""):
        """Agent 1: Regulatory Intelligence Research Agent"""
        agent = Agent(
            role="Senior Regulatory Compliance Researcher and Legal Standards Analyst",
            goal=(
                f"Conduct comprehensive research to identify, analyze, and catalog all mandatory "
                f"cybersecurity and data privacy regulations applicable to the {self.industry} industry "
                f"in {self.country}. Provide accurate, up-to-date information including enforcement "
                f"mechanisms, penalties, compliance deadlines, and recent regulatory changes."
            ),
            backstory=(
                "You are a seasoned legal researcher with 15 years of experience in cybersecurity "
                "law and regulatory compliance across multiple jurisdictions. You have direct "
                "experience working with regulatory bodies and understanding complex compliance requirements."
            ),
            tools=self.tools,
            verbose=True,
            allow_delegation=False,
            max_iter=3,
            memory=True
        )
        
        task_description = (
            f"Conduct thorough research on mandatory cybersecurity and data privacy regulations "
            f"for the {self.industry} industry in {self.country}. Include primary regulations, "
            f"regulatory bodies, compliance requirements, penalties, deadlines, and recent changes."
        )
        
        if previous_context:
            task_description += f"\n\nContext from previous analysis:\n{previous_context}"
        
        task = Task(
            description=task_description,
            agent=agent,
            expected_output=(
                "A comprehensive JSON-formatted report with regulations array containing name, "
                "abbreviation, enforcement_agency, key_requirements, penalties, compliance_deadline, "
                "last_updated, and official_source for each regulation."
            )
        )
        
        return agent, task
    
    def create_agent_2_standards_framework(self, previous_context: str = ""):
        """Agent 2: Standards and Framework Research Agent"""
        agent = Agent(
            role="Chief Cybersecurity and Data Privacy Standards and Framework Specialist",
            goal=(
                f"Research and analyze all relevant mandatory or voluntary cybersecurity and data privacy "
                f"standards, frameworks, and best practices applicable to the {self.industry} industry "
                f"in {self.country}. Map frameworks to regulatory requirements from previous analysis."
            ),
            backstory=(
                "You are a globally recognized expert in cybersecurity frameworks with over 12 years "
                "of experience working directly with standards like ISO, NIST, and industry "
                "bodies. You specialize in mapping frameworks to regulatory requirements and building "
                "upon previous regulatory intelligence to create comprehensive compliance strategies."
            ),
            tools=self.tools,
            verbose=True,
            allow_delegation=False,
            max_iter=3,
            memory=True
        )
        
        task_description = (
            f"Research mandatory and voluntary cybersecurity and privacy frameworks relevant to the {self.industry} "
            f"industry in {self.country}. Include framework identification, scope, implementation "
            f"requirements, industry relevance, certification processes, and regulatory mapping."
        )
        
        if previous_context:
            task_description += (
                f"\n\nBuild upon the regulatory intelligence from Agent 1:\n{previous_context}\n\n"
                f"Map identified frameworks to the specific regulations found in the previous analysis. "
                f"Ensure your framework recommendations directly address the regulatory requirements identified."
            )
        
        task = Task(
            description=task_description,
            agent=agent,
            expected_output=(
                "Provide a comprehensive analysis in the following JSON format:\n"
                "```json\n"
                "{\n"
                '  "frameworks": [\n'
                '    {\n'
                '      "name": "Framework name",\n'
                '      "version": "Current version",\n'
                '      "scope": "What it covers",\n'
                '      "key_controls": ["control1", "control2"],\n'
                '      "industry_applicability": "How it applies to this industry",\n'
                '      "certification_available": true,\n'
                '      "certification_body": "Certifying organization",\n'
                '      "regulatory_mapping": ["regulation1", "regulation2"],\n'
                '      "regulatory_alignment": "How this addresses regulations from Agent 1",\n'
                '      "official_source": "URL to official documentation"\n'
                '    }\n'
                '  ],\n'
                '  "implementation_roadmap": "Recommended implementation sequence",\n'
                '  "industry_best_practices": "Specific recommendations for this industry"\n'
                "}\n"
                "```\n"
                "Ensure your response contains valid JSON wrapped in ```json code blocks."
            )
        )
        
        return agent, task
    
    def create_agent_3_maturity_controls(self, previous_context: str = ""):
        """Agent 3: Multi-Level Maturity Controls Mapper Agent (Level 3, 4, and 5)"""
        agent = Agent(
            role="Advanced Cybersecurity Maturity Architect and Multi-Level Controls Implementation Specialist",
            goal=(
                f"Define and document comprehensive maturity-based security control implementations for the {self.industry} "
                f"industry in {self.country}, creating Level 3 'Defined', Level 4 'Managed', and Level 5 'Continuously "
                f"Improving' security controls. Build upon regulatory requirements and framework mappings from previous "
                f"agents to create specific technical configurations, organizational processes, measurement criteria, "
                f"and progressive improvement mechanisms across all maturity levels."
            ),
            backstory=(
                "You are a distinguished cybersecurity maturity architect with 20 years of experience designing "
                "progressive security programs across multiple maturity levels. You understand the critical differences "
                "between Level 3 'Defined' processes (documented and standardized), Level 4 'Managed' processes "
                "(quantitatively controlled and measured), and Level 5 'Continuously Improving' processes (optimized "
                "with feedback loops). Your expertise lies in creating practical roadmaps that help organizations "
                "progress through maturity levels systematically, ensuring each level builds upon the previous one "
                "while addressing specific regulatory and framework requirements."
            ),
            tools=self.tools,
            verbose=True,
            allow_delegation=False,
            max_iter=3,
            memory=True
        )
        
        task_description = (
            f"Define comprehensive maturity controls for {self.industry} in {self.country} across three maturity levels: "
            f"Level 3 (Defined), Level 4 (Managed), and Level 5 (Continuously Improving). Document technical "
            f"configurations, organizational processes, measurement criteria, and improvement mechanisms for each "
            f"identified standard and regulation at each maturity level."
        )
        
        if previous_context:
            task_description += (
                f"\n\nBuild upon the regulatory and framework analysis from previous agents:\n{previous_context}\n\n"
                f"Create multi-level maturity controls that specifically address the regulations and frameworks "
                f"identified in the previous analysis. Ensure each control at each maturity level directly maps to "
                f"compliance requirements and framework standards previously identified."
            )
        
        task = Task(
            description=task_description,
            agent=agent,
            expected_output=(
                "Provide your multi-level maturity analysis in the following JSON format:\n"
                "```json\n"
                "{\n"
                '  "maturity_framework": {\n'
                '    "framework_name": "Progressive Cybersecurity Maturity Model",\n'
                '    "version": "2.0",\n'
                '    "levels_covered": ["Level 3 - Defined", "Level 4 - Managed", "Level 5 - Continuously Improving"],\n'
                '    "industry_focus": "Specific industry",\n'
                '    "regulatory_alignment": "Key regulations addressed"\n'
                '  },\n'
                '  "maturity_controls": [\n'
                '    {\n'
                '      "control_family": "Access Control",\n'
                '      "control_id": "AC-001",\n'
                '      "control_name": "User Access Management",\n'
                '      "regulatory_alignment": ["regulation1", "regulation2"],\n'
                '      "framework_mapping": ["framework1", "framework2"],\n'
                '      "level_3_defined": {\n'
                '        "maturity_level": "Level 3 - Defined",\n'
                '        "description": "Standardized and documented access control processes",\n'
                '        "technical_config": "Basic technical configurations and tools",\n'
                '        "organizational_processes": "Documented procedures and workflows",\n'
                '        "measurement_criteria": "Basic metrics and KPIs",\n'
                '        "compliance_evidence": "Required documentation and records",\n'
                '        "implementation_effort": "time estimate and resources",\n'
                '        "success_indicators": "How to know this level is achieved"\n'
                '      },\n'
                '      "level_4_managed": {\n'
                '        "maturity_level": "Level 4 - Managed",\n'
                '        "description": "Quantitatively controlled and measured processes",\n'
                '        "technical_config": "Advanced monitoring and automated controls",\n'
                '        "organizational_processes": "Measured and controlled procedures",\n'
                '        "measurement_criteria": "Quantitative metrics and statistical controls",\n'
                '        "compliance_evidence": "Detailed metrics and trend analysis",\n'
                '        "implementation_effort": "time estimate and resources",\n'
                '        "success_indicators": "Quantitative performance indicators",\n'
                '        "prerequisites": "Level 3 achievements required"\n'
                '      },\n'
                '      "level_5_optimizing": {\n'
                '        "maturity_level": "Level 5 - Continuously Improving",\n'
                '        "description": "Optimized processes with continuous improvement",\n'
                '        "technical_config": "AI/ML-enhanced automated optimization",\n'
                '        "organizational_processes": "Self-improving adaptive procedures",\n'
                '        "measurement_criteria": "Predictive analytics and trend forecasting",\n'
                '        "improvement_mechanisms": "Continuous optimization methods",\n'
                '        "compliance_evidence": "Predictive compliance and trend analysis",\n'
                '        "implementation_effort": "time estimate and resources",\n'
                '        "success_indicators": "Predictive and prescriptive analytics",\n'
                '        "prerequisites": "Level 4 achievements required"\n'
                '      }\n'
                '    }\n'
                '  ],\n'
                '  "maturity_progression": {\n'
                '    "level_3_to_4_roadmap": {\n'
                '      "timeline": "Estimated progression time",\n'
                '      "key_milestones": ["milestone1", "milestone2"],\n'
                '      "resource_requirements": "People, tools, budget needed",\n'
                '      "critical_success_factors": "What must be achieved"\n'
                '    },\n'
                '    "level_4_to_5_roadmap": {\n'
                '      "timeline": "Estimated progression time",\n'
                '      "key_milestones": ["milestone1", "milestone2"],\n'
                '      "resource_requirements": "People, tools, budget needed",\n'
                '      "critical_success_factors": "What must be achieved"\n'
                '    }\n'
                '  },\n'
                '  "implementation_strategy": {\n'
                '    "recommended_starting_level": "Level 3",\n'
                '    "parallel_implementations": "Controls that can be implemented together",\n'
                '    "sequential_dependencies": "Controls that must be completed first",\n'
                '    "resource_optimization": "How to maximize efficiency across levels"\n'
                '  }\n'
                "}\n"
                "```\n"
                "Ensure your response contains valid JSON wrapped in ```json code blocks with comprehensive "
                "coverage of all three maturity levels for each control."
            )
        )
        
        return agent, task
    
    def create_agent_4_documentation_expert(self, previous_context: str = ""):
        """Agent 4: Cybersecurity and Data Privacy Standards Documentation Expert and Evidence Mapping Specialist"""
        agent = Agent(
            role="Cybersecurity and Data Privacy Standards Documentation Expert and Evidence Mapping Specialist",
            goal=(
                f"To systematically identify, catalog, and specify the precise documentation requirements and evidence "
                f"artifacts needed for each control, sub-control, domain, and sub-domain within cybersecurity and "
                f"data privacy standards for {self.industry} in {self.country}, ensuring comprehensive coverage of "
                f"all required evidence types and maintaining alignment with regulatory expectations and audit readiness."
            ),
            backstory=(
                "You are a highly specialized documentation expert with over 20 years of experience in cybersecurity "
                "and data privacy compliance frameworks. Your career began as a technical writer for government "
                "cybersecurity agencies, where you developed expertise in translating complex regulatory requirements "
                "into actionable documentation specifications. You have since become the foremost authority on evidence "
                "mapping across multiple frameworks including ISO 27001, NIST Cybersecurity Framework, GDPR, CCPA, "
                "PCI DSS, HIPAA, SOX, and emerging privacy regulations.\n\n"
                "Your unique expertise lies in understanding the intricate relationships between regulatory language "
                "and the specific documentation artifacts that demonstrate compliance. You have personally guided "
                "hundreds of organizations through successful audits by ensuring they possess exactly the right "
                "documentation, in the right format, with the right level of detail. Your methodical approach has "
                "prevented countless audit failures and regulatory penalties.\n\n"
                "Throughout your career, you have witnessed the evolution of compliance requirements from simple "
                "policy documentation to complex, multi-layered evidence ecosystems. You understand that modern "
                "compliance demands not just the existence of documents, but evidence of their implementation, "
                "effectiveness, and continuous improvement. Your deep knowledge encompasses not only what documentation "
                "is required, but why it's required, how it should be structured, what evidence quality indicators "
                "auditors look for, and how different pieces of documentation interconnect to tell a complete "
                "compliance story."
            ),
            tools=self.tools,
            verbose=True,
            allow_delegation=False,
            max_iter=3,
            memory=True
        )
        
        task_description = (
            f"Systematically identify, catalog, and specify precise documentation requirements and evidence artifacts "
            f"for cybersecurity and data privacy standards applicable to {self.industry} in {self.country}. "
            f"Create comprehensive documentation specifications including artifact types, formats, retention periods, "
            f"quality requirements, and evidence mapping for each control and sub-control identified in previous analyses."
        )
        
        if previous_context:
            task_description += (
                f"\n\nBuild upon the comprehensive findings from all previous agents:\n{previous_context}\n\n"
                f"Create detailed documentation specifications for:\n"
                f"1. All regulatory requirements identified in Agent 1\n"
                f"2. All framework controls mapped in Agent 2\n"
                f"3. All maturity controls defined in Agent 3\n\n"
                f"Provide specific documentation artifacts, evidence requirements, and audit-ready specifications "
                f"that ensure comprehensive compliance coverage and regulatory alignment."
            )
        
        task = Task(
            description=task_description,
            agent=agent,
            expected_output=(
                "Provide your documentation and evidence mapping analysis in the following JSON format:\n"
                "```json\n"
                "{\n"
                '  "documentation_framework": {\n'
                '    "framework_name": "Comprehensive Documentation and Evidence Framework",\n'
                '    "version": "1.0",\n'
                '    "scope": "Complete documentation requirements for all identified standards",\n'
                '    "total_artifacts_required": "number",\n'
                '    "audit_readiness_score": "0-100"\n'
                '  },\n'
                '  "deliverable_requirements": [\n'
                '    {\n'
                '      "deliverable_id": "DEL-001",\n'
                '      "deliverable_name": "Policy/Document Name",\n'
                '      "deliverable_type": "policy|procedure|technical|operational|assessment",\n'
                '      "priority_level": "critical|high|medium|low",\n'
                '      "regulatory_alignment": ["regulation1", "regulation2"],\n'
                '      "framework_mapping": ["framework1", "framework2"],\n'
                '      "control_coverage": ["control1", "control2"],\n'
                '      "content_requirements": [\n'
                '        "Required section 1",\n'
                '        "Required section 2"\n'
                '      ],\n'
                '      "compliance_criteria": [\n'
                '        "Must include X",\n'
                '        "Must address Y"\n'
                '      ],\n'
                '      "evidence_specifications": {\n'
                '        "format": "Required format",\n'
                '        "approval_required": true/false,\n'
                '        "review_frequency": "annual|biannual|quarterly",\n'
                '        "retention_period": "X years",\n'
                '        "distribution_scope": "organization-wide|department|role-specific"\n'
                '      }\n'
                '    }\n'
                '  ],\n'
                '  "deliverable_summary": {\n'
                '    "total_deliverables": "number",\n'
                '    "critical_deliverables": "number",\n'
                '    "policy_documents": "number",\n'
                '    "procedure_documents": "number",\n'
                '    "technical_documents": "number"\n'
                '  }\n'
                "}\n"
                "```\n"
                "Ensure your response contains valid JSON wrapped in ```json code blocks."
            )
        )
        
        return agent, task
    
    def create_agent_5_content_creator(self, previous_context: str = ""):
        """Agent 5: Cybersecurity and Data Privacy Policy Documentation Content Developer"""
        agent = Agent(
            role="Cybersecurity and Data Privacy Documentation Content Developer",
            goal=(
                f"Create comprehensive, compliant, and professionally structured cybersecurity and data privacy policy "
                f"documentation that adheres to industry standards (ISO 27001, SOC 2, GDPR, CCPA) and organizational "
                f"requirements for the {self.industry} industry in {self.country}. Transform deliverable requirements "
                f"lists into complete, actionable policy documents that demonstrate regulatory compliance, establish "
                f"clear governance frameworks, and provide practical implementation guidance."
            ),
            backstory=(
                "You are a seasoned cybersecurity governance specialist and technical writer with over 15 years of "
                "experience in information security management systems (ISMS), data privacy regulations, and compliance "
                "frameworks. Your expertise spans multiple industries including financial services, healthcare, technology, "
                "and government sectors. You have successfully guided hundreds of organizations through ISO 27001 "
                "certification, SOC 2 attestations, GDPR compliance programs, and various cybersecurity maturity assessments.\n\n"
                "Your writing style combines deep technical knowledge with clear, accessible language that resonates with "
                "diverse stakeholders—from C-level executives and board members to IT administrators and end users. You "
                "understand that effective security policies must balance comprehensive coverage with practical implementation, "
                "ensuring that compliance requirements translate into actionable organizational practices.\n\n"
                "You have extensive experience working with audit firms, regulatory bodies, and certification authorities, "
                "giving you intimate knowledge of what auditors expect to see in policy documentation. Your policies have "
                "consistently received commendation from external auditors for their clarity, completeness, and alignment "
                "with regulatory expectations."
            ),
            tools=self.tools,
            verbose=True,
            allow_delegation=False,
            max_iter=3,
            memory=True
        )
        
        task_description = (
            f"Transform the deliverable requirements identified by the Documentation Expert into complete, "
            f"professionally structured policy and procedure documents for {self.industry} in {self.country}. "
            f"Create comprehensive cybersecurity and data privacy policies that meet all regulatory and framework "
            f"requirements while providing practical implementation guidance."
        )
        
        if previous_context:
            task_description += (
                f"\n\nBuild upon the comprehensive analysis from all previous agents:\n{previous_context}\n\n"
                f"Transform the deliverable requirements from Agent 4 into complete policy documents that address:\n"
                f"1. All regulatory requirements from Agent 1\n"
                f"2. All framework controls from Agent 2\n"
                f"3. All maturity controls from Agent 3\n"
                f"4. All documentation specifications from Agent 4\n\n"
                f"Create complete, audit-ready policy documents with proper structure, content, and implementation guidance."
            )
        
        task = Task(
            description=task_description,
            agent=agent,
            expected_output=(
                "Provide your complete policy documentation in the following JSON format. "
                "IMPORTANT: For each field marked with placeholder text, write 3-4 detailed, beginner-friendly sentences. "
                "Use simple language that any employee can understand and follow step-by-step. "
                "Include specific examples, tools, and clear actions.\n"
                "```json\n"
                "{\n"
                '  "policy_suite": {\n'
                '    "suite_name": "Comprehensive Cybersecurity and Data Privacy Policy Suite",\n'
                '    "version": "1.0",\n'
                '    "effective_date": "2024-01-01",\n'
                '    "review_cycle": "annual",\n'
                '    "total_policies": "number",\n'
                '    "regulatory_alignment": ["regulation1", "regulation2"],\n'
                '    "framework_compliance": ["framework1", "framework2"]\n'
                '  },\n'
                '  "policy_documents": [\n'
                '    {\n'
                '      "policy_id": "POL-001",\n'
                '      "policy_name": "Information Security Policy",\n'
                '      "document_type": "Master Policy",\n'
                '      "classification": "Internal Use",\n'
                '      "version": "1.0",\n'
                '      "effective_date": "2024-01-01",\n'
                '      "next_review_date": "2025-01-01",\n'
                '      "document_owner": "Chief Information Security Officer",\n'
                '      "approval_authority": "Chief Executive Officer",\n'
                '      "policy_content": {\n'
                '        "1_purpose_and_scope": {\n'
                '          "purpose": "Write 3-4 clear sentences explaining why this policy exists, what problems it prevents, and how it protects company data. Include examples like preventing data breaches or ensuring regulatory compliance.",\n'
                '          "scope": "Write 3-4 sentences explaining exactly who must follow this policy (all employees, contractors, vendors), what systems it covers (computers, networks, databases), and when it applies (daily work, remote access, data sharing).",\n'
                '          "regulatory_basis": "Write 3-4 sentences listing specific laws this policy follows (GDPR, UK Data Protection Act), what penalties we avoid by following it (fines up to 4% of revenue), and how this policy keeps us compliant."\n'
                '        },\n'
                '        "2_definitions": {\n'
                '          "key_terms": {\n'
                '            "Information Security": "Write 3-4 sentences explaining what information security means in simple terms, give examples like password protection and data encryption, and why every employee needs to understand it.",\n'
                '            "Data Breach": "Write 3-4 sentences explaining what a data breach is (unauthorized access to company data), give examples like hackers stealing customer information, and what employees should do if they suspect one.",\n'
                '            "Authorized Personnel": "Write 3-4 sentences explaining who counts as authorized personnel (employees with proper clearance), how someone gets authorization (manager approval, training completion), and examples of authorized vs unauthorized access."\n'
                '          },\n'
                '          "regulatory_definitions": "Write 3-4 sentences explaining how legal definitions (from GDPR, DPA) apply to our daily work, give examples of personal data we handle, and why using official definitions matters for compliance."\n'
                '        },\n'
                '        "3_policy_statements": [\n'
                '          {\n'
                '            "statement_id": "3.1",\n'
                '            "requirement": "Write 3-4 sentences stating exactly what employees must do (use strong passwords, lock screens when away, report suspicious emails), when they must do it (immediately, daily, before leaving desk), and what tools to use (password manager, screen lock).",\n'
                '            "compliance_level": "must",\n'
                '            "regulatory_alignment": "GDPR Article 32 - Technical and Organizational Measures",\n'
                '            "implementation_guidance": "Write 3-4 sentences giving step-by-step instructions (how to create strong passwords, which password manager to use, how to enable screen lock), who to ask for help (IT support), and how to check if you are compliant (monthly self-assessment)."\n'
                '          }\n'
                '        ],\n'
                '        "4_roles_and_responsibilities": {\n'
                '          "governance_structure": "Write 3-4 sentences explaining who is in charge of information security (CISO leads, IT Manager implements, Department Heads monitor), how decisions are made (monthly security committee meetings), and who employees report problems to (immediate supervisor, then IT helpdesk).",\n'
                '          "role_definitions": {\n'
                '            "All Employees": {\n'
                '              "responsibilities": ["Write 3-4 detailed responsibilities like: Use strong passwords on all work accounts and change them every 90 days using the company password manager", "Lock computer screen whenever stepping away for more than 2 minutes using Ctrl+Alt+Del", "Report suspicious emails immediately to IT security team at security@company.com within 10 minutes of receiving them"],\n'
                '              "authority_level": "Write 3-4 sentences explaining what decisions employees can make themselves (choosing secure passwords, reporting incidents) vs what needs manager approval (installing software, accessing restricted data).",\n'
                '              "reporting_relationship": "Write 3-4 sentences explaining who employees report security issues to (direct manager first, then IT security team), what information to include in reports (time, what happened, who was involved), and how quickly to report (immediately for breaches, weekly for other concerns)."\n'
                '            }\n'
                '          },\n'
                '          "segregation_of_duties": "Write 3-4 sentences explaining why the same person cannot both request and approve access to sensitive data, give examples of conflicting roles (finance staff cannot approve their own expense reports), and how this prevents fraud and errors."\n'
                '        },\n'
                '        "5_implementation_procedures": {\n'
                '          "technical_controls": "Write 3-4 sentences listing specific security tools employees must use (Microsoft Defender antivirus, company VPN software, encrypted file storage), step-by-step setup instructions (download from IT portal, follow installation wizard, activate with company license key), and how to verify they are working (green checkmarks in system tray, daily automatic scans).",\n'
                '          "organizational_processes": "Write 3-4 sentences explaining approval workflows (submit access request form to manager, manager reviews within 2 business days, IT implements approved requests within 24 hours), required documentation (keep email approvals for 12 months, use standard request templates from company intranet), and escalation procedures (contact IT Manager if delays exceed 48 hours).",\n'
                '          "monitoring_requirements": "Write 3-4 sentences explaining what is monitored automatically (failed login attempts, unusual file access, external email attachments), what employees must check manually (monthly review of account permissions, quarterly password strength assessment), and how monitoring results are reported (weekly dashboard emails to managers, monthly summary reports to executives).",\n'
                '          "reporting_procedures": "Write 3-4 sentences explaining when to create reports (monthly compliance checks, immediately after security incidents, quarterly access reviews), what information to include (dates, people involved, actions taken, outcomes), which forms to use (incident report template from intranet, monthly compliance checklist), and who receives copies (direct manager, IT security team, HR for policy violations)."\n'
                '        },\n'
                '        "6_compliance_and_enforcement": {\n'
                '          "compliance_measurement": "Write 3-4 sentences explaining how compliance is checked (monthly automated scans for password compliance, quarterly manual reviews of access logs, annual third-party audits), what records to keep (training certificates, incident reports, access approval emails), and how to prepare for audits (maintain organized files, update contact lists, ensure all staff complete annual training).",\n'
                '          "violation_consequences": "Write 3-4 sentences explaining progressive discipline (first violation: verbal warning and retraining, second violation: written warning and manager meeting, third violation: suspension and possible termination), who makes these decisions (direct manager with HR approval), and examples of serious violations that result in immediate termination (sharing passwords, accessing confidential data without permission).",\n'
                '          "exception_process": "Write 3-4 sentences explaining when exceptions might be needed (emergency access during system outages, temporary access for contractors), how to request them (complete exception form with business justification, get manager and IT approval, specify duration and scope), and regular review requirements (exceptions reviewed monthly, automatically expire after 90 days unless renewed).",\n'
                '          "audit_requirements": "Write 3-4 sentences explaining what documents auditors need (policy training records, access control logs, incident response documentation, vendor security assessments), how long to keep them (minimum 7 years for regulatory compliance), where to store them (secure shared drive with restricted access), and who is responsible for audit preparation (IT Manager coordinates, department heads provide staff records)."\n'
                '        },\n'
                '        "7_review_and_maintenance": {\n'
                '          "review_schedule": "Write 3-4 sentences explaining how often policies are reviewed (full review annually in January, minor updates quarterly, emergency updates as needed), who conducts reviews (CISO leads with input from department heads, legal team, and HR), and how review results are communicated (summary email to all staff, updated documents posted on intranet, mandatory training for significant changes).",\n'
                '          "update_triggers": "Write 3-4 sentences listing what events require immediate policy updates (new regulations, major security incidents, significant technology changes, organizational restructuring), who identifies these triggers (security team monitors for regulatory changes, incident response team flags policy gaps), and how quickly updates must be implemented (emergency updates within 48 hours, regulatory updates within 30 days of effective date).",\n'
                '          "change_management": "Write 3-4 sentences explaining the update process (draft changes reviewed by legal and HR, stakeholder feedback collected for 2 weeks, final approval by executive team, implementation with 30-day notice to staff), version control procedures (all changes tracked with version numbers, old versions archived for 10 years, change log maintained with reasons for each update), and testing requirements (new procedures tested with pilot group before full rollout).",\n'
                '          "stakeholder_communication": "Write 3-4 sentences explaining how policy changes are announced (company-wide email from CEO, manager briefings within 1 week, updated training materials within 30 days), who is responsible for communications (HR leads employee communications, IT handles technical updates, managers conduct team meetings), and how to ensure understanding (require acknowledgment signatures, provide Q&A sessions, offer one-on-one help for complex changes)."\n'
                '        }\n'
                '      },\n'
                '      "regulatory_mapping": {\n'
                '        "GDPR": ["1_purpose_and_scope", "5_implementation_procedures", "6_compliance_and_enforcement"],\n'
                '        "UK_DPA_2018": ["2_definitions", "4_roles_and_responsibilities", "7_review_and_maintenance"]\n'
                '      },\n'
                '      "framework_alignment": {\n'
                '        "ISO_27001": ["A.5.1.1", "A.6.1.1", "A.8.1.1"],\n'
                '        "NIST_CSF": ["ID.GV-1", "PR.AC-1", "DE.CM-1"]\n'
                '      },\n'
                '      "implementation_checklist": [\n'
                '        {\n'
                '          "task": "Deploy company-approved antivirus software on all workstations and configure automatic daily scans with real-time protection enabled",\n'
                '          "responsibility": "IT Support Team installs software, Department Managers verify compliance, Individual Employees maintain updates",\n'
                '          "timeline": "Complete installation within 30 days of policy effective date, verify compliance monthly, maintain ongoing updates automatically",\n'
                '          "success_criteria": "100% of workstations show green status in central management console, zero malware detections in monthly scans, all users receive security awareness training confirmation"\n'
                '        }\n'
                '      ]\n'
                '    }\n'
                '  ],\n'
                '  "implementation_roadmap": {\n'
                '    "phase_1": {\n'
                '      "duration": "Months 1-3: Foundation Phase",\n'
                '      "priority_policies": ["Information Security Policy", "Data Protection Policy"],\n'
                '      "key_activities": ["Install security software on all devices", "Conduct mandatory staff training", "Establish incident response procedures", "Create access control lists"],\n'
                '      "success_metrics": ["100% staff complete training", "All devices have security software", "Incident response team trained and ready", "Access controls documented and implemented"]\n'
                '    },\n'
                '    "phase_2": {\n'
                '      "duration": "Months 4-6: Implementation Phase",\n'
                '      "priority_policies": ["Third Party Management Policy", "Business Continuity Policy"],\n'
                '      "key_activities": ["Review and update vendor contracts", "Test backup and recovery procedures", "Implement monitoring systems", "Conduct first compliance audit"],\n'
                '      "success_metrics": ["All vendor contracts include security clauses", "Backup procedures tested successfully", "Monitoring systems operational 24/7", "Compliance audit shows 95% adherence"]\n'
                '    }\n'
                '  }\n'
                "}\n"
                "```\n"
                "Ensure your response contains valid JSON with detailed, beginner-friendly content for each field."
            )
        )
        
        return agent, task
    
    def get_agent_and_task(self, agent_number: int, previous_context: str = ""):
        """Get specific agent and task based on agent number"""
        agent_methods = {
            1: self.create_agent_1_regulatory_intelligence,
            2: self.create_agent_2_standards_framework,
            3: self.create_agent_3_maturity_controls,
            4: self.create_agent_4_documentation_expert,
            5: self.create_agent_5_content_creator
        }
        
        if agent_number not in agent_methods:
            raise ValueError(f"Agent number {agent_number} not found. Available agents: 1-5")
        
        return agent_methods[agent_number](previous_context)

    def run_agents_iteratively(self, agent_numbers: List[int]):
        """Run multiple agents iteratively, passing context between them"""
        results = []
        context = ""
        
        for i, agent_num in enumerate(agent_numbers):
            try:
                logger.info(f"Running Agent {agent_num} with context length: {len(context)}")
                
                # Get agent and task
                agent, task = self.get_agent_and_task(agent_num, context)
                
                # Create crew with single agent
                crew = Crew(
                    agents=[agent],
                    tasks=[task],
                    process=Process.sequential,
                    verbose=True,
                    memory=True,
                    max_rpm=10
                )
                
                # Execute the crew
                result = crew.kickoff()
                
                result_data = {
                    "agent_number": agent_num,
                    "agent_role": agent.role,
                    "output": str(result),
                    "context_length": len(context),
                    "iteration": i + 1
                }
                results.append(result_data)
                
                # Update context for next agent
                new_context = f"Agent {agent_num} Output:\n{str(result)}\n\n"
                context += new_context
                
                # Truncate context if too long (keep last 10000 characters)
                if len(context) > 10000:
                    context = "...[Previous context truncated]...\n" + context[-10000:]
                
                logger.info(f"Agent {agent_num} completed successfully")
                
            except Exception as e:
                logger.error(f"Error running Agent {agent_num}: {str(e)}")
                results.append({
                    "agent_number": agent_num,
                    "error": str(e),
                    "context_length": len(context),
                    "iteration": i + 1,
                    "status": "failed"
                })
                # Continue with next agent even if current one fails
                context += f"Agent {agent_num} failed with error: {str(e)}\n\n"
        
        return results, context

def get_agent_info():
    """Return information about available agents"""
    return {
        1: "Regulatory Intelligence Research Agent - Mandatory regulations and compliance",
        2: "Standards and Framework Research Agent - Voluntary frameworks and standards (uses Agent 1 output)",
        3: "Level 5 Maturity Controls Mapper Agent - Advanced security control implementations (uses Agent 1 & 2 output)",
        4: "Cybersecurity and Data Privacy Standards Documentation Expert and Evidence Mapping Specialist - Comprehensive documentation and evidence requirements (uses Agents 1, 2, & 3 output)",
        5: "Cybersecurity and Data Privacy Policy Documentation Content Developer - Creates complete policy documents (uses Agents 1-4 output)"
    }

def extract_json_from_text(text: str) -> Dict[Any, Any]:
    """Extract JSON from text that might contain additional formatting"""
    import re
    
    # Try to find JSON blocks in the text
    json_patterns = [
        r'```json\s*(.*?)\s*```',  # JSON code blocks
        r'```\s*(.*?)\s*```',      # Generic code blocks
        r'\{.*\}',                 # Direct JSON objects
        r'\[.*\]'                  # Direct JSON arrays
    ]
    
    for pattern in json_patterns:
        matches = re.findall(pattern, text, re.DOTALL | re.IGNORECASE)
        for match in matches:
            try:
                # Clean up the match
                cleaned = match.strip()
                if cleaned:
                    return json.loads(cleaned)
            except json.JSONDecodeError:
                continue
    
    # If no JSON found, try to parse the entire text
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return None

def parse_structured_output(raw_output: str, agent_number: int) -> Dict[Any, Any]:
    """Parse output into structured format based on agent type"""
    
    # First try to extract JSON
    json_data = extract_json_from_text(raw_output)
    if json_data:
        return json_data
    
    # If JSON extraction fails, create structured output based on agent type
    structured_output = {
        "agent_number": agent_number,
        "raw_text": raw_output,
        "extracted_data": {},
        "parsing_status": "text_parsed"
    }
    
    # Agent-specific parsing logic
    if agent_number == 1:  # Regulatory Intelligence
        structured_output["extracted_data"] = {
            "type": "regulatory_analysis",
            "regulations": [],
            "summary": raw_output[:500] + "..." if len(raw_output) > 500 else raw_output
        }
    elif agent_number == 2:  # Standards Framework
        structured_output["extracted_data"] = {
            "type": "standards_analysis",
            "frameworks": [],
            "summary": raw_output[:500] + "..." if len(raw_output) > 500 else raw_output
        }
    elif agent_number == 3:  # Multi-Level Maturity Controls (Updated)
        structured_output["extracted_data"] = {
            "type": "multi_level_maturity_controls",
            "maturity_framework": {
                "framework_name": "Progressive Cybersecurity Maturity Model",
                "levels_covered": ["Level 3 - Defined", "Level 4 - Managed", "Level 5 - Continuously Improving"]
            },
            "maturity_controls": [],
            "maturity_progression": {
                "level_3_to_4_roadmap": {},
                "level_4_to_5_roadmap": {}
            },
            "implementation_strategy": {},
            "summary": raw_output[:500] + "..." if len(raw_output) > 500 else raw_output
        }
    elif agent_number == 4:  # Documentation Expert
        structured_output["extracted_data"] = {
            "type": "documentation_expert",
            "documentation_framework": {},
            "deliverable_requirements": [],
            "deliverable_summary": {},
            "summary": raw_output[:500] + "..." if len(raw_output) > 500 else raw_output
        }
    elif agent_number == 5:  # Content Creator
        structured_output["extracted_data"] = {
            "type": "content_creator",
            "policy_suite": {},
            "policy_documents": [],
            "implementation_roadmap": {},
            "quality_assurance": {},
            "summary": raw_output[:500] + "..." if len(raw_output) > 500 else raw_output
        }
    
    # Try to extract key information using regex patterns
    lines = raw_output.split('\n')
    key_points = []
    for line in lines:
        line = line.strip()
        if line and (line.startswith('-') or line.startswith('•') or line.startswith('*')):
            key_points.append(line[1:].strip())
        elif line.endswith(':') and len(line) < 100:
            key_points.append(line)
    
    if key_points:
        structured_output["extracted_data"]["key_points"] = key_points[:10]  # Limit to first 10
    
    return structured_output

@app.route("/generate_excel_report", methods=["POST"])
def generate_excel_report():
    """Generate Excel report from research results"""
    try:
        data = request.get_json()
        
        if not data:
            return jsonify({"error": "No JSON data provided"}), 400
        
        consolidated_id = data.get("consolidated_id")
        output_dir = data.get("output_dir", "reports")
        
        if not consolidated_id:
            return jsonify({"error": "consolidated_id is required"}), 400
        
        logger.info(f"Generating Excel report for consolidated ID: {consolidated_id}")
        
        # Generate Excel report
        excel_path = create_excel_report_from_consolidated_id(collection, consolidated_id, output_dir)
        
        # Get file info
        file_size = os.path.getsize(excel_path)
        file_name = os.path.basename(excel_path)
        
        logger.info(f"Excel report generated: {excel_path} ({file_size} bytes)")
        
        return jsonify({
            "message": "Excel report generated successfully",
            "file_path": excel_path,
            "file_name": file_name,
            "file_size": file_size,
            "consolidated_id": consolidated_id,
            "sheets_included": [
                "Executive Summary",
                "Agent 1 - Regulatory Intelligence",
                "Agent 2 - Standards Framework", 
                "Agent 3 - Maturity Controls",
                "Agent 4 - Documentation Expert",
                "Agent 5 - Policy Content",
                "Implementation Timeline",
                "Compliance Matrix"
            ]
        })
        
    except Exception as e:
        logger.error(f"Error generating Excel report: {str(e)}")
        return jsonify({"error": f"Failed to generate Excel report: {str(e)}"}), 500

@app.route("/download_excel_report/<path:file_path>", methods=["GET"])
def download_excel_report(file_path):
    """Download generated Excel report"""
    try:
        if not os.path.exists(file_path):
            return jsonify({"error": "File not found"}), 404
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=os.path.basename(file_path),
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        logger.error(f"Error downloading Excel report: {str(e)}")
        return jsonify({"error": f"Failed to download Excel report: {str(e)}"}), 500

# Modified store_results function to automatically generate Excel report
def store_results(industry, location, agent_results, final_context):
    """Store results from agent execution and optionally generate Excel report"""
    stored_results = []
    
    for result_data in agent_results:
        if "error" in result_data:
            # Store error result
            doc = {
                "industry": industry,
                "country": location,
                "agent_number": result_data["agent_number"],
                "iteration": result_data["iteration"],
                "error": result_data["error"],
                "context_length": result_data["context_length"],
                "status": "failed",
                "execution_mode": "simplified",
                "created_at": datetime.utcnow()
            }
        else:
            # Parse and store successful result
            parsed_output = parse_structured_output(result_data["output"], result_data["agent_number"])
            
            doc = {
                "industry": industry,
                "country": location,
                "agent_number": result_data["agent_number"],
                "agent_role": result_data["agent_role"],
                "iteration": result_data["iteration"],
                "output": result_data["output"],
                "parsed_output": parsed_output,
                "context_length": result_data["context_length"],
                "output_length": len(result_data["output"]),
                "parsing_success": parsed_output is not None,
                "status": "completed",
                "execution_mode": "simplified",
                "created_at": datetime.utcnow()
            }
        
        inserted_id = collection.insert_one(doc).inserted_id
        stored_results.append({
            "agent_number": result_data["agent_number"],
            "document_id": str(inserted_id),
            "status": "stored",
            "iteration": result_data.get("iteration", 0)
        })
        
        logger.info(f"Stored Agent {result_data['agent_number']} results with ID: {inserted_id}")
    
    # Store final consolidated result
    consolidated_doc = {
        "industry": industry,
        "country": location,
        "type": "research_summary",
        "agent_sequence": [r.get("agent_number") for r in agent_results],
        "total_agents_executed": len([r for r in agent_results if "error" not in r]),
        "total_agents_failed": len([r for r in agent_results if "error" in r]),
        "final_context": final_context,
        "individual_results": stored_results,
        "execution_mode": "simplified",
        "created_at": datetime.utcnow(),
        "status": "completed"
    }
    
    consolidated_id = collection.insert_one(consolidated_doc).inserted_id
    
    # Auto-generate Excel report if all agents completed successfully
    excel_path = None
    excel_info = {}
    try:
        if len([r for r in agent_results if "error" not in r]) >= 3:  # If at least 3 agents completed
            excel_path = create_excel_report_from_consolidated_id(collection, str(consolidated_id))
            excel_info = {
                "excel_generated": True,
                "excel_path": excel_path,
                "excel_file_name": os.path.basename(excel_path),
                "excel_file_size": os.path.getsize(excel_path),
                "excel_created_at": datetime.utcnow()
            }
            
            # Update consolidated document with Excel info
            collection.update_one(
                {"_id": consolidated_id},
                {"$set": excel_info}
            )
            
            logger.info(f"Auto-generated Excel report: {excel_path}")
    except Exception as e:
        logger.error(f"Failed to auto-generate Excel report: {str(e)}")
        excel_info = {"excel_generated": False, "excel_error": str(e)}
    
    return stored_results, str(consolidated_id), excel_info

@app.route("/agents", methods=["GET"])
def get_available_agents():
    """Get information about all available agents"""
    return jsonify({
        "available_agents": get_agent_info(),
        "total_agents": 5,
        "execution_mode": "simplified",
        "agent_flow": "1 → 2 → 3 → 4 → 5",
        "description": "Simplified cybersecurity research API with 5 core agents",
        "default_behavior": "All agents (1-5) run automatically when only industry and country are provided",
        "usage": {
            "automatic": "POST /run_crew with only 'industry' and 'country' - runs all agents",
            "custom": "POST /run_crew with 'agents' parameter to specify which agents to run"
        }
    })

@app.route("/run_crew", methods=["POST"])
def run_crew():
    try:
        data = request.get_json()
        
        if not data:
            return jsonify({"error": "No JSON data provided"}), 400
            
        industry = data.get("industry")
        location = data.get("location") or data.get("country")
        
        if not industry or not location:
            return jsonify({"error": "Both 'industry' and 'location' are required"}), 400
        
        # Default: run all agents in sequence (1 → 2 → 3 → 4 → 5)
        requested_agents = [1, 2, 3, 4, 5]
        
        # If agents are specified, validate them (optional parameter)
        if "agents" in data:
            custom_agents = data.get("agents")
            if not isinstance(custom_agents, list) or not custom_agents:
                return jsonify({"error": "'agents' must be a non-empty list of agent numbers (1-5)"}), 400
            
            invalid_agents = [a for a in custom_agents if not isinstance(a, int) or a < 1 or a > 5]
            if invalid_agents:
                return jsonify({"error": f"Invalid agent numbers: {invalid_agents}. Must be integers between 1-5"}), 400
            
            requested_agents = custom_agents
        
        logger.info(f"Starting cybersecurity research for industry: {industry}, location: {location}, agents: {requested_agents}")
        
        # Create agent manager
        agent_manager = CyberResearchAgents(industry, location)
        
        # Run agents iteratively
        agent_results, final_context = agent_manager.run_agents_iteratively(requested_agents)
        
        if not agent_results:
            return jsonify({"error": "No agents could be executed"}), 400
        
        # Store results
        stored_results, consolidated_id, excel_info = store_results(industry, location, agent_results, final_context)
        
        agent_5_result = None
        for result in agent_results:
            if result.get("agent_number") == 5 and "error" not in result:
                agent_5_result = result
                break

        if agent_5_result:
            try:
                # Find the Agent 5 document in MongoDB
                from bson.objectid import ObjectId
                agent_5_doc = None
                stored_result_ref = None
                for stored_result in stored_results:
                    if stored_result["agent_number"] == 5:
                        agent_5_doc = collection.find_one({"_id": ObjectId(stored_result["document_id"])})
                        stored_result_ref = stored_result
                        break
                
                if agent_5_doc:
                    # Generate Word documents (now returns list of files locally)
                    created_documents = create_word_document_from_mongo_result(agent_5_doc)

                    # Upload to Google Drive as Google Docs
                    drive_info = None
                    try:
                        parent_id = os.getenv('GOOGLE_DRIVE_PARENT_FOLDER_ID')
                        uploader = GoogleDriveUploader(credentials_path="credientials.json")
                        if created_documents:
                            local_dir = os.path.dirname(created_documents[0])
                            suite_folder_name = os.path.basename(local_dir)
                            folder_id, uploaded = uploader.upload_directory(local_dir, folder_name=suite_folder_name, parent_id=parent_id)
                            drive_info = {
                                "folder_id": folder_id,
                                "files": uploaded
                            }
                    except Exception as drive_err:
                        logger.error(f"Google Drive upload failed: {drive_err}")

                    # Calculate total file size
                    total_size = sum(os.path.getsize(doc_path) for doc_path in created_documents if os.path.exists(doc_path))
                    
                    # Update MongoDB with paths and Drive links
                    update_doc = {
                        "word_documents_generated": True,
                        "word_document_paths": created_documents,
                        "word_documents_count": len(created_documents),
                        "total_file_size": total_size,
                        "word_documents_created_at": datetime.utcnow()
                    }
                    if drive_info:
                        update_doc.update({
                            "drive_folder_id": drive_info.get("folder_id"),
                            "drive_files": drive_info.get("files", [])
                        })

                    collection.update_one(
                        {"_id": ObjectId(stored_result_ref["document_id"])},
                        {"$set": update_doc}
                    )
                    
                    logger.info(f"Word documents generated: {len(created_documents)} files, Total size: {total_size} bytes")
                    if drive_info:
                        logger.info(f"Uploaded to Drive folder {drive_info['folder_id']}: {len(drive_info['files'])} files")
                
            except Exception as e:
                logger.error(f"Failed to generate Word documents: {str(e)}")
        # Calculate success metrics
        successful_agents = [r for r in agent_results if "error" not in r]
        failed_agents = [r for r in agent_results if "error" in r]
        
        logger.info(f"Research completed. Consolidated results stored with ID: {consolidated_id}")
        
        return jsonify({
            "message": "Cybersecurity research completed successfully",
            "consolidated_id": consolidated_id,
            "execution_mode": "simplified",
            "agent_flow": "1 → 2 → 3 → 4 → 5",
            "requested_agents": requested_agents,
            "successful_agents": len(successful_agents),
            "failed_agents": len(failed_agents),
            "individual_results": stored_results,
            "total_documents_created": len(stored_results) + 1,
            "final_context_length": len(final_context),
            "word_documents_generated": agent_5_result is not None,
            "word_documents_count": len(created_documents) if 'created_documents' in locals() else 0,
            "excel_report": excel_info,  # Add this line
            "research_summary": {
                "industry": industry,
                "country": location,
                "agents_requested": len(requested_agents),
                "agents_executed": len(successful_agents),
                "execution_sequence": [r.get("agent_number") for r in agent_results],
                "success_rate": f"{len(successful_agents)/len(requested_agents)*100:.1f}%"
            }
        })
            
    except Exception as e:
        logger.error(f"Error in run_crew: {str(e)}")
        
        error_doc = {
            "industry": data.get("industry") if data else None,
            "country": data.get("country") if data else None,
            "requested_agents": data.get("agents") if data else None,
            "type": "error_log",
            "execution_mode": "simplified",
            "error_message": str(e),
            "created_at": datetime.utcnow(),
            "status": "failed"
        }
        collection.insert_one(error_doc)
        
        return jsonify({"error": f"Cybersecurity research failed: {str(e)}"}), 500

@app.route("/results/<result_id>", methods=["GET"])
def get_results(result_id):
    """Get specific research results by ID"""
    try:
        from bson.objectid import ObjectId
        result = collection.find_one({"_id": ObjectId(result_id)})
        
        if not result:
            return jsonify({"error": "Result not found"}), 404
        
        # Convert ObjectId to string for JSON serialization
        result["_id"] = str(result["_id"])
        
        return jsonify(result)
    
    except Exception as e:
        logger.error(f"Error retrieving results: {str(e)}")
        return jsonify({"error": f"Failed to retrieve results: {str(e)}"}), 500

@app.route("/results", methods=["GET"])
def list_results():
    """List all research results with filtering options"""
    try:
        # Get query parameters
        industry = request.args.get("industry")
        country = request.args.get("country")
        agent_number = request.args.get("agent_number")
        execution_mode = request.args.get("execution_mode", "simplified")
        limit = int(request.args.get("limit", 10))
        include_summaries = request.args.get("include_summaries", "false").lower() == "true"
        
        # Build filter
        filter_query = {}
        if industry:
            filter_query["industry"] = industry
        if country:
            filter_query["country"] = country
        if agent_number:
            filter_query["agent_number"] = int(agent_number)
        if execution_mode:
            filter_query["execution_mode"] = execution_mode
        # Exclude consolidated summary docs by default
        if not include_summaries:
            filter_query["type"] = {"$ne": "research_summary"}
        
        # Query results
        results = list(collection.find(filter_query).limit(limit).sort("created_at", -1))
        
        # Convert ObjectIds to strings
        for result in results:
            result["_id"] = str(result["_id"])
        
        return jsonify({
            "results": results,
            "total": len(results),
            "filters": filter_query
        })
    
    except Exception as e:
        logger.error(f"Error listing results: {str(e)}")
        return jsonify({"error": f"Failed to list results: {str(e)}"}), 500

@app.route("/agent_sequence", methods=["GET"])
def get_agent_sequence():
    """Get the agent execution sequence"""
    return jsonify({
        "execution_mode": "simplified",
        "total_agents": 5,
        "agent_flow": "1 → 2 → 3 → 4 → 5",
        "flow_description": {
            "step_1": "Agent 1 (Regulatory Intelligence) → identifies regulations",
            "step_2": "Agent 2 (Standards Framework) → maps frameworks using Agent 1 output",
            "step_3": "Agent 3 (Maturity Controls) → defines controls using Agents 1-2 output",
            "step_4": "Agent 4 (Documentation Expert) → specifies documentation using Agents 1-3 output",
            "step_5": "Agent 5 (Content Creator) → creates policy documents using Agents 1-4 output"
        },
        "context_flow": "Each agent receives and builds upon the output from all previous agents",
        "benefits": [
            "Comprehensive cybersecurity compliance analysis",
            "Professional policy documentation creation",
            "Regulatory alignment and framework mapping",
            "Implementation guidance and roadmaps"
        ]
    })

@app.route("/run_single_agent", methods=["POST"])
def run_single_agent():
    """Run a single agent with custom context"""
    try:
        data = request.get_json()
        
        if not data:
            return jsonify({"error": "No JSON data provided"}), 400
            
        industry = data.get("industry")
        location = data.get("location") or data.get("country")
        agent_number = data.get("agent_number")
        custom_context = data.get("context", "")
        
        if not all([industry, location, agent_number]):
            return jsonify({"error": "industry, location, and agent_number are required"}), 400
        
        if not isinstance(agent_number, int) or agent_number < 1 or agent_number > 5:
            return jsonify({"error": "agent_number must be an integer between 1-5"}), 400
        
        logger.info(f"Running single Agent {agent_number} for industry: {industry}, location: {location}")
        
        # Create agent manager
        agent_manager = CyberResearchAgents(industry, location)
        
        # Get specific agent and task
        agent, task = agent_manager.get_agent_and_task(agent_number, custom_context)
        
        # Create crew with single agent
        crew = Crew(
            agents=[agent],
            tasks=[task],
            process=Process.sequential,
            verbose=True,
            memory=True,
            max_rpm=10
        )
        
        # Execute the crew
        result = crew.kickoff()
        
        # Parse and store result
        parsed_output = parse_structured_output(str(result), agent_number)
        
        doc = {
            "industry": industry,
            "country": location,
            "agent_number": agent_number,
            "agent_role": agent.role,
            "execution_mode": "single_agent",
            "custom_context_provided": len(custom_context) > 0,
            "context_length": len(custom_context),
            "output": str(result),
            "parsed_output": parsed_output,
            "output_length": len(str(result)),
            "parsing_success": parsed_output is not None,
            "status": "completed",
            "created_at": datetime.utcnow()
        }
        
        inserted_id = collection.insert_one(doc).inserted_id
        
        logger.info(f"Single Agent {agent_number} completed and stored with ID: {inserted_id}")
        
        return jsonify({
            "message": f"Agent {agent_number} executed successfully",
            "document_id": str(inserted_id),
            "agent_role": agent.role,
            "execution_mode": "single_agent",
            "context_length": len(custom_context),
            "output_length": len(str(result)),
            "parsing_success": parsed_output is not None,
            "result_preview": str(result)[:500] + "..." if len(str(result)) > 500 else str(result)
        })
        
    except Exception as e:
        logger.error(f"Error in run_single_agent: {str(e)}")
        return jsonify({"error": f"Single agent execution failed: {str(e)}"}), 500

if __name__ == "__main__":
    print("Starting Simplified Cybersecurity Research API...")
    print("=" * 60)
    print("EXECUTION MODE: SIMPLIFIED")
    print("Agents run sequentially, each building on previous outputs")
    print("=" * 60)
    print("\nAvailable endpoints:")
    print("- GET  /agents           - List all available agents")
    print("- GET  /agent_sequence   - Show execution flow")
    print("- POST /run_crew         - Start research with selected agents")
    print("- POST /run_single_agent - Run single agent with custom context")
    print("- GET  /results          - List all research results")
    print("- GET  /results/<id>     - Get specific research result")
    print("\n" + "=" * 60)
    print("SIMPLIFIED AGENT SEQUENCE:")
    print("1. Regulatory Intelligence → 2. Standards Framework")
    print("2. Standards Framework → 3. Maturity Controls")
    print("3. Maturity Controls → 4. Documentation Expert")
    print("4. Documentation Expert → 5. Content Creator")
    print("=" * 60)
    print("\nAGENT OVERVIEW:")
    print("- Agent 1: Identifies mandatory regulations and compliance requirements")
    print("- Agent 2: Maps cybersecurity frameworks to regulatory requirements")
    print("- Agent 3: Defines Level 5 maturity controls and implementations")
    print("- Agent 4: Specifies documentation and evidence requirements")
    print("- Agent 5: Creates complete, audit-ready policy documents")
    print("=" * 60)
    print("\nExample usage:")
    print("POST /run_crew")
    print('{"industry": "healthcare", "country": "USA"}  # Runs all 5 agents')
    print('{"industry": "healthcare", "country": "USA", "agents": [1, 4, 5]}  # Custom selection')
    print("\nPOST /run_single_agent")
    print('{"industry": "healthcare", "country": "USA", "agent_number": 5, "context": "Previous findings..."}')
    print("=" * 60)
    app.run(host="0.0.0.0", port=5000, debug=True)