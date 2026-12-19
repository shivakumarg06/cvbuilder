"""Build ATS-optimized, single-column 2-page DOCX and PDF resumes for Shiva Kumar G."""

from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import inch
from reportlab.lib.colors import HexColor
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    HRFlowable,
    KeepTogether,
    Table,
    TableStyle,
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

OUT_DIR = Path(__file__).resolve().parent.parent / "output" / "2026"
OUT_DIR.mkdir(parents=True, exist_ok=True)
BASENAME = "Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026"
DOCX_PATH = OUT_DIR / f"{BASENAME}.docx"
PDF_PATH = OUT_DIR / f"{BASENAME}.pdf"

NAVY_HEX = "#1B365D"
SLATE_HEX = "#44546A"
TEXT_HEX = "#222222"
RULE_HEX = "#1B365D"
SUBRULE_HEX = "#CBD5E1"
LINK_HEX = "#1D4ED8"

NAVY = RGBColor(0x1B, 0x36, 0x5D)
SLATE = RGBColor(0x44, 0x54, 0x6A)
TEXT = RGBColor(0x22, 0x22, 0x22)
LINK = RGBColor(0x1D, 0x4E, 0xD8)

# ---------------------------------------------------------------------------
# Structured CV Content (single source of truth for both DOCX and PDF)
# ---------------------------------------------------------------------------

NAME = "SHIVA KUMAR G"
HEADLINE = "Senior Lead Azure Infrastructure & Automation Engineer | Cloud Architecture & Azure DevOps"
CONTACT_LOCATION = "Bengaluru, Karnataka, India"
CONTACT_PHONE = "+91 89043 85121"
CONTACT_EMAIL = "shivakumarg06@gmail.com"
CONTACT_LINKEDIN = "https://www.linkedin.com/in/shivakumarg06"

SUMMARY_SEGMENTS = [
    ("Senior Lead Azure Infrastructure & Automation Engineer with ", False),
    ("16+ years of IT experience", True),
    (", including ", False),
    ("9+ years specializing in Microsoft Azure, Infrastructure as Code (IaC), and Azure DevOps", True),
    (
        ", backed by deep foundations in enterprise systems and network administration. "
        "Proven track record architecting secure, resilient Azure Landing Zones and enterprise platforms, "
        "and driving automation-first delivery using ",
        False,
    ),
    (
        "PowerShell, Azure CLI, ARM Templates, Azure Bicep, Private Bicep Registry (ACR), Template Specs, Azure Deployment Stacks, GitHub, and Azure Pipelines (YAML)",
        True,
    ),
    (", with hands-on exposure to ", False),
    ("Terraform", True),
    (
        " for multi-cloud environments. Experienced in leading engineering teams, enforcing CI/CD, security, "
        "and Pull Request (PR) governance aligned with the ",
        False,
    ),
    ("Azure Well-Architected Framework", True),
    (", and integrating ", False),
    ("AI-assisted engineering workflows", True),
    (
        " (including GitHub Copilot, Azure OpenAI, and AI-driven Terraform-to-Bicep/AVM migrations) to accelerate delivery, strengthen quality control, "
        "and automate guardrails. Microsoft Certified DevOps Engineer Expert (AZ-400) and Azure Administrator Associate (AZ-104).",
        False,
    ),
]

SKILLS = [
    (
        "Cloud & Architecture",
        "Microsoft Azure, GCP (Terraform), Azure Landing Zones (CAF), Well-Architected Framework, Virtual WAN/Hub, "
        "BGP & Aruba Silver Peak SD-WAN, DR & Cyber Recovery Zones, DNS, Private Endpoints, FinOps, Azure OpenAI & ML",
    ),
    (
        "IaC & Scripting (Primary)",
        "PowerShell, Azure CLI, ARM Templates, Azure Blueprints, Template Specs, Azure Bicep, AVM, "
        "Private Bicep Registry (ACR), Azure Deployment Stacks, Azure Pipelines YAML, What-If, REST API, Python",
    ),
    ("IaC (Secondary)", "Terraform, Terraform Cloud (Azure & GCP multi-cloud)"),
    (
        "CI/CD & DevOps",
        "Azure DevOps (Boards, Repos, Pipelines, Artifacts), Service Connections & Variable Groups, Approval Gates, PSRule for Azure, "
        "Managed DevOps Pools, Self-Hosted Agents (VM, VMSS, Container Apps), Git, GitHub, Branch Policies & PR Governance",
    ),
    (
        "AI-Assisted Engineering",
        "GitHub Copilot, Azure OpenAI Service, AI-Driven IaC Migration (Terraform to Bicep/AVM), "
        "Automated IaC/Code Quality Control, AI-Assisted PR Review & Guardrails, Automated Runbook Generation",
    ),
    (
        "IaaS, PaaS & Containers",
        "IaaS (Azure VMs, VMSS, Storage, Managed Disks), PaaS (App Service, Functions, Azure SQL), "
        "Docker, Azure Container Instances (ACI – Linux/Windows), Container Apps, ACR, Linux, Windows Server, AD, DNS",
    ),
    (
        "Security, Governance & Identity",
        "Microsoft Entra ID (Azure AD), Managed Identities, Azure Key Vault, IAM / RBAC, Management Groups, "
        "Azure Policy, Defender for Cloud, CrowdStrike, Zscaler, NSGs, WAF, VPN & ExpressRoute, Azure Firewall (Basic), Security Ops Support",
    ),
    (
        "Monitoring & Operations",
        "Azure Monitor, Log Analytics, KQL, Azure Resource Graph (ARG), Application Insights, Alerts & Dashboards, "
        "Azure Automation Accounts, ServiceNow, Nagios, ManageEngine",
    ),
]

EXPERIENCE = [
    {
        "company": "Birlasoft",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Apr 2025 – Present",
        "title": "Senior Lead – Azure Infrastructure & Automation Engineer",
        "meta": "Client: Sompo",
        "groups": [
            (
                None,
                [
                    [
                        ("Lead and mentor Azure/DevOps engineers (accelerating new-hire onboarding on SOPs and standards), co-designing architectures across ", False),
                        ("AI/ML, insurance, financial billing, web, and core platforms", True),
                        (" while modernizing legacy systems.", False),
                    ],
                    [
                        ("Built the ", False),
                        ("IaC platform from scratch", True),
                        ("—defining ", False),
                        ("naming conventions, Azure Policy, auditing, cost optimization, Resource Requirement Sheets, and an intake ticketing workflow", True),
                        ("—for full multi-project lifecycle management.", False),
                    ],
                    [
                        ("Architect and manage ", False),
                        ("DR & Cyber Recovery Zones, Virtual WAN/Hub, BGP, Aruba Silver Peak SD-WAN, DNS, NSGs, IAM", True),
                        (", Private Endpoints, Key Vault, and ", False),
                        ("CrowdStrike/Zscaler", True),
                        (" supporting security & ops teams.", False),
                    ],
                    [
                        ("Built multi-cloud core designs (", False),
                        ("Azure & GCP via Terraform/Terraform Cloud", True),
                        (") and migrated ARM-based ", False),
                        ("Blueprints & Template Specs to Bicep modules (AVM/Private Registry), Deployment Stacks, YAML & Docker", True),
                        (".", False),
                    ],
                    [
                        ("Lead an ", False),
                        ("AI-driven Terraform-to-Azure Bicep migration", True),
                        (" using ", False),
                        ("GitHub Copilot, Azure OpenAI Service, and AVM", True),
                        (" to convert legacy HCL modules and publish standardized modules to ", False),
                        ("Private Bicep Registry (ACR) and Template Specs", True),
                        (".", False),
                    ],
                    [
                        ("Design, provision, and maintain ", False),
                        ("self-hosted build agents & Managed DevOps Pools", True),
                        (" (authoring VM, VMSS, Container Apps/ACI decision docs) and enforce ", False),
                        ("AI-assisted PR guardrails", True),
                        (" (branch policies, approval gates, PSRule for Azure).", False),
                    ],
                ],
            ),
        ],
    },
    {
        "company": "LTIMindtree",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Aug 2019 – Mar 2025",
        "title": "Specialist – Cloud Services and Software (Azure | Azure DevOps | Infrastructure Automation)",
        "meta": "Client: PAREXEL International",
        "groups": [
            (
                None,
                [
                    [
                        ("Provisioned and maintained ", False),
                        ("multiple Azure Landing Zone projects", True),
                        (" via full ", False),
                        ("IaC lifecycle management", True),
                        (" (", False),
                        ("ARM Templates, Azure Bicep, PowerShell Template Specs, Azure CLI, and Azure Pipelines YAML", True),
                        ("), contributing to the ", False),
                        ("Practice team", True),
                        (" to improve delivery processes.", False),
                    ],
                    [
                        ("Built and managed multi-cloud delivery pipelines using ", False),
                        ("Terraform, Terraform Cloud, and Azure DevOps", True),
                        (" (Boards, Repos, Pipelines, Artifacts, Service Connections, and Variable Groups) where required by client architecture.", False),
                    ],
                    [
                        ("Architected Azure network topologies (Virtual WAN, Hub-and-Spoke, NSGs, basic Azure Firewall) and documented specifications in Azure Resource Requirement Sheets across enterprise client engagements.", False),
                    ],
                    [
                        ("Implemented Azure governance and DevOps access control via ", False),
                        ("Management Groups, Azure Policy, RBAC/Entra ID, naming/tagging, and Azure Resource Graph (ARG)", True),
                        (", standardizing organization-wide CI/CD and project onboarding.", False),
                    ],
                    [
                        ("Supported ", False),
                        ("IaaS, PaaS, and containerized workloads", True),
                        (" (VMs/VMSS, App Service, Functions, Docker, ACI [Linux/Windows], ACR, Container Apps) with observability via ", False),
                        ("Azure Monitor, Log Analytics (KQL), and Application Insights", True),
                        ("; provided PoC design recommendations.", False),
                    ],
                    [
                        ("Automated operational and FinOps workflows using PowerShell, Azure CLI, and Azure Automation Accounts, including snapshot creation/deletion, backups, resource group locking, deployment cleanup, and automated cost reporting.", False),
                    ],
                ],
            ),
        ],
    },
    {
        "company": "Lakeba",
        "location": "Coimbatore, Tamil Nadu, India",
        "dates": "Nov 2018 – Aug 2019",
        "title": "DevOps Engineer",
        "meta": "Clients: Ezidox, Verimoto, 360Degree",
        "groups": [
            (
                None,
                [
                    [
                        ("Automated Azure application and web server infrastructure provisioning using ", False),
                        ("ARM Templates", True),
                        (" and ", False),
                        ("PowerShell", True),
                        (", delivering a repeatable one-click deployment solution across Dev, Stage, QA, and Prod environments.", False),
                    ],
                    [
                        ("Built and managed CI/CD release pipelines in ", False),
                        ("Azure DevOps", True),
                        (" across Azure, DigitalOcean, and traditional hosting for websites, backend APIs, and Android/iOS mobile apps.", False),
                    ],
                    [
                        ("Configured and maintained self-hosted build and release agents across ", False),
                        ("Linux, macOS, and Windows", True),
                        (" for cross-platform automated delivery.", False),
                    ],
                    [
                        ("Enforced environment configuration standards across Dev, Stage, QA, and Prod, owning server configuration, release controls, and deployments.", False),
                    ],
                    [
                        ("Streamlined release methods and app distribution workflows under Agile methodology, accelerating delivery across corporate applications.", False),
                    ],
                    [
                        ("Administered Git repos, access control, Agile boards, production troubleshooting, and knowledge-transfer sessions for support teams.", False),
                    ],
                ],
            )
        ],
    },
    {
        "company": "People10 Technosoft",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Feb 2017 – Oct 2018",
        "title": "IT Support Engineer (Cloud & Infrastructure)",
        "meta": None,
        "groups": [
            (
                None,
                [
                    [
                        ("Designed, built, and maintained hybrid cloud and on-premises infrastructure across ", False),
                        ("Microsoft Azure, DigitalOcean", True),
                        (", and virtualized local servers (VMs, storage, networking), optimizing resource allocation and scalability.", False),
                    ],
                    [
                        ("Adopted DevOps automation using ", False),
                        ("Azure DevOps, Jenkins, Ansible, Docker", True),
                        (", and scripting to establish source control, CI/CD pipelines, and streamlined operational workflows.", False),
                    ],
                    [
                        ("Deployed and managed firewalls, Web Application Firewalls (WAF), application control, Quality of Service (QoS), and utilization monitoring to strengthen security and uptime.", False),
                    ],
                    [
                        ("Configured and maintained ", False),
                        ("site-to-site VPN tunnels", True),
                        (", virtualized servers, L3 switches, WLANs, and subnetting for reliable segmented connectivity.", False),
                    ],
                    [
                        ("Coordinated directly with clients to assess technical needs and deliver tailored cloud and infrastructure solutions.", False),
                    ],
                    [
                        ("Established and sustained an IT support ticketing system, improving incident response times and end-user tracking.", False),
                    ],
                ],
            )
        ],
    },
    {
        "company": "Moonshots Internet",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Jan 2016 – Dec 2016",
        "title": "IT Engineer",
        "meta": None,
        "groups": [
            (
                None,
                [
                    [
                        ("Supported cloud adoption and early DevOps transition on ", False),
                        ("Azure", True),
                        (" and ", False),
                        ("AWS", True),
                        (", setting up CI/CD workflows and source control with ", False),
                        ("Azure DevOps, Jenkins, and Git", True),
                        (".", False),
                    ],
                    [
                        ("Configured L3 switches, WLANs, subnet masks, centralized access points, ISP links, branch-office firewalls, and ", False),
                        ("site-to-site VPN tunnels", True),
                        (" connecting remote offices to Azure.", False),
                    ],
                    [
                        ("Administered Active Directory, DNS, Remote Desktop Services, centralized Tally server, and business-critical cloud/on-prem apps.", False),
                    ],
                    [
                        ("Introduced centralized antivirus protection across endpoints and servers to safeguard organizational data and operational continuity.", False),
                    ],
                ],
            )
        ],
    },
    {
        "company": "OPT IT Technologies",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Aug 2014 – Dec 2015",
        "title": "System Engineer",
        "meta": None,
        "groups": [
            (
                None,
                [
                    [
                        ("Configured and maintained Layer 3 switches, WLANs, and firewall policies on ", False),
                        ("Cyberoam and SonicWall", True),
                        (" devices for secure, high-performance network operations.", False),
                    ],
                    [
                        ("Managed physical servers and supported ", False),
                        ("AWS compute resources", True),
                        ("; leveraged ", False),
                        ("Nagios", True),
                        (" for proactive system health monitoring and ", False),
                        ("ManageEngine", True),
                        (" for IT ticketing and SLA tracking.", False),
                    ],
                    [
                        ("Handled IT asset management, vendor coordination, billing/invoicing, and compliance-focused operational support across enterprise endpoints.", False),
                    ],
                ],
            )
        ],
    },
    {
        "company": "LabourNet Services",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Jun 2010 – Aug 2014",
        "title": "IT Executive",
        "meta": None,
        "groups": [
            (
                None,
                [
                    [
                        ("Managed IT assets, incident tracking, and prompt issue resolution using ", False),
                        ("Mantis Bug Tracker", True),
                        (" to maintain smooth daily operations.", False),
                    ],
                    [
                        ("Installed, configured, and supported operating systems and business applications across laptops and desktops organization-wide.", False),
                    ],
                ],
            )
        ],
    },
]

EARLY_CAREER = []

CERTIFICATIONS = [
    (
        "AZ-400: ",
        "Microsoft Certified: DevOps Engineer Expert — Active (Earned Nov 2020 | Valid through Nov 2027)",
        "https://learn.microsoft.com/en-in/users/shivakumarg06/credentials/certification/devops-engineer?tab=credentials-tab",
    ),
    (
        "AZ-104: ",
        "Microsoft Certified: Azure Administrator Associate — Active (Earned Nov 2020 | Valid through Nov 2027)",
        "https://learn.microsoft.com/en-in/users/shivakumarg06/credentials/certification/azure-administrator?tab=credentials-tab",
    ),
    (
        "AZ-900: ",
        "Microsoft Certified: Azure Fundamentals — Active (Earned Nov 2022)",
        "https://learn.microsoft.com/en-in/users/shivakumarg06/credentials/certification/azure-fundamentals?tab=credentials-tab",
    ),
    (
        "MCTS (70-640): ",
        "Windows Server 2008 Active Directory, Configuration — Active (Earned Sep 2013)",
        "https://learn.microsoft.com/en-in/users/shivakumarg06/credentials/certification-o-/nouid.1078?tab=credentials-tab",
    ),
    (
        "MCP: ",
        "Microsoft Certified Professional — Active (Earned Sep 2013)",
        "https://learn.microsoft.com/en-in/users/shivakumarg06/credentials/certification-o-/nouid.1519?tab=credentials-tab",
    ),
    ("70-646: ", "Pro: Windows Server 2008, Server Administrator", None),
    ("70-642: ", "TS: Windows Server 2008 Network Infrastructure, Configuring", None),
]

AWARDS = (
    "Infrastructure Automation Expert  |  Excellence in On-Time Delivery and Efficiency  |  "
    "Client Appreciation Awards  |  Spot Award"
)

EDUCATION = (
    "Bachelor of Commerce (B.Com), Specialization in Information Technology",
    "Bangalore University",
    "2010 – 2013",
)

LANGUAGES = "English  |  Kannada  |  Tamil  |  Hindi"

# ---------------------------------------------------------------------------
# DOCX Builder (python-docx, strictly single-column, no layout tables)
# ---------------------------------------------------------------------------


def set_para_bottom_border(paragraph, color_hex="1B365D", sz="8", space="2"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), space)
    bottom.set(qn("w:color"), color_hex)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_hyperlink(paragraph, text, url, font_name="Calibri", font_size=8.8, color_hex="1D4ED8"):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rPr.append(rFonts)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)

    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(szCs)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def style_run(run, name="Calibri", size=9.2, bold=False, italic=False, color=TEXT):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)


def add_section_heading(doc, text, space_before=8, space_after=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper())
    style_run(r, size=10.2, bold=True, color=NAVY)
    set_para_bottom_border(p, color_hex="1B365D", sz="8", space="2")
    return p


def add_bullet(doc, segments, space_after=1.6, left_indent=0.18, size=9.0, line_spacing=1.08):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(left_indent)
    p.paragraph_format.first_line_indent = Inches(-0.11)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    b = p.add_run("•  ")
    style_run(b, size=size, bold=True, color=NAVY)
    for txt, is_bold in segments:
        r = p.add_run(txt)
        style_run(r, size=size, bold=is_bold, color=TEXT)
    return p


def build_docx(path: Path):
    doc = Document()

    # Document metadata
    doc.core_properties.title = "Shiva Kumar G - Senior Lead Azure Infrastructure & Automation Engineer"
    doc.core_properties.author = "Shiva Kumar G"
    doc.core_properties.subject = "Resume / CV - Azure Infrastructure, IaC, Azure DevOps, AI Automation"
    doc.core_properties.keywords = (
        "Azure, Landing Zones, Azure DevOps, IaC, PowerShell, Azure CLI, ARM, Bicep, "
        "Deployment Stacks, Template Specs, PSRule, YAML, Terraform, Docker, ACI, ACR, Container Apps, "
        "Entra ID, Azure Policy, Azure Monitor, GitHub Copilot, Azure OpenAI, AZ-400, AZ-104"
    )

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    # Slightly adjust DOCX margins so Birlasoft + LTIMindtree fit cleanly on page 1
    section.top_margin = Inches(0.38)
    section.bottom_margin = Inches(0.36)
    section.left_margin = Inches(0.52)
    section.right_margin = Inches(0.52)
    content_width = Inches(7.46)

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.0)
    normal.font.color.rgb = TEXT

    # Header: Name
    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(1.5)
    r_name = p_name.add_run(NAME)
    style_run(r_name, size=20.0, bold=True, color=NAVY)

    # Headline
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(0)
    p_hl.paragraph_format.space_after = Pt(2.5)
    r_hl = p_hl.add_run(HEADLINE)
    style_run(r_hl, size=10.2, bold=True, color=SLATE)

    # Contact line
    p_ct = doc.add_paragraph()
    p_ct.paragraph_format.space_before = Pt(0)
    p_ct.paragraph_format.space_after = Pt(4)
    for part in [f"{CONTACT_LOCATION}  |  {CONTACT_PHONE}  |  "]:
        r = p_ct.add_run(part)
        style_run(r, size=8.8, color=TEXT)
    add_hyperlink(p_ct, CONTACT_EMAIL, f"mailto:{CONTACT_EMAIL}", font_size=8.8)
    r_sep = p_ct.add_run("  |  ")
    style_run(r_sep, size=8.8, color=TEXT)
    add_hyperlink(p_ct, CONTACT_LINKEDIN, CONTACT_LINKEDIN, font_size=8.8)
    set_para_bottom_border(p_ct, color_hex="CBD5E1", sz="6", space="4")

    # Summary
    add_section_heading(doc, "Professional Summary", space_before=6, space_after=3)
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(0)
    p_sum.paragraph_format.space_after = Pt(2)
    p_sum.paragraph_format.line_spacing = 1.12
    for txt, is_bold in SUMMARY_SEGMENTS:
        r = p_sum.add_run(txt)
        style_run(r, size=9.0, bold=is_bold, color=TEXT)

    # Slightly tighten vertical padding for DOCX so LTIMindtree stays cleanly on page 1
    add_section_heading(doc, "Core Technical Skills", space_before=6, space_after=2.5)
    for cat, items in SKILLS:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.14)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.1)
        p.paragraph_format.line_spacing = 1.04
        r1 = p.add_run(f"{cat}: ")
        style_run(r1, size=8.75, bold=True, color=NAVY)
        r2 = p.add_run(items)
        style_run(r2, size=8.75, color=TEXT)

    # Experience
    add_section_heading(doc, "Professional Experience", space_before=7, space_after=3)
    for idx, job in enumerate(EXPERIENCE):
        p_co = doc.add_paragraph()
        p_co.paragraph_format.space_before = Pt(0 if idx == 0 else 6)
        p_co.paragraph_format.space_after = Pt(0.5)
        p_co.paragraph_format.keep_with_next = True
        p_co.paragraph_format.tab_stops.add_tab_stop(content_width, WD_TAB_ALIGNMENT.RIGHT)
        r_co = p_co.add_run(job["company"])
        style_run(r_co, size=10.2, bold=True, color=NAVY)
        r_loc = p_co.add_run(f" — {job['location']}")
        style_run(r_loc, size=9.0, bold=False, color=SLATE)
        r_dt = p_co.add_run(f"\t{job['dates']}")
        style_run(r_dt, size=9.0, bold=True, color=SLATE)

        p_ti = doc.add_paragraph()
        p_ti.paragraph_format.space_before = Pt(0)
        p_ti.paragraph_format.space_after = Pt(1.5 if not job["meta"] else 0.5)
        p_ti.paragraph_format.keep_with_next = True
        r_ti = p_ti.add_run(job["title"])
        style_run(r_ti, size=9.3, bold=True, italic=False, color=TEXT)

        if job["meta"]:
            p_m = doc.add_paragraph()
            p_m.paragraph_format.space_before = Pt(0)
            p_m.paragraph_format.space_after = Pt(2)
            p_m.paragraph_format.keep_with_next = True
            r_m = p_m.add_run(job["meta"])
            style_run(r_m, size=8.5, italic=True, color=SLATE)

        for grp_name, bullets in job["groups"]:
            if grp_name:
                p_g = doc.add_paragraph()
                p_g.paragraph_format.space_before = Pt(3)
                p_g.paragraph_format.space_after = Pt(1)
                p_g.paragraph_format.keep_with_next = True
                r_g = p_g.add_run(grp_name)
                style_run(r_g, size=9.0, bold=True, color=SLATE)
            for b_segs in bullets:
                add_bullet(doc, b_segs, space_after=1.5, size=8.9, line_spacing=1.08)

    # Early Career (only rendered if populated)
    if EARLY_CAREER:
        p_ec = doc.add_paragraph()
        p_ec.paragraph_format.space_before = Pt(6)
        p_ec.paragraph_format.space_after = Pt(1.5)
        p_ec.paragraph_format.keep_with_next = True
        r_ec = p_ec.add_run("Early Career Experience (2010 – 2015)")
        style_run(r_ec, size=9.6, bold=True, color=NAVY)
        for role, dates, desc in EARLY_CAREER:
            lead = f"{role} ({dates}): " if dates else f"{role}: "
            add_bullet(
                doc,
                [(lead, True), (desc, False)],
                space_after=2.0,
                size=8.85,
                line_spacing=1.10,
            )

    # Certifications (plain text, no hyperlinks)
    add_section_heading(doc, "Certifications", space_before=7, space_after=3)
    for lead, body, _url in CERTIFICATIONS:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.11)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.4)
        p.paragraph_format.line_spacing = 1.06
        b = p.add_run("•  ")
        style_run(b, size=8.9, bold=True, color=NAVY)
        r_lead = p.add_run(lead)
        style_run(r_lead, size=8.9, bold=True, color=TEXT)
        if " — " in body:
            cert_name, cert_status = body.split(" — ", 1)
            r_cn = p.add_run(cert_name)
            style_run(r_cn, size=8.9, color=TEXT)
            r_st = p.add_run(f" — {cert_status}")
            style_run(r_st, size=8.7, color=SLATE)
        else:
            r_b = p.add_run(body)
            style_run(r_b, size=8.9, color=TEXT)

    # Awards
    add_section_heading(doc, "Awards & Recognition", space_before=7, space_after=3)
    p_aw = doc.add_paragraph()
    p_aw.paragraph_format.space_before = Pt(0)
    p_aw.paragraph_format.space_after = Pt(1.5)
    r_aw = p_aw.add_run(AWARDS)
    style_run(r_aw, size=8.9, color=TEXT)

    # Education
    add_section_heading(doc, "Education", space_before=7, space_after=3)
    p_ed = doc.add_paragraph()
    p_ed.paragraph_format.space_before = Pt(0)
    p_ed.paragraph_format.space_after = Pt(0)
    p_ed.paragraph_format.tab_stops.add_tab_stop(content_width, WD_TAB_ALIGNMENT.RIGHT)
    r_deg = p_ed.add_run(EDUCATION[0])
    style_run(r_deg, size=9.1, bold=True, color=TEXT)
    r_yr = p_ed.add_run(f"\t{EDUCATION[2]}")
    style_run(r_yr, size=8.9, bold=True, color=SLATE)
    p_uni = doc.add_paragraph()
    p_uni.paragraph_format.space_before = Pt(0.5)
    p_uni.paragraph_format.space_after = Pt(0)
    r_uni = p_uni.add_run(EDUCATION[1])
    style_run(r_uni, size=8.9, color=SLATE)

    # Languages
    add_section_heading(doc, "Languages", space_before=6.5, space_after=2.5)
    p_lang = doc.add_paragraph()
    p_lang.paragraph_format.space_before = Pt(0)
    p_lang.paragraph_format.space_after = Pt(0)
    r_lang = p_lang.add_run(LANGUAGES)
    style_run(r_lang, size=8.9, color=TEXT)

    doc.save(str(path))
    print(f"DOCX saved: {path}")


# ---------------------------------------------------------------------------
# PDF Builder (ReportLab, single-column ATS-safe text PDF)
# ---------------------------------------------------------------------------


def escape_xml(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def segs_to_markup(segments) -> str:
    out = []
    for txt, is_bold in segments:
        e = escape_xml(txt)
        out.append(f"<b>{e}</b>" if is_bold else e)
    return "".join(out)


def register_fonts():
    # Use clean system Arial/Calibri if present for Unicode bullet & dash rendering
    win_fonts = Path(r"C:\Windows\Fonts")
    candidates = [
        ("Calibri", "calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
        ("Arial", "arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
    ]
    for fam, reg, bold, ital, bi in candidates:
        if all((win_fonts / f).exists() for f in (reg, bold, ital, bi)):
            pdfmetrics.registerFont(TTFont(fam, str(win_fonts / reg)))
            pdfmetrics.registerFont(TTFont(f"{fam}-Bold", str(win_fonts / bold)))
            pdfmetrics.registerFont(TTFont(f"{fam}-Italic", str(win_fonts / ital)))
            pdfmetrics.registerFont(TTFont(f"{fam}-BoldItalic", str(win_fonts / bi)))
            pdfmetrics.registerFontFamily(
                fam,
                normal=fam,
                bold=f"{fam}-Bold",
                italic=f"{fam}-Italic",
                boldItalic=f"{fam}-BoldItalic",
            )
            return fam
    return "Helvetica"


def build_pdf(path: Path):
    fam = register_fonts()
    fam_bold = f"{fam}-Bold" if fam != "Helvetica" else "Helvetica-Bold"
    fam_italic = f"{fam}-Italic" if fam != "Helvetica" else "Helvetica-Oblique"

    left_margin = 0.52 * inch
    right_margin = 0.52 * inch
    top_margin = 0.36 * inch
    bottom_margin = 0.36 * inch
    usable_w = LETTER[0] - left_margin - right_margin

    doc = SimpleDocTemplate(
        str(path),
        pagesize=LETTER,
        leftMargin=left_margin,
        rightMargin=right_margin,
        topMargin=top_margin,
        bottomMargin=bottom_margin,
        title="Shiva Kumar G - Senior Lead Azure Infrastructure & Automation Engineer",
        author="Shiva Kumar G",
        subject="Resume / CV - Azure Infrastructure, IaC, Azure DevOps, AI Automation",
        keywords=(
            "Azure, Azure Landing Zones, Well-Architected Framework, Azure DevOps, Infrastructure as Code, "
            "PowerShell, Azure CLI, ARM Templates, Azure Bicep, Azure Verified Modules, Template Specs, "
            "Azure Deployment Stacks, PSRule for Azure, Azure Resource Graph, YAML, Terraform, "
            "Docker, ACI, ACR, Azure Container Apps, Entra ID, Key Vault, Azure Policy, Defender for Cloud, "
            "Azure Monitor, Log Analytics, KQL, GitHub Copilot, Azure OpenAI, AI Automation, PR Governance, FinOps, AZ-400, AZ-104"
        ),
    )

    s_name = ParagraphStyle(
        "Name",
        fontName=fam_bold,
        fontSize=19.5,
        leading=21.5,
        textColor=HexColor(NAVY_HEX),
        spaceAfter=1,
        alignment=TA_LEFT,
    )
    s_hl = ParagraphStyle(
        "Headline",
        fontName=fam_bold,
        fontSize=10.0,
        leading=12,
        textColor=HexColor(SLATE_HEX),
        spaceAfter=1.8,
    )
    s_contact = ParagraphStyle(
        "Contact",
        fontName=fam,
        fontSize=8.65,
        leading=11,
        textColor=HexColor(TEXT_HEX),
        spaceAfter=2.5,
    )
    s_sec = ParagraphStyle(
        "Section",
        fontName=fam_bold,
        fontSize=10.1,
        leading=12,
        textColor=HexColor(NAVY_HEX),
        spaceBefore=8,
        spaceAfter=1.5,
        keepWithNext=True,
    )
    s_body = ParagraphStyle(
        "Body",
        fontName=fam,
        fontSize=8.9,
        leading=11.4,
        textColor=HexColor(TEXT_HEX),
        spaceAfter=1.5,
    )
    s_skill = ParagraphStyle(
        "Skill",
        fontName=fam,
        fontSize=8.65,
        leading=10.6,
        leftIndent=10,
        firstLineIndent=-10,
        textColor=HexColor(TEXT_HEX),
        spaceAfter=1.0,
    )
    s_company = ParagraphStyle(
        "Company",
        fontName=fam_bold,
        fontSize=10.1,
        leading=12.5,
        textColor=HexColor(NAVY_HEX),
    )
    s_date = ParagraphStyle(
        "Date",
        fontName=fam_bold,
        fontSize=8.9,
        leading=12.5,
        textColor=HexColor(SLATE_HEX),
        alignment=2,  # RIGHT
    )
    s_title = ParagraphStyle(
        "Title",
        fontName=fam_bold,
        fontSize=9.2,
        leading=11.5,
        textColor=HexColor(TEXT_HEX),
        spaceAfter=0.5,
        keepWithNext=True,
    )
    s_meta = ParagraphStyle(
        "Meta",
        fontName=fam_italic,
        fontSize=8.5,
        leading=10.8,
        textColor=HexColor(SLATE_HEX),
        spaceAfter=2.2,
        keepWithNext=True,
    )
    s_group = ParagraphStyle(
        "Group",
        fontName=fam_bold,
        fontSize=8.95,
        leading=10.8,
        textColor=HexColor(SLATE_HEX),
        spaceBefore=2.6,
        spaceAfter=1.1,
        keepWithNext=True,
    )
    s_bullet = ParagraphStyle(
        "Bullet",
        fontName=fam,
        fontSize=8.65,
        leading=10.65,
        leftIndent=13,
        firstLineIndent=-8.5,
        textColor=HexColor(TEXT_HEX),
        spaceAfter=1.05,
    )

    story = []

    def add_sec(label, space_before=8):
        st = ParagraphStyle(
            f"Sec_{label}",
            parent=s_sec,
            spaceBefore=space_before,
        )
        story.append(Paragraph(escape_xml(label.upper()), st))
        story.append(
            HRFlowable(
                width="100%",
                thickness=0.9,
                color=HexColor(RULE_HEX),
                spaceBefore=0,
                spaceAfter=2.5,
            )
        )

    def lr_row(left_html, right_html, top_pad=0, bottom_pad=0.5):
        tbl = Table(
            [[Paragraph(left_html, s_company), Paragraph(right_html, s_date)]],
            colWidths=[usable_w * 0.77, usable_w * 0.23],
        )
        tbl.setStyle(
            TableStyle(
                [
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), top_pad),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), bottom_pad),
                    ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
                ]
            )
        )
        return tbl

    # Header
    story.append(Paragraph(escape_xml(NAME), s_name))
    story.append(Paragraph(escape_xml(HEADLINE), s_hl))
    contact_html = (
        f'{escape_xml(CONTACT_LOCATION)}  |  {escape_xml(CONTACT_PHONE)}  |  '
        f'<a href="mailto:{CONTACT_EMAIL}" color="{LINK_HEX}"><u>{CONTACT_EMAIL}</u></a>  |  '
        f'<a href="{CONTACT_LINKEDIN}" color="{LINK_HEX}"><u>{CONTACT_LINKEDIN}</u></a>'
    )
    story.append(Paragraph(contact_html, s_contact))
    story.append(
        HRFlowable(
            width="100%",
            thickness=0.75,
            color=HexColor(SUBRULE_HEX),
            spaceBefore=0,
            spaceAfter=2,
        )
    )

    # Summary
    add_sec("Professional Summary", space_before=4.5)
    story.append(Paragraph(segs_to_markup(SUMMARY_SEGMENTS), s_body))

    # Core Technical Skills
    add_sec("Core Technical Skills", space_before=5)
    for cat, items in SKILLS:
        story.append(
            Paragraph(
                f'<font color="{NAVY_HEX}"><b>{escape_xml(cat)}:</b></font> {escape_xml(items)}',
                s_skill,
            )
        )

    # Experience
    add_sec("Professional Experience", space_before=4)
    for idx, job in enumerate(EXPERIENCE):
        top_pad = 0 if idx == 0 else 3.5
        header_block = [
            lr_row(
                f'{escape_xml(job["company"])} <font color="{SLATE_HEX}" size="8.9"> — {escape_xml(job["location"])}</font>',
                escape_xml(job["dates"]),
                top_pad=top_pad,
                bottom_pad=0.5,
            ),
            Paragraph(escape_xml(job["title"]), s_title),
        ]
        if job["meta"]:
            header_block.append(Paragraph(escape_xml(job["meta"]), s_meta))
        else:
            header_block.append(Spacer(1, 2))

        first_grp = job["groups"][0]
        if first_grp[0]:
            header_block.append(Paragraph(escape_xml(first_grp[0]), s_group))
        header_block.append(
            Paragraph(
                f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(first_grp[1][0])}',
                s_bullet,
            )
        )
        story.append(KeepTogether(header_block))

        for b_segs in first_grp[1][1:]:
            story.append(
                Paragraph(
                    f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(b_segs)}',
                    s_bullet,
                )
            )
        for grp_name, bullets in job["groups"][1:]:
            g_block = []
            if grp_name:
                g_block.append(Paragraph(escape_xml(grp_name), s_group))
            g_block.append(
                Paragraph(
                    f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(bullets[0])}',
                    s_bullet,
                )
            )
            story.append(KeepTogether(g_block))
            for b_segs in bullets[1:]:
                story.append(
                    Paragraph(
                        f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(b_segs)}',
                        s_bullet,
                    )
                )

    # Early Career (only rendered if populated)
    if EARLY_CAREER:
        ec_block = [
            Paragraph(
                f'<font color="{NAVY_HEX}"><b>Early Career Experience (2010 – 2015)</b></font>',
                ParagraphStyle("EC", parent=s_group, fontSize=9.5, spaceBefore=10, spaceAfter=2.5),
            )
        ]
        for role, dates, desc in EARLY_CAREER:
            lead = f"{escape_xml(role)} ({escape_xml(dates)}): " if dates else f"{escape_xml(role)}: "
            ec_block.append(
                Paragraph(
                    f'<font color="{NAVY_HEX}"><b>•</b></font>  <b>{lead}</b>{escape_xml(desc)}',
                    s_bullet,
                )
            )
        story.append(KeepTogether(ec_block))

    # Certifications (plain text, no hyperlinks)
    add_sec("Certifications", space_before=4.5)
    for lead, body, _url in CERTIFICATIONS:
        if " — " in body:
            cert_name, cert_status = body.split(" — ", 1)
            cert_html = (
                f'<font color="{NAVY_HEX}"><b>•</b></font>  <b>{escape_xml(lead)}</b>'
                f'{escape_xml(cert_name)}'
                f'<font color="{SLATE_HEX}" size="8.45"> — {escape_xml(cert_status)}</font>'
            )
        else:
            cert_html = f'<font color="{NAVY_HEX}"><b>•</b></font>  <b>{escape_xml(lead)}</b>{escape_xml(body)}'
        story.append(Paragraph(cert_html, s_bullet))

    # Awards
    add_sec("Awards & Recognition", space_before=4.5)
    story.append(Paragraph(escape_xml(AWARDS), s_body))

    # Education
    add_sec("Education", space_before=4.5)
    edu_left = f'<font color="{TEXT_HEX}" size="9.1"><b>{escape_xml(EDUCATION[0])}</b></font>'
    edu_tbl = Table(
        [[Paragraph(edu_left, s_body), Paragraph(escape_xml(EDUCATION[2]), s_date)]],
        colWidths=[usable_w * 0.80, usable_w * 0.20],
    )
    edu_tbl.setStyle(
        TableStyle(
            [
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    story.append(edu_tbl)
    story.append(
        Paragraph(
            f'<font color="{SLATE_HEX}">{escape_xml(EDUCATION[1])}</font>',
            ParagraphStyle("Uni", parent=s_body, fontSize=8.9, spaceBefore=0.5),
        )
    )

    # Languages
    add_sec("Languages", space_before=4.5)
    story.append(Paragraph(escape_xml(LANGUAGES), s_body))

    doc.build(story)
    print(f"PDF saved: {path}")


if __name__ == "__main__":
    build_docx(DOCX_PATH)
    build_pdf(PDF_PATH)
