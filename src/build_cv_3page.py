"""Build an executive, spacious, ATS-optimized 3-page DOCX and PDF resume for Shiva Kumar G."""

from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT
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
    PageBreak,
    Table,
    TableStyle,
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

OUT_DIR = Path(__file__).resolve().parent.parent / "output" / "2026"
OUT_DIR.mkdir(parents=True, exist_ok=True)
BASENAME = "Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026_3Page"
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

# ---------------------------------------------------------------------------
# Content (strictly verified facts — zero invented metrics, zero AKS, no cert hyperlinks)
# ---------------------------------------------------------------------------

NAME = "SHIVA KUMAR G"
HEADLINE = "Senior Lead Azure Infrastructure & Automation Engineer  |  Cloud Architecture & Azure DevOps"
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
        ", backed by deep foundations in enterprise systems, security operations, and network administration. "
        "Proven track record building enterprise IaC platforms from scratch, architecting secure Azure Landing Zones "
        "and Virtual WAN connectivity, and driving automation-first multi-project delivery using ",
        False,
    ),
    (
        "PowerShell, Azure CLI, ARM Templates, Azure Bicep (AVM & Private Registry/ACR), Template Specs, "
        "Azure Deployment Stacks, GitHub, and Azure Pipelines (YAML)",
        True,
    ),
    (", with practical exposure to ", False),
    ("Terraform / Terraform Cloud", True),
    (
        " where required by architecture. Experienced leading engineering teams, co-designing greenfield and "
        "modernization solutions with application teams, enforcing governance aligned with the ",
        False,
    ),
    ("Azure Well-Architected Framework", True),
    (", and integrating ", False),
    ("AI-assisted engineering workflows", True),
    (
        " (including GitHub Copilot, Azure OpenAI Service, and AI-driven Terraform-to-Bicep/AVM migrations) to "
        "accelerate execution, improve quality control, and enforce automated Pull Request (PR) guardrails. "
        "Microsoft Certified DevOps Engineer Expert (AZ-400) and Azure Administrator Associate (AZ-104).",
        False,
    ),
]

SKILLS = [
    (
        "Cloud & Architecture",
        "Microsoft Azure, GCP (Terraform), Azure Landing Zones (CAF), Well-Architected Framework, Virtual WAN & Virtual Hub, "
        "Hub-and-Spoke, BGP & Aruba Silver Peak SD-WAN, DR & Cyber Recovery Zones, Private Endpoints, DNS, Topology & PoC Design, FinOps, Azure OpenAI & ML",
    ),
    (
        "IaC & Scripting (Primary)",
        "PowerShell, PowerShell Modules, Azure CLI, ARM Templates, Azure Blueprints, Template Specs, Azure Bicep, "
        "Azure Verified Modules (AVM), Private Bicep Registry (ACR), Azure Deployment Stacks, Azure Pipelines YAML, What-If, Drift Detection, REST API, Python",
    ),
    ("IaC (Secondary)", "Terraform, Terraform Cloud (Azure & GCP multi-cloud core design & SD-WAN modules)"),
    (
        "CI/CD, Agents & DevOps",
        "Azure DevOps (Boards, Repos, Pipelines, Artifacts), Service Connections & Variable Groups, Approval Gates, "
        "PSRule for Azure, Managed DevOps Pools, Self-Hosted Agents (VM, VMSS, Container Apps, ACI), "
        "Git, GitHub, Branch Policies & PR Governance",
    ),
    (
        "AI-Assisted Engineering",
        "GitHub Copilot, Azure OpenAI Service, AI-Driven IaC Migration (Terraform to Bicep/AVM), "
        "Automated IaC & Code Quality Control, AI-Assisted PR Review & Guardrails, Automated Runbook Generation",
    ),
    (
        "IaaS, PaaS & Containers",
        "IaaS (Azure VMs, VMSS, Storage Accounts, Managed Disks), PaaS (App Service, Azure Functions, Azure SQL), "
        "Docker, Azure Container Instances (ACI – Linux/Windows), Azure Container Apps, ACR, Linux, Windows Server, Active Directory, DNS",
    ),
    (
        "Security, Governance & Identity",
        "Microsoft Entra ID (Azure AD), Managed Identities, Azure Key Vault, IAM / RBAC, Management Groups, "
        "Azure Policy, Auditing & Compliance, Defender for Cloud, CrowdStrike, Zscaler, NSGs, WAF, Site-to-Site VPN & ExpressRoute, "
        "Azure Firewall (Basic), Naming/Tagging Conventions, Security Ops Support",
    ),
    (
        "Monitoring & Operations",
        "Azure Monitor, Log Analytics, KQL, Azure Resource Graph (ARG), Application Insights, Alerts & Dashboards, "
        "Azure Automation Accounts, ServiceNow, Nagios, ManageEngine",
    ),
]

# (No separate Key Initiatives section — all achievements live inside Birlasoft & LTIMindtree chronologically)

EXPERIENCE = [
    {
        "company": "Birlasoft",
        "location": "Bengaluru, Karnataka, India",
        "dates": "Apr 2025 – Present",
        "title": "Senior Lead – Azure Infrastructure & Automation Engineer",
        "meta": "Client: Sompo",
        "groups": [
            (
                "Architecture, Team Leadership & Platform Governance",
                [
                    [
                        ("Lead a team of Azure and DevOps engineers—onboarding and mentoring new hires to ramp rapidly on established processes and SOPs—while partnering with app teams on greenfield and modernization architectures across ", False),
                        ("AI/ML, insurance, financial billing, web, and core enterprise platforms", True),
                        (".", False),
                    ],
                    [
                        ("Built the ", False),
                        ("enterprise IaC platform from scratch", True),
                        ("—establishing ", False),
                        ("naming conventions, Azure Policy, auditing, cost optimization, RBAC/IAM, and Azure Resource Requirement Sheets", True),
                        (" aligned with the Azure Well-Architected Framework.", False),
                    ],
                    [
                        ("Designed and implemented a structured ", False),
                        ("ticketing and infrastructure intake workflow", True),
                        (" to standardize request triage, approvals, automated provisioning, and full lifecycle tracking across multiple concurrent projects.", False),
                    ],
                    [
                        ("Architect and manage ", False),
                        ("Azure Landing Zones, DR & Cyber Recovery Zones, Virtual WAN/Hub, BGP, Aruba Silver Peak SD-WAN, DNS, NSGs, and Private Endpoints", True),
                        (", plus Entra ID, Managed Identities, and Key Vault.", False),
                    ],
                    [
                        ("Support security and operations teams with ", False),
                        ("CrowdStrike and Zscaler", True),
                        (" setup, integration, and configuration management alongside Defender for Cloud compliance posture reviews.", False),
                    ],
                ],
            ),
            (
                "Azure-Native IaC, DevOps & Agent Pool Operations",
                [
                    [
                        ("Architected multi-cloud core designs and templates for ", False),
                        ("Azure and GCP using Terraform and Terraform Cloud", True),
                        ("; transitioned ARM-based ", False),
                        ("Azure Blueprints and Template Specs", True),
                        (" to modular ", False),
                        ("Azure Bicep (Private Registry/ACR & AVM) and Deployment Stacks", True),
                        (" using PowerShell, Azure CLI, YAML pipelines, and Docker.", False),
                    ],
                    [
                        ("Design, provision, and operate ", False),
                        ("self-hosted build agents and Managed DevOps Pools", True),
                        (" across all projects, authoring architecture decision docs comparing ", False),
                        ("VM, VMSS, Container Apps, ACI (Linux/Windows)", True),
                        (", and managed pool options.", False),
                    ],
                    [
                        ("Support ", False),
                        ("IaaS, PaaS, and containerized workloads", True),
                        (" (VMs/VMSS, App Service, Azure Functions, Azure SQL, Docker, ACI, ACR, Container Apps) and maintain optional Terraform workflows where dictated by client architecture.", False),
                    ],
                ],
            ),
            (
                "AI-Driven Modernization & Quality Control",
                [
                    [
                        ("Lead an ", False),
                        ("AI-driven Terraform-to-Azure Bicep migration", True),
                        (" leveraging ", False),
                        ("GitHub Copilot, Azure OpenAI Service, and Azure Verified Modules (AVM)", True),
                        (" to convert legacy HCL modules and publish reusable modules to ", False),
                        ("Private Bicep Registry (ACR) and Template Specs", True),
                        (" with automated runbook generation.", False),
                    ],
                    [
                        ("Champion continuous modernization by introducing newer Azure-native tooling to upgrade legacy systems, streamline engineering processes, and execute low-risk workload migrations.", False),
                    ],
                    [
                        ("Enforce ", False),
                        ("AI-assisted quality control and Pull Request (PR) management guardrails", True),
                        (" (branch policies, approval gates, ", False),
                        ("PSRule for Azure", True),
                        (", automated validation checks) to catch misconfigurations, policy gaps, and security risks early in the review cycle.", False),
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
                "Multi-Project IaC & CI/CD Delivery",
                [
                    [
                        ("Provisioned and maintained ", False),
                        ("multiple Azure Landing Zone and enterprise projects", True),
                        (" with full ", False),
                        ("IaC lifecycle management", True),
                        (" using ", False),
                        ("ARM Templates, Azure Bicep, PowerShell Template Specs, Azure CLI, and Azure Pipelines (YAML)", True),
                        (" across subscriptions.", False),
                    ],
                    [
                        ("Contributed to the ", False),
                        ("Cloud & DevOps Practice team", True),
                        (" to refine delivery processes, reusable IaC standards, and engineering governance across client engagements.", False),
                    ],
                    [
                        ("Built modular, reusable IaC template libraries ensuring consistency, reusability, and enterprise-level coding standards across client engagements.", False),
                    ],
                    [
                        ("Developed and managed multi-cloud delivery pipelines with ", False),
                        ("Terraform, Terraform Cloud, and Azure DevOps", True),
                        (" (Boards, Repos, Pipelines, Artifacts, Service Connections, and Variable Groups).", False),
                    ],
                    [
                        ("Led Azure DevOps project design, repository/pipeline access control, and organization-wide CI/CD standardization to streamline releases and reduce manual effort.", False),
                    ],
                ],
            ),
            (
                "Networking, Governance & Operations Automation",
                [
                    [
                        ("Architected Azure network topologies (Virtual WAN, Hub-and-Spoke, NSGs, basic Azure Firewall) and documented detailed resource specifications in Azure Resource Requirement Sheets.", False),
                    ],
                    [
                        ("Implemented Azure governance best practices across ", False),
                        ("Management Groups, Azure Policy, RBAC/Entra ID, naming/tagging conventions, and Azure Resource Graph (ARG)", True),
                        (" for inventory and compliance visibility.", False),
                    ],
                    [
                        ("Supported ", False),
                        ("IaaS, PaaS, and containerized workloads", True),
                        (" (VMs/VMSS, App Service, Functions, Docker, ACI [Linux/Windows], ACR, Container Apps) with observability via ", False),
                        ("Azure Monitor, Log Analytics (KQL), and Application Insights", True),
                        ("; provided PoC design and solution recommendations.", False),
                    ],
                    [
                        ("Automated routine operational and FinOps workflows using PowerShell, Azure CLI, and Azure Automation Accounts, including snapshot creation/deletion, backups, resource group locking, deployment cleanup, and automated cost reporting.", False),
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

CERTIFICATIONS = [
    ("AZ-400: ", "Microsoft Certified: DevOps Engineer Expert — Active (Earned Nov 2020 | Valid through Nov 2027)"),
    ("AZ-104: ", "Microsoft Certified: Azure Administrator Associate — Active (Earned Nov 2020 | Valid through Nov 2027)"),
    ("AZ-900: ", "Microsoft Certified: Azure Fundamentals — Active (Earned Nov 2022)"),
    ("MCTS (70-640): ", "Windows Server 2008 Active Directory, Configuration — Active (Earned Sep 2013)"),
    ("MCP: ", "Microsoft Certified Professional — Active (Earned Sep 2013)"),
    ("70-646: ", "Pro: Windows Server 2008, Server Administrator"),
    ("70-642: ", "TS: Windows Server 2008 Network Infrastructure, Configuring"),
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
# DOCX Builder (single-column, spacious 3-page layout, no layout tables)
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


def add_hyperlink(paragraph, text, url, font_name="Calibri", font_size=9.3, color_hex="1D4ED8"):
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


def style_run(run, name="Calibri", size=9.5, bold=False, italic=False, color=TEXT):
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


def add_section_heading(doc, text, space_before=12, space_after=5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper())
    style_run(r, size=10.8, bold=True, color=NAVY)
    set_para_bottom_border(p, color_hex="1B365D", sz="8", space="3")
    return p


def add_bullet(doc, segments, space_after=2.8, left_indent=0.20, size=9.3, line_spacing=1.14):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(left_indent)
    p.paragraph_format.first_line_indent = Inches(-0.12)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    b = p.add_run("•  ")
    style_run(b, size=size, bold=True, color=NAVY)
    for txt, is_bold in segments:
        r = p.add_run(txt)
        style_run(r, size=size, bold=is_bold, color=TEXT)
    return p


def add_docx_job(doc, job, content_width, space_before=9, bullet_size=9.25, bullet_after=2.5):
    p_co = doc.add_paragraph()
    p_co.paragraph_format.space_before = Pt(space_before)
    p_co.paragraph_format.space_after = Pt(1)
    p_co.paragraph_format.keep_with_next = True
    p_co.paragraph_format.tab_stops.add_tab_stop(content_width, WD_TAB_ALIGNMENT.RIGHT)
    r_co = p_co.add_run(job["company"])
    style_run(r_co, size=10.8, bold=True, color=NAVY)
    r_loc = p_co.add_run(f" — {job['location']}")
    style_run(r_loc, size=9.3, color=SLATE)
    r_dt = p_co.add_run(f"\t{job['dates']}")
    style_run(r_dt, size=9.3, bold=True, color=SLATE)

    p_ti = doc.add_paragraph()
    p_ti.paragraph_format.space_before = Pt(0)
    p_ti.paragraph_format.space_after = Pt(2.5 if not job["meta"] else 1)
    p_ti.paragraph_format.keep_with_next = True
    r_ti = p_ti.add_run(job["title"])
    style_run(r_ti, size=9.7, bold=True, color=TEXT)

    if job["meta"]:
        p_m = doc.add_paragraph()
        p_m.paragraph_format.space_before = Pt(0)
        p_m.paragraph_format.space_after = Pt(2.5)
        p_m.paragraph_format.keep_with_next = True
        r_m = p_m.add_run(job["meta"])
        style_run(r_m, size=8.9, italic=True, color=SLATE)

    for grp_name, bullets in job["groups"]:
        if grp_name:
            p_g = doc.add_paragraph()
            p_g.paragraph_format.space_before = Pt(4.5)
            p_g.paragraph_format.space_after = Pt(1.8)
            p_g.paragraph_format.keep_with_next = True
            r_g = p_g.add_run(grp_name)
            style_run(r_g, size=9.35, bold=True, color=SLATE)
        for b_segs in bullets:
            add_bullet(doc, b_segs, space_after=bullet_after, size=bullet_size, line_spacing=1.14)


def build_docx(path: Path):
    doc = Document()

    doc.core_properties.title = "Shiva Kumar G - Senior Lead Azure Infrastructure & Automation Engineer (3-Page Executive CV)"
    doc.core_properties.author = "Shiva Kumar G"
    doc.core_properties.subject = "Executive Resume / CV - Azure Infrastructure, IaC, Azure DevOps, AI Automation"
    doc.core_properties.keywords = (
        "Azure, Landing Zones, Azure DevOps, IaC, PowerShell, Azure CLI, ARM, Bicep, "
        "Deployment Stacks, Template Specs, PSRule, YAML, Terraform, Docker, ACI, ACR, Container Apps, "
        "CrowdStrike, Zscaler, BGP, SD-WAN, GitHub Copilot, Azure OpenAI, AZ-400, AZ-104"
    )

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.42)
    section.bottom_margin = Inches(0.40)
    section.left_margin = Inches(0.54)
    section.right_margin = Inches(0.54)
    content_width = Inches(7.42)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = TEXT

    # Page 1: Header + Summary + Skills + Key Architecture & Transformation Highlights
    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    r_name = p_name.add_run(NAME)
    style_run(r_name, size=23.0, bold=True, color=NAVY)

    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(0)
    p_hl.paragraph_format.space_after = Pt(4)
    r_hl = p_hl.add_run(HEADLINE)
    style_run(r_hl, size=10.8, bold=True, color=SLATE)

    p_ct = doc.add_paragraph()
    p_ct.paragraph_format.space_before = Pt(0)
    p_ct.paragraph_format.space_after = Pt(6)
    r1 = p_ct.add_run(f"{CONTACT_LOCATION}  |  {CONTACT_PHONE}  |  ")
    style_run(r1, size=9.2, color=TEXT)
    add_hyperlink(p_ct, CONTACT_EMAIL, f"mailto:{CONTACT_EMAIL}", font_size=9.2)
    r2 = p_ct.add_run("  |  ")
    style_run(r2, size=9.2, color=TEXT)
    add_hyperlink(p_ct, CONTACT_LINKEDIN, CONTACT_LINKEDIN, font_size=9.2)
    set_para_bottom_border(p_ct, color_hex="CBD5E1", sz="6", space="6")

    add_section_heading(doc, "Professional Summary", space_before=10, space_after=5)
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(0)
    p_sum.paragraph_format.space_after = Pt(3)
    p_sum.paragraph_format.line_spacing = 1.18
    for txt, is_bold in SUMMARY_SEGMENTS:
        r = p_sum.add_run(txt)
        style_run(r, size=9.5, bold=is_bold, color=TEXT)

    add_section_heading(doc, "Core Technical Skills", space_before=10, space_after=4)
    for cat, items in SKILLS:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.16)
        p.paragraph_format.first_line_indent = Inches(-0.16)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.6)
        p.paragraph_format.line_spacing = 1.13
        rc = p.add_run(f"{cat}: ")
        style_run(rc, size=9.15, bold=True, color=NAVY)
        ri = p.add_run(items)
        style_run(ri, size=9.15, color=TEXT)

    # Natural chronological Professional Experience flow (no separate initiatives box, no forced blank gaps)
    add_section_heading(doc, "Professional Experience", space_before=10, space_after=4)
    for idx, job in enumerate(EXPERIENCE):
        add_docx_job(
            doc,
            job,
            content_width,
            space_before=(2 if idx == 0 else 10),
            bullet_size=9.15,
            bullet_after=2.4,
        )

    add_section_heading(doc, "Certifications", space_before=10, space_after=4)
    for lead, body in CERTIFICATIONS:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        p.paragraph_format.line_spacing = 1.10
        b = p.add_run("•  ")
        style_run(b, size=9.1, bold=True, color=NAVY)
        rl = p.add_run(lead)
        style_run(rl, size=9.1, bold=True, color=TEXT)
        if " — " in body:
            cn, cs = body.split(" — ", 1)
            rcn = p.add_run(cn)
            style_run(rcn, size=9.1, color=TEXT)
            rcs = p.add_run(f" — {cs}")
            style_run(rcs, size=8.85, color=SLATE)
        else:
            rb = p.add_run(body)
            style_run(rb, size=9.1, color=TEXT)

    add_section_heading(doc, "Awards & Recognition", space_before=9, space_after=3)
    p_aw = doc.add_paragraph()
    p_aw.paragraph_format.space_before = Pt(0)
    p_aw.paragraph_format.space_after = Pt(2)
    raw = p_aw.add_run(AWARDS)
    style_run(raw, size=9.2, color=TEXT)

    add_section_heading(doc, "Education", space_before=9, space_after=3)
    p_ed = doc.add_paragraph()
    p_ed.paragraph_format.space_before = Pt(0)
    p_ed.paragraph_format.space_after = Pt(0)
    p_ed.paragraph_format.tab_stops.add_tab_stop(content_width, WD_TAB_ALIGNMENT.RIGHT)
    rdeg = p_ed.add_run(EDUCATION[0])
    style_run(rdeg, size=9.4, bold=True, color=TEXT)
    ryr = p_ed.add_run(f"\t{EDUCATION[2]}")
    style_run(ryr, size=9.2, bold=True, color=SLATE)
    p_uni = doc.add_paragraph()
    p_uni.paragraph_format.space_before = Pt(0.5)
    p_uni.paragraph_format.space_after = Pt(0)
    runi = p_uni.add_run(EDUCATION[1])
    style_run(runi, size=9.1, color=SLATE)

    add_section_heading(doc, "Languages", space_before=8, space_after=3)
    p_lang = doc.add_paragraph()
    p_lang.paragraph_format.space_before = Pt(0)
    p_lang.paragraph_format.space_after = Pt(0)
    rlang = p_lang.add_run(LANGUAGES)
    style_run(rlang, size=9.2, color=TEXT)

    doc.save(str(path))
    print(f"DOCX saved: {path}")


# ---------------------------------------------------------------------------
# PDF Builder (ReportLab, single-column ATS-safe text PDF, 3 balanced pages)
# ---------------------------------------------------------------------------


def escape_xml(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def segs_to_markup(segments) -> str:
    return "".join(f"<b>{escape_xml(t)}</b>" if b else escape_xml(t) for t, b in segments)


def register_fonts():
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
    top_margin = 0.38 * inch
    bottom_margin = 0.42 * inch
    usable_w = LETTER[0] - left_margin - right_margin

    doc = SimpleDocTemplate(
        str(path),
        pagesize=LETTER,
        leftMargin=left_margin,
        rightMargin=right_margin,
        topMargin=top_margin,
        bottomMargin=bottom_margin,
        title="Shiva Kumar G - Senior Lead Azure Infrastructure & Automation Engineer (3-Page Executive CV)",
        author="Shiva Kumar G",
        subject="Executive Resume / CV - Azure Infrastructure, IaC, Azure DevOps, AI Automation",
        keywords=(
            "Azure, Azure Landing Zones, Well-Architected Framework, Azure DevOps, Infrastructure as Code, "
            "PowerShell, Azure CLI, ARM Templates, Azure Bicep, Azure Verified Modules, Template Specs, "
            "Azure Deployment Stacks, Private Bicep Registry, PSRule for Azure, Managed DevOps Pools, "
            "Azure Resource Graph, YAML, Terraform, Docker, ACI, ACR, Azure Container Apps, "
            "Entra ID, Key Vault, Azure Policy, Defender for Cloud, CrowdStrike, Zscaler, BGP, "
            "Aruba Silver Peak SD-WAN, Azure Monitor, Log Analytics, KQL, GitHub Copilot, Azure OpenAI, AZ-400, AZ-104"
        ),
    )

    s_name = ParagraphStyle("Name", fontName=fam_bold, fontSize=21.0, leading=23.5, textColor=HexColor(NAVY_HEX), spaceAfter=1.5, alignment=TA_LEFT)
    s_hl = ParagraphStyle("Headline", fontName=fam_bold, fontSize=10.2, leading=12.4, textColor=HexColor(SLATE_HEX), spaceAfter=2)
    s_contact = ParagraphStyle("Contact", fontName=fam, fontSize=8.9, leading=11.5, textColor=HexColor(TEXT_HEX), spaceAfter=3)
    s_sec = ParagraphStyle("Section", fontName=fam_bold, fontSize=10.2, leading=12.0, textColor=HexColor(NAVY_HEX), spaceBefore=7, spaceAfter=1.5, keepWithNext=True)
    s_body = ParagraphStyle("Body", fontName=fam, fontSize=9.3, leading=12.8, textColor=HexColor(TEXT_HEX), spaceAfter=2.5)
    s_skill = ParagraphStyle("Skill", fontName=fam, fontSize=9.05, leading=12.2, leftIndent=10, firstLineIndent=-10, textColor=HexColor(TEXT_HEX), spaceAfter=2.4)
    s_company = ParagraphStyle("Company", fontName=fam_bold, fontSize=10.5, leading=12.8, textColor=HexColor(NAVY_HEX))
    s_date = ParagraphStyle("Date", fontName=fam_bold, fontSize=9.1, leading=12.8, textColor=HexColor(SLATE_HEX), alignment=2)
    s_title = ParagraphStyle("Title", fontName=fam_bold, fontSize=9.45, leading=11.9, textColor=HexColor(TEXT_HEX), spaceAfter=0.8, keepWithNext=True)
    s_meta = ParagraphStyle("Meta", fontName=fam_italic, fontSize=8.75, leading=11.0, textColor=HexColor(SLATE_HEX), spaceAfter=2.0, keepWithNext=True)
    s_group = ParagraphStyle("Group", fontName=fam_bold, fontSize=9.15, leading=11.6, textColor=HexColor(SLATE_HEX), spaceBefore=4.0, spaceAfter=1.6, keepWithNext=True)
    s_bullet_p2 = ParagraphStyle("Bullet2", fontName=fam, fontSize=9.05, leading=12.0, leftIndent=13, firstLineIndent=-8.5, textColor=HexColor(TEXT_HEX), spaceAfter=1.8)
    s_cert = ParagraphStyle("Cert", fontName=fam, fontSize=8.95, leading=12.0, leftIndent=13, firstLineIndent=-8.5, textColor=HexColor(TEXT_HEX), spaceAfter=1.8)

    story = []

    def add_sec(label, space_before=11, space_after_rule=5):
        story.append(Paragraph(escape_xml(label.upper()), ParagraphStyle(f"S_{label}", parent=s_sec, spaceBefore=space_before)))
        story.append(HRFlowable(width="100%", thickness=0.95, color=HexColor(RULE_HEX), spaceBefore=0, spaceAfter=space_after_rule))

    def lr_row(left_html, right_html, top_pad=0, bottom_pad=0.8):
        tbl = Table([[Paragraph(left_html, s_company), Paragraph(right_html, s_date)]], colWidths=[usable_w * 0.77, usable_w * 0.23])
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

    def render_job(job, b_style, top_pad=0):
        header_block = [
            lr_row(
                f'{escape_xml(job["company"])} <font color="{SLATE_HEX}" size="9.1"> — {escape_xml(job["location"])}</font>',
                escape_xml(job["dates"]),
                top_pad=top_pad,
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
        header_block.append(Paragraph(f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(first_grp[1][0])}', b_style))
        story.append(KeepTogether(header_block))
        for b_segs in first_grp[1][1:]:
            story.append(Paragraph(f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(b_segs)}', b_style))
        for grp_name, bullets in job["groups"][1:]:
            gb = []
            if grp_name:
                gb.append(Paragraph(escape_xml(grp_name), s_group))
            gb.append(Paragraph(f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(bullets[0])}', b_style))
            story.append(KeepTogether(gb))
            for b_segs in bullets[1:]:
                story.append(Paragraph(f'<font color="{NAVY_HEX}"><b>•</b></font>  {segs_to_markup(b_segs)}', b_style))

    def add_footer(canvas, doc_obj):
        canvas.saveState()
        canvas.setFont(fam, 8.0)
        canvas.setFillColor(HexColor(SLATE_HEX))
        canvas.drawString(left_margin, 0.28 * inch, "Shiva Kumar G  —  Senior Lead Azure Infrastructure & Automation Engineer")
        canvas.drawRightString(LETTER[0] - right_margin, 0.28 * inch, f"Page {doc_obj.page} of 3")
        canvas.restoreState()

    # -------------------- PAGE 1 --------------------
    story.append(Paragraph(escape_xml(NAME), s_name))
    story.append(Paragraph(escape_xml(HEADLINE), s_hl))
    contact_html = (
        f'{escape_xml(CONTACT_LOCATION)}  |  {escape_xml(CONTACT_PHONE)}  |  '
        f'<a href="mailto:{CONTACT_EMAIL}" color="{LINK_HEX}"><u>{CONTACT_EMAIL}</u></a>  |  '
        f'<a href="{CONTACT_LINKEDIN}" color="{LINK_HEX}"><u>{CONTACT_LINKEDIN}</u></a>'
    )
    story.append(Paragraph(contact_html, s_contact))
    story.append(HRFlowable(width="100%", thickness=0.75, color=HexColor(SUBRULE_HEX), spaceBefore=0, spaceAfter=2))

    add_sec("Professional Summary", space_before=8, space_after_rule=4)
    story.append(Paragraph(segs_to_markup(SUMMARY_SEGMENTS), s_body))

    add_sec("Core Technical Skills", space_before=10, space_after_rule=4)
    for cat, items in SKILLS:
        story.append(Paragraph(f'<font color="{NAVY_HEX}"><b>{escape_xml(cat)}:</b></font> {escape_xml(items)}', s_skill))

    # Natural chronological Professional Experience flow across Pages 1 -> 2 -> 3
    add_sec("Professional Experience", space_before=10, space_after_rule=4)
    for idx, job in enumerate(EXPERIENCE):
        render_job(job, s_bullet_p2, top_pad=(2 if idx == 0 else 7.5))

    add_sec("Certifications", space_before=5.5, space_after_rule=2.5)
    for lead, body in CERTIFICATIONS:
        if " — " in body:
            cn, cs = body.split(" — ", 1)
            cert_html = (
                f'<font color="{NAVY_HEX}"><b>•</b></font>  <b>{escape_xml(lead)}</b>'
                f'{escape_xml(cn)}<font color="{SLATE_HEX}" size="8.45"> — {escape_xml(cs)}</font>'
            )
        else:
            cert_html = f'<font color="{NAVY_HEX}"><b>•</b></font>  <b>{escape_xml(lead)}</b>{escape_xml(body)}'
        story.append(Paragraph(cert_html, s_cert))

    add_sec("Awards & Recognition", space_before=5, space_after_rule=2.5)
    story.append(Paragraph(escape_xml(AWARDS), ParagraphStyle("Aw", parent=s_body, fontSize=8.9, leading=11.2)))

    add_sec("Education", space_before=5, space_after_rule=2.5)
    edu_tbl = Table(
        [
            [
                Paragraph(f'<font color="{TEXT_HEX}" size="8.95"><b>{escape_xml(EDUCATION[0])}</b></font>', s_body),
                Paragraph(escape_xml(EDUCATION[2]), s_date),
            ]
        ],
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
    story.append(Paragraph(f'<font color="{SLATE_HEX}">{escape_xml(EDUCATION[1])}</font>', ParagraphStyle("Uni", parent=s_body, fontSize=8.7, spaceBefore=0.5)))

    add_sec("Languages", space_before=5, space_after_rule=2.5)
    story.append(Paragraph(escape_xml(LANGUAGES), ParagraphStyle("Lang", parent=s_body, fontSize=8.9, leading=11.2)))

    doc.build(story, onFirstPage=add_footer, onLaterPages=add_footer)
    print(f"PDF saved: {path}")


if __name__ == "__main__":
    build_docx(DOCX_PATH)
    build_pdf(PDF_PATH)
