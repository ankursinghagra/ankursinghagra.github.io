import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)

def set_cell_margins(cell, top=140, bottom=140, left=200, right=200):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color="CBD5E1", sz="4", val="single"):
    tblPr = table._tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), val)
        border.set(qn('w:sz'), sz)
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), color)
        tblBorders.append(border)
    border = OxmlElement('w:insideV')
    border.set(qn('w:val'), 'none')
    tblBorders.append(border)
    tblPr.append(tblBorders)

def create_print_friendly_resume_docx():
    doc = docx.Document()

    # Set page margins (0.6 inches)
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    # Base font (Segoe UI - crisp retina font)
    style_normal = doc.styles['Normal']
    font = style_normal.font
    font.name = 'Segoe UI'
    font.size = Pt(10)
    font.color.rgb = RGBColor(30, 41, 59) # Slate 800

    # --- HEADER SECTION ---
    header_table = doc.add_table(rows=1, cols=1)
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_cell = header_table.cell(0, 0)
    set_cell_background(header_cell, "F8FAFC") # Light slate 50
    set_cell_margins(header_cell, top=200, bottom=200, left=250, right=250)

    # Left accent border
    tcPr = header_cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    left_bdr = OxmlElement('w:left')
    left_bdr.set(qn('w:val'), 'single')
    left_bdr.set(qn('w:sz'), '24') # 3pt thick
    left_bdr.set(qn('w:color'), '059669') # Emerald accent
    tcBorders.append(left_bdr)
    for b_name in ['top', 'bottom', 'right']:
        b = OxmlElement(f'w:{b_name}')
        b.set(qn('w:val'), 'none')
        tcBorders.append(b)
    tcPr.append(tcBorders)

    p_name = header_cell.paragraphs[0]
    p_name.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    run_name = p_name.add_run("ANKUR SINGH")
    run_name.font.name = 'Segoe UI'
    run_name.font.size = Pt(20)
    run_name.font.bold = True
    run_name.font.color.rgb = RGBColor(15, 23, 42)

    p_title = header_cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    run_title = p_title.add_run("FULL-STACK TECHNICAL LEAD & SENIOR SOFTWARE ARCHITECT")
    run_title.font.name = 'Segoe UI'
    run_title.font.size = Pt(9.5)
    run_title.font.bold = True
    run_title.font.color.rgb = RGBColor(5, 150, 105)

    p_contact = header_cell.add_paragraph()
    p_contact.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(0)
    run_contact = p_contact.add_run("Noida & Agra, India  •  +91-8800760460  •  ankursinghagra@gmail.com\nPortfolio: https://ankursinghagra.github.io/  •  LinkedIn: ankursinghagra")
    run_contact.font.name = 'Segoe UI'
    run_contact.font.size = Pt(9)
    run_contact.font.color.rgb = RGBColor(71, 85, 105)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    def add_section_header(title_text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(5)

        run = p.add_run(title_text.upper())
        run.font.name = 'Segoe UI'
        run.font.size = Pt(11)
        run.font.bold = True
        run.font.color.rgb = RGBColor(5, 150, 105)

        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '12')
        bottom.set(qn('w:space'), '3')
        bottom.set(qn('w:color'), '059669')
        pBdr.append(bottom)
        pPr.append(pBdr)

    # --- PROFESSIONAL SUMMARY ---
    add_section_header("Professional Summary")
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(3)
    p_sum.paragraph_format.space_after = Pt(6)
    p_sum.paragraph_format.line_spacing = 1.15
    run_sum = p_sum.add_run(
        "Results-driven Full-Stack Technical Lead and Senior Software Architect with 11+ years of experience designing, scaling, and delivering mission-critical enterprise platforms and national-scale government portals (Census India, GAIL India). Deeply experienced across the Angular and Node.js ecosystem, relational/NoSQL databases, and cloud infrastructure—combining hands-on system architecture and performance engineering with cross-functional team leadership."
    )
    run_sum.font.size = Pt(10)
    run_sum.font.color.rgb = RGBColor(51, 65, 85)

    # --- TECHNICAL EXPERTISE ---
    add_section_header("Technical Expertise")
    skills_table = doc.add_table(rows=4, cols=2)
    skills_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(skills_table, color="CBD5E1", sz="4")

    skills_data = [
        ("Frontend & Mobile", "Angular (v4–v22), TypeScript, RxJS, NgRx, Angular Material, TailwindCSS, HTML5 Canvas, Ionic, Cordova"),
        ("Backend & APIs", "Node.js, Express.js, NestJS, WebSockets, REST APIs, PHP, Laravel, CodeIgniter, WordPress, WooCommerce"),
        ("Databases & Caching", "Oracle DB, MySQL, PostgreSQL, MongoDB, Redis"),
        ("Cloud, DevOps & Tools", "AWS (EC2, S3, RDS, IAM, VPC), Docker, Linux, CI/CD Pipelines, Git, Jira, Postman")
    ]

    for i, (cat, val) in enumerate(skills_data):
        row = skills_table.rows[i]

        cell_cat = row.cells[0]
        cell_cat.width = Inches(2.2)
        set_cell_background(cell_cat, "F1F5F9")
        set_cell_margins(cell_cat, top=80, bottom=80, left=120, right=120)
        p0 = cell_cat.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(cat)
        r0.font.bold = True
        r0.font.size = Pt(9.5)
        r0.font.color.rgb = RGBColor(15, 23, 42)

        cell_val = row.cells[1]
        cell_val.width = Inches(5.1)
        set_cell_background(cell_val, "FFFFFF")
        set_cell_margins(cell_val, top=80, bottom=80, left=120, right=120)
        p1 = cell_val.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(val)
        r1.font.size = Pt(9.5)
        r1.font.color.rgb = RGBColor(51, 65, 85)

    # --- PROFESSIONAL EXPERIENCE ---
    add_section_header("Professional Experience")

    experiences = [
        ("Senior Application Developer", "Census India — Civil Registration System (via CMS Computers)", "June 2026 – Present", "Angular, Node.js, Oracle DB, TypeScript, Redux", [
            "Engineered core administrative modules, role-based access workflows, and geographic hierarchy management screens for India's national Civil Registration System.",
            "Restructured global styling and modular chunking architecture, reducing primary production bundle sizes by ~88% (from 50.72 MB to 5.96 MB) and dramatically improving load times across low-bandwidth networks.",
            "Modernized legacy frontend architecture, eliminated brittle third-party dependencies through custom TypeScript abstractions, and resolved high-priority production bottlenecks across Angular UIs, Node.js REST APIs, and Oracle DB queries."
        ]),
        ("Technical Lead / Full-Stack Developer", "GAIL India (via Infoneo Technologies)", "Nov 2024 – Dec 2025", "Angular, Node.js, Cordova, MySQL, MongoDB, Redis, AWS", [
            "Led the frontend engineering team in architecting scalable, high-performance enterprise web and hybrid mobile applications, enforcing strict code reviews and TypeScript standards.",
            "Architected CNGMitra and the GAIL Intranet, delivering secure multi-tenant workflows, RBAC/SSO integrations, payment routing, and offline data synchronization.",
            "Partnered with backend teams to design resilient API contracts, mentored junior engineers, and drove key architectural decisions across cloud deployments."
        ]),
        ("Game Development Expert", "Ingenuity Gaming", "Nov 2022 – Sep 2023", "JavaScript, TypeScript, HTML5 Canvas, Node.js, Angular, AWS", [
            "Engineered interactive, high-frame-rate browser games and web applications utilizing HTML5 Canvas and modular JavaScript architectures.",
            "Collaborated with UI/UX designers and product teams to optimize rendering pipelines and asset loading, boosting user engagement and session retention."
        ]),
        ("Senior Software Developer", "G-Cube Pvt. Ltd.", "Oct 2019 – Oct 2022", "Angular, Node.js, PHP, MySQL, MongoDB, AWS", [
            "Architected and maintained Optimus, a flagship SCORM-compliant e-learning authoring and automation framework that streamlined dynamic course localization, styling, and automated packaging.",
            "Delivered multi-tenant enterprise learning portals and real-time business simulations for global clients (SCB, Takeda, RBS, AMA) while establishing automated QA and testing workflows."
        ]),
        ("Senior Software Developer", "AAA Online Services", "Aug 2016 – Oct 2019", "PHP, CodeIgniter 3, WordPress, Angular, Node.js, MySQL, AWS", [
            "Authored Software Requirement Specifications (SRS), designed relational database schemas, and structured end-to-end application architectures for diverse client engagements.",
            "Delivered custom e-commerce, workforce management, and mobile platforms (including 180 Nutrition Australia and Security Employee), optimizing frontend performance and CDN delivery."
        ])
    ]

    for title, company, dates, tech, bullets in experiences:
        p_role = doc.add_paragraph()
        p_role.paragraph_format.space_before = Pt(8)
        p_role.paragraph_format.space_after = Pt(1)
        r_title = p_role.add_run(title)
        r_title.font.bold = True
        r_title.font.size = Pt(10)
        r_title.font.color.rgb = RGBColor(15, 23, 42)

        r_comp = p_role.add_run(f"  •  {company}")
        r_comp.font.bold = True
        r_comp.font.size = Pt(9.5)
        r_comp.font.color.rgb = RGBColor(5, 150, 105)

        p_meta = doc.add_paragraph()
        p_meta.paragraph_format.space_before = Pt(0)
        p_meta.paragraph_format.space_after = Pt(2)
        r_dates = p_meta.add_run(dates)
        r_dates.font.italic = True
        r_dates.font.size = Pt(8.5)
        r_dates.font.color.rgb = RGBColor(100, 116, 139)

        r_tech = p_meta.add_run(f"   |   Tech: {tech}")
        r_tech.font.size = Pt(8.5)
        r_tech.font.color.rgb = RGBColor(100, 116, 139)

        for bullet in bullets:
            p_b = doc.add_paragraph(style='List Bullet')
            p_b.paragraph_format.space_before = Pt(1)
            p_b.paragraph_format.space_after = Pt(2)
            p_b.paragraph_format.line_spacing = 1.15
            r_b = p_b.add_run(bullet)
            r_b.font.size = Pt(9.5)
            r_b.font.color.rgb = RGBColor(51, 65, 85)

    # --- ALL 10 KEY ENTERPRISE & CLIENT PROJECTS ---
    add_section_header("Key Enterprise & Client Projects")

    projects = [
        ("National Data Collection & Management Portal", "Census India", "Modernized large-scale government portal by eliminating legacy frontend bottlenecks, developing administrative data-management workflows, and integrating Node.js REST APIs with Oracle DB."),
        ("CNGMitra — Mobile & Station Operations Platform", "GAIL India", "Built hybrid mobile/web platform & Node.js backend supporting live station availability, payment routing, attendant access, structured logging, and retryable offline sync."),
        ("GAIL Intranet — Enterprise Internal Platform", "GAIL India", "Engineered secure multi-tenant enterprise intranet featuring RBAC, OAuth/SSO integration, approval workflow engines, audit trails, and background ETL jobs."),
        ("Optimus — SCORM Authoring & Automation Platform", "G-Cube", "Developed dynamic web portal and automated export pipeline generating SCORM-compliant packages directly from CMS entries with multi-language localization and templated styling."),
        ("SCB — Business Banking Simulation", "Global Client", "Built a real-time multiplayer banking decision simulator for employee training with asynchronous decision rounds, persistent leaderboards, admin analytics, and secure AWS autoscaling deployment."),
        ("Takeda Axceed Learning — Gamified LXP", "Enterprise L&D", "Created a gamified learning experience platform featuring scheduled weekly modules, progression tracking, assessments, L&D analytics dashboards, and automated AWS backups."),
        ("RBS — Employee Training Portal", "Corporate Client", "Contributed to a multi-tenant corporate training portal featuring live multiplayer learning sessions, real-time scoring, cohort management tools, and health monitoring."),
        ("AMA — Gamified Corporate Learning Platform", "Corporate Learning", "Owned architecture for an employee learning portal with point systems, leaderboards, user lifecycle workflows, privacy-aware logging, and analytics reporting."),
        ("Security Employee — Management & Mobile Apps", "Workforce Management", "Delivered a unified workforce operations suite comprising an admin web portal (rostering, expenses, invoicing) and two Android apps for guards with offline check-ins and GPS verification."),
        ("180 Nutrition — WordPress & WooCommerce Platform", "eCommerce Client", "Converted custom PSD designs into a responsive WordPress + WooCommerce storefront with payment gateway integrations, shipping rules, SEO optimization, and global CDN caching.")
    ]

    for proj_title, client, desc in projects:
        p_p = doc.add_paragraph()
        p_p.paragraph_format.space_before = Pt(4)
        p_p.paragraph_format.space_after = Pt(1)
        r_pt = p_p.add_run(proj_title)
        r_pt.font.bold = True
        r_pt.font.size = Pt(9.5)
        r_pt.font.color.rgb = RGBColor(15, 23, 42)

        r_pc = p_p.add_run(f" ({client})")
        r_pc.font.bold = True
        r_pc.font.size = Pt(9)
        r_pc.font.color.rgb = RGBColor(5, 150, 105)

        p_pd = doc.add_paragraph()
        p_pd.paragraph_format.space_before = Pt(0)
        p_pd.paragraph_format.space_after = Pt(2)
        p_pd.paragraph_format.line_spacing = 1.15
        r_pdd = p_pd.add_run(desc)
        r_pdd.font.size = Pt(9)
        r_pdd.font.color.rgb = RGBColor(51, 65, 85)

    # --- EDUCATION ---
    add_section_header("Education")
    p_edu = doc.add_paragraph()
    p_edu.paragraph_format.space_before = Pt(3)
    p_edu.paragraph_format.space_after = Pt(2)
    r_ed = p_edu.add_run("Bachelor of Engineering (B.E.) in Computer Science")
    r_ed.font.bold = True
    r_ed.font.size = Pt(9.5)
    r_ed.font.color.rgb = RGBColor(15, 23, 42)

    r_ed2 = p_edu.add_run("  •  Dr. Bhim Rao Ambedkar University, Agra (2006 – 2010)")
    r_ed2.font.size = Pt(9)
    r_ed2.font.color.rgb = RGBColor(51, 65, 85)

    p_hon = doc.add_paragraph()
    p_hon.paragraph_format.space_before = Pt(0)
    p_hon.paragraph_format.space_after = Pt(4)
    r_hon = p_hon.add_run("Recipient of the Outstanding Academic Achievement Award.")
    r_hon.font.size = Pt(8.5)
    r_hon.font.italic = True
    r_hon.font.color.rgb = RGBColor(100, 116, 139)

    doc.save('resume/AnkurSingh_Architect_Resume.docx')
    print("Successfully generated print-friendly resume/AnkurSingh_Architect_Resume.docx with all 10 projects")

if __name__ == '__main__':
    create_print_friendly_resume_docx()
