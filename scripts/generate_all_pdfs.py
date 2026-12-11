import os
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT

def generate_pdf(filename, title_text, summary_text, focus_skills, experiences, projects):
    doc = SimpleDocTemplate(
        filename,
        pagesize=letter,
        rightMargin=36,
        leftMargin=36,
        topMargin=36,
        bottomMargin=36
    )

    styles = getSampleStyleSheet()

    style_name = ParagraphStyle(
        'HeaderName',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=20,
        leading=24,
        textColor=colors.HexColor('#0F172A'),
        alignment=TA_LEFT
    )

    style_title = ParagraphStyle(
        'HeaderTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=9.5,
        leading=13,
        textColor=colors.HexColor('#059669'),
        alignment=TA_LEFT
    )

    style_contact = ParagraphStyle(
        'HeaderContact',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor('#475569'),
        alignment=TA_LEFT
    )

    style_sec_heading = ParagraphStyle(
        'SectionHeading',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=11,
        leading=14,
        textColor=colors.HexColor('#059669'),
        spaceBefore=10,
        spaceAfter=3
    )

    style_body = ParagraphStyle(
        'BodyTextCustom',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8.5,
        leading=11.5,
        textColor=colors.HexColor('#334155'),
        spaceBefore=1,
        spaceAfter=1
    )

    style_role_title = ParagraphStyle(
        'RoleTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=9,
        leading=12,
        textColor=colors.HexColor('#0F172A'),
        spaceBefore=6,
        spaceAfter=1
    )

    style_role_meta = ParagraphStyle(
        'RoleMeta',
        parent=styles['Normal'],
        fontName='Helvetica-Oblique',
        fontSize=7.5,
        leading=10,
        textColor=colors.HexColor('#64748B'),
        spaceBefore=0,
        spaceAfter=1
    )

    style_bullet = ParagraphStyle(
        'BulletText',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8,
        leading=10.5,
        textColor=colors.HexColor('#334155'),
        leftIndent=10,
        spaceBefore=0.5,
        spaceAfter=0.5
    )

    story = []

    # Header Card Table
    header_data = [
        [Paragraph("ANKUR SINGH", style_name)],
        [Paragraph(title_text, style_title)],
        [Paragraph("Noida & Agra, India  •  +91-8800760460  •  ankursinghagra@gmail.com<br/>Portfolio: https://ankursinghagra.github.io/  •  LinkedIn: ankursinghagra", style_contact)]
    ]

    header_table = Table(header_data, colWidths=[540])
    header_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8FAFC')),
        ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
        ('LINEBEFORE', (0,0), (0,-1), 3.5, colors.HexColor('#059669')),
        ('TOPPADDING', (0,0), (-1,-1), 6),
        ('BOTTOMPADDING', (0,0), (-1,-1), 6),
        ('LEFTPADDING', (0,0), (-1,-1), 10),
        ('RIGHTPADDING', (0,0), (-1,-1), 10),
    ]))

    story.append(header_table)
    story.append(Spacer(1, 4))

    # Professional Summary
    story.append(Paragraph("PROFESSIONAL SUMMARY", style_sec_heading))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor('#059669'), spaceBefore=1, spaceAfter=2))
    story.append(Paragraph(summary_text, style_body))

    # Technical Expertise
    story.append(Paragraph("TECHNICAL EXPERTISE", style_sec_heading))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor('#059669'), spaceBefore=1, spaceAfter=2))

    skill_rows = []
    for cat, val in focus_skills:
        p_cat = Paragraph(f"<b>{cat}</b>", ParagraphStyle('Cat', parent=style_body, textColor=colors.HexColor('#0F172A'), fontName='Helvetica-Bold'))
        p_val = Paragraph(val, style_body)
        skill_rows.append([p_cat, p_val])

    skills_table = Table(skill_rows, colWidths=[120, 420])
    skills_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (0,-1), colors.HexColor('#F1F5F9')),
        ('BACKGROUND', (1,0), (1,-1), colors.HexColor('#FFFFFF')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#CBD5E1')),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
    ]))
    story.append(skills_table)

    # Professional Experience
    story.append(Paragraph("PROFESSIONAL EXPERIENCE", style_sec_heading))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor('#059669'), spaceBefore=1, spaceAfter=2))

    for title, company, dates, tech, bullets in experiences:
        role_header = f"<b>{title}</b>  •  <font color='#059669'><b>{company}</b></font>"
        story.append(Paragraph(role_header, style_role_title))

        meta_text = f"<i>{dates}</i>   |   Tech: {tech}"
        story.append(Paragraph(meta_text, style_role_meta))

        for bullet in bullets:
            story.append(Paragraph(f"• {bullet}", style_bullet))

    # Key Enterprise Projects
    story.append(Paragraph("KEY ENTERPRISE & CLIENT PROJECTS", style_sec_heading))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor('#059669'), spaceBefore=1, spaceAfter=2))

    for proj_title, client, desc in projects:
        proj_header = f"<b>{proj_title}</b>  (<font color='#059669'><b>{client}</b></font>)"
        story.append(Paragraph(proj_header, style_role_title))
        story.append(Paragraph(desc, style_body))

    # Education
    story.append(Paragraph("EDUCATION", style_sec_heading))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor('#059669'), spaceBefore=1, spaceAfter=2))
    story.append(Paragraph("<b>Bachelor of Engineering (B.E.) in Computer Science</b>  •  Dr. Bhim Rao Ambedkar University, Agra (2006 – 2010)", style_body))
    story.append(Paragraph("<i>Recipient of the Outstanding Academic Achievement Award.</i>", style_role_meta))

    doc.build(story)
    print(f"Successfully generated {filename}")

complete_experiences = [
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
    ]),
    ("Software Developer", "Big Indian Wedding Pvt. Ltd.", "Aug 2015 – Jul 2016", "PHP, MySQL, JavaScript, Linux", [
        "Designed and developed modules based on project requirements, improving functionality and user experience.",
        "Maintained and modified existing web portals, conducted thorough testing and debugging, and actively participated in code reviews to ensure system stability."
    ]),
    ("Software Developer", "G-Max Media & IT Solutions Pvt. Ltd.", "Jan 2014 – Aug 15", "PHP, MySQL, HTML5/CSS3, Linux", [
        "Collaborated with clients to understand requirements and designed bespoke web portals.",
        "Led a small team of developers, delegating tasks and ensuring timely delivery of high-quality projects within required timeframes."
    ])
]

shared_projects = [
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

# 1. Architect PDF
generate_pdf(
    "resume/AnkurSingh_Architect_Resume.pdf",
    "FULL-STACK TECHNICAL LEAD & SENIOR SOFTWARE ARCHITECT",
    "Results-driven Full-Stack Technical Lead and Senior Software Architect with 11+ years of experience designing, scaling, and delivering mission-critical enterprise platforms and national-scale government portals (Census India, GAIL India). Deeply experienced across the Angular and Node.js ecosystem, relational/NoSQL databases, and cloud infrastructure—combining hands-on system architecture and performance engineering with cross-functional team leadership.",
    [
        ("Frontend & Mobile", "Angular (v4–v22), TypeScript, RxJS, NgRx, Angular Material, TailwindCSS, HTML5 Canvas, Ionic, Cordova"),
        ("Backend & APIs", "Node.js, Express.js, NestJS, WebSockets, REST APIs, PHP, Laravel, CodeIgniter, WordPress"),
        ("Databases & Cloud", "Oracle DB, MySQL, PostgreSQL, MongoDB, Redis, AWS (EC2, S3, RDS, VPC)"),
        ("DevOps & Delivery", "Docker, Linux, CI/CD Pipelines, Git, Jira, Agile Architecture, Unit Testing")
    ],
    complete_experiences,
    shared_projects
)

# 2. General PDF
generate_pdf(
    "resume/AnkurSingh_General_Resume.pdf",
    "FULL-STACK SOFTWARE DEVELOPER & TECHNICAL LEAD",
    "Versatile Full-Stack Software Developer & Technical Lead with 11+ years of experience delivering robust web applications, enterprise portals, government systems, and e-commerce platforms. Proven ability to bridge front-end user experience with resilient back-end APIs and cloud databases.",
    [
        ("Frontend & Mobile", "Angular (v4–v22), TypeScript, RxJS, Angular Material, TailwindCSS, HTML5 Canvas, Ionic, Cordova"),
        ("Backend & APIs", "Node.js, Express.js, NestJS, WebSockets, REST APIs, PHP, Laravel, CodeIgniter, WordPress"),
        ("Databases & Cloud", "Oracle DB, MySQL, PostgreSQL, MongoDB, Redis, AWS (EC2, S3, RDS)"),
        ("DevOps & Delivery", "Docker, Linux, CI/CD Pipelines, Git, Jira, Agile Architecture, Unit Testing")
    ],
    complete_experiences,
    shared_projects
)

# 3. Senior Dev PDF
generate_pdf(
    "resume/AnkurSingh_SeniorDev_Resume.pdf",
    "SENIOR SOFTWARE DEVELOPER & FULL-STACK ENGINEER",
    "Hands-on Senior Software Developer & Tech Lead specializing in high-performance Angular and Node.js architectures, complex legacy refactoring, and code quality. Proven track record of slashing production bundle sizes by 88%, optimizing database queries, and enforcing rigorous engineering standards across cross-functional teams.",
    [
        ("Core Engineering", "Advanced JavaScript/ES6+, TypeScript (8+ yrs), Python, PHP, Data Structures, System Design"),
        ("Frontend Craft", "Angular 18-22 (7+ yrs), RxJS, State Management, Component Architecture, Performance Tuning, Bundle Optimization"),
        ("Backend & Systems", "Node.js (7+ yrs), Express, NestJS, RESTful APIs, WebSockets, Database Modeling (Oracle, MySQL, MongoDB, Redis)"),
        ("Quality & DevOps", "CI/CD, Unit Testing, Code Reviews, Docker, AWS Cloud Infrastructure, Git Workflows, Refactoring Legacy Code")
    ],
    complete_experiences,
    shared_projects
)

# 4. FDE PDF
generate_pdf(
    "resume/AnkurSingh_FDE_Resume.pdf",
    "FORWARD DEPLOYED ENGINEER & SOLUTIONS ARCHITECT",
    "Client-facing Forward Deployed Engineer and Full-Stack Solutions Architect with 11+ years of experience integrating complex enterprise software, building custom deployment pipelines, and solving high-stakes technical bottlenecks directly on client cloud infrastructure (AWS/VPC). Expert in rapid prototyping, resilient REST/WebSocket API integrations, and translating intricate customer requirements into production-grade systems.",
    [
        ("Client Deployment & Cloud", "AWS (EC2, S3, RDS, VPC, IAM), Client Infrastructure Rollouts, Docker, Linux, Secure VPC Config"),
        ("Integration & APIs", "REST APIs, WebSockets, JWT/OAuth/SSO, Third-party Payment Gateways, SCORM/LMS Integration"),
        ("Full-Stack Execution", "Angular, TypeScript, Node.js, Express, PHP, MySQL, Oracle DB, Redis, Offline Data Sync"),
        ("Technical Consulting", "Requirement Analysis (SRS), Technical Scoping, Client Communication, Rapid Prototyping")
    ],
    complete_experiences,
    shared_projects
)
