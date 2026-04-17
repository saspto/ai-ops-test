from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as nsmap
from lxml import etree

# ── Colour Palette ──────────────────────────────────────────────────────────
DARK_BG    = RGBColor(0x0D, 0x1B, 0x2A)   # deep navy
MID_BG     = RGBColor(0x1B, 0x32, 0x4F)   # mid navy
ACCENT1    = RGBColor(0x00, 0xA8, 0xFF)   # electric blue
ACCENT2    = RGBColor(0x00, 0xE5, 0xAA)   # teal-green
ACCENT3    = RGBColor(0xFF, 0x6B, 0x35)   # orange
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xCC, 0xD6, 0xE8)
YELLOW     = RGBColor(0xFF, 0xD6, 0x00)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # completely blank

# ── Helper utilities ────────────────────────────────────────────────────────

def add_rect(slide, l, t, w, h, fill=None, line=None, line_w=None, radius=None):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.line.fill.background()
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_w or 1.5)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, l, t, w, h, size=18, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, italic=False, wrap=True):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def bg(slide, color=DARK_BG):
    r = add_rect(slide, 0, 0, 13.33, 7.5, fill=color)
    r.zorder = 0


def accent_bar(slide, color=ACCENT1, height=0.06):
    add_rect(slide, 0, 0, 13.33, height, fill=color)


def slide_title(slide, title, subtitle=None):
    accent_bar(slide, ACCENT1)
    add_text(slide, title, 0.4, 0.12, 12.5, 0.6, size=28, bold=True, color=WHITE)
    if subtitle:
        add_text(slide, subtitle, 0.4, 0.7, 12.5, 0.4, size=15, color=ACCENT2, italic=True)


def bullet_card(slide, l, t, w, h, title, bullets, title_color=ACCENT1, bullet_color=LIGHT_GRAY, icon=None):
    add_rect(slide, l, t, w, h, fill=MID_BG, line=ACCENT1, line_w=1.0)
    ty = t + 0.12
    tx = l + 0.18
    tw = w - 0.25
    title_txt = (icon + "  " + title) if icon else title
    add_text(slide, title_txt, tx, ty, tw, 0.38, size=14, bold=True, color=title_color)
    by = ty + 0.42
    bh = (h - 0.6) / max(len(bullets), 1)
    for b in bullets:
        add_text(slide, f"  {b}", tx, by, tw, bh + 0.05, size=11, color=bullet_color)
        by += bh


def number_badge(slide, number, l, t, d=0.45, bg_color=ACCENT1):
    add_rect(slide, l, t, d, d, fill=bg_color)
    add_text(slide, str(number), l, t + 0.01, d, d, size=16, bold=True,
             color=WHITE, align=PP_ALIGN.CENTER)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
# big gradient band
add_rect(s, 0, 1.8, 13.33, 3.0, fill=MID_BG)
accent_bar(s, ACCENT1, 0.08)
accent_bar_bot = add_rect(s, 0, 7.42, 13.33, 0.08, fill=ACCENT2)

add_text(s, "AIOps for AWS", 0.6, 2.0, 12.0, 1.1, size=54, bold=True,
         color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "Intelligent Operations at Scale — 200-Account Enterprise AWS Environment",
         0.6, 3.1, 12.0, 0.6, size=20, color=ACCENT2, align=PP_ALIGN.CENTER, italic=True)
add_text(s, "Platform Engineering  |  Cloud Operations  |  April 2026",
         0.6, 3.8, 12.0, 0.4, size=13, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# decorative elements
add_rect(s, 0.4, 1.5, 0.06, 0.8, fill=ACCENT3)
add_rect(s, 12.87, 1.5, 0.06, 0.8, fill=ACCENT3)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Agenda
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "Agenda", "What we will cover today")

items = [
    ("01", "What is AIOps?",              ACCENT1),
    ("02", "Why AIOps for your 200-account AWS org?", ACCENT2),
    ("03", "Key Capabilities & Use Cases", ACCENT1),
    ("04", "Architecture Overview",        ACCENT2),
    ("05", "Configuration & Deployment",   ACCENT1),
    ("06", "Benefits & ROI",               ACCENT2),
    ("07", "Next Steps & Roadmap",         ACCENT3),
]
cols = [0.4, 6.9]
row = 0
for i, (num, label, col) in enumerate(items):
    c = cols[i % 2]
    r = 1.35 + (i // 2) * 1.1
    add_rect(s, c, r, 6.2, 0.85, fill=MID_BG, line=col, line_w=1.2)
    add_text(s, num, c + 0.12, r + 0.1, 0.7, 0.65, size=22, bold=True, color=col)
    add_text(s, label, c + 0.9, r + 0.18, 5.1, 0.5, size=14, bold=False, color=WHITE)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — What is AIOps?
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "What is AIOps?", "Artificial Intelligence for IT Operations")

add_text(s,
    "AIOps applies Machine Learning, Big Data analytics, and AI to automate and "
    "enhance IT operations — moving from reactive firefighting to predictive, "
    "self-healing infrastructure.",
    0.4, 1.1, 12.5, 0.8, size=14, color=LIGHT_GRAY)

# 3 pillars
pillars = [
    ("Observe", "Unified ingestion of metrics, logs, traces, events across all AWS accounts & services", ACCENT1, ""),
    ("Analyze",  "ML-driven anomaly detection, root-cause analysis, correlation of signals at massive scale", ACCENT2, ""),
    ("Act",      "Automated remediation, intelligent alerting, self-healing runbooks, ChatOps integration", ACCENT3, ""),
]
for i, (title, desc, col, ico) in enumerate(pillars):
    x = 0.4 + i * 4.3
    add_rect(s, x, 2.1, 4.0, 3.0, fill=MID_BG, line=col, line_w=2.0)
    add_rect(s, x, 2.1, 4.0, 0.5, fill=col)
    add_text(s, title, x + 0.15, 2.12, 3.7, 0.45, size=18, bold=True, color=DARK_BG)
    add_text(s, desc, x + 0.15, 2.75, 3.7, 2.2, size=12, color=LIGHT_GRAY, wrap=True)

add_text(s, "AIOps = Data + ML + Automation — turning noise into action",
         0.4, 5.25, 12.5, 0.4, size=13, italic=True, color=ACCENT2, align=PP_ALIGN.CENTER)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — The Challenge (200 accounts)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "The Challenge at 200-Account Scale", "Why traditional ops breaks down")

stats = [
    ("200+",  "AWS Accounts",         ACCENT1),
    ("10K+",  "CloudWatch Metrics/min", ACCENT2),
    ("50M+",  "Log Events / day",      ACCENT3),
    ("1,000+","Services & Lambdas",    YELLOW),
]
for i, (val, label, col) in enumerate(stats):
    x = 0.35 + i * 3.25
    add_rect(s, x, 1.1, 3.0, 1.4, fill=MID_BG, line=col, line_w=2)
    add_text(s, val,   x + 0.15, 1.2,  2.7, 0.7, size=32, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s, label, x + 0.15, 1.88, 2.7, 0.5, size=11, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

problems = [
    ("Alert Fatigue",       "Thousands of alarms with no context — teams numb to real incidents"),
    ("Slow MTTR",           "Manual triage across accounts takes hours; blast radius grows"),
    ("Cost Blind Spots",    "Spend anomalies go unnoticed across OU hierarchies for days"),
    ("Security Drift",      "Config deviations and GuardDuty findings lost in ticket queues"),
    ("Capacity Surprises",  "Reactive scaling instead of predictive provisioning"),
    ("Skill Bottlenecks",   "Only senior engineers can correlate cross-account incidents"),
]
add_text(s, "Pain Points Without AIOps", 0.4, 2.7, 12.5, 0.4, size=16, bold=True, color=ACCENT3)
for i, (title, desc) in enumerate(problems):
    col = i % 2
    row = i // 2
    x = 0.4 + col * 6.5
    y = 3.2 + row * 1.0
    add_rect(s, x, y, 6.2, 0.85, fill=MID_BG, line=ACCENT3, line_w=0.8)
    add_text(s, title, x + 0.15, y + 0.08, 2.2, 0.35, size=12, bold=True, color=ACCENT3)
    add_text(s, desc,  x + 2.4,  y + 0.08, 3.65, 0.7, size=10, color=LIGHT_GRAY)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — AIOps Capabilities
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "AIOps Key Capabilities", "What the platform delivers")

caps = [
    ("Anomaly Detection",       ["Unsupervised ML on metrics & logs", "Baseline learning per account/service", "Dynamic thresholds — no manual tuning"], ACCENT1),
    ("Root Cause Analysis",     ["Causal graph correlations", "Cross-account blast radius mapping", "Timeline reconstruction for incidents"], ACCENT2),
    ("Intelligent Alerting",    ["Alert grouping & deduplication", "Noise suppression (>80% reduction)", "Priority scoring via ML"], ACCENT1),
    ("Auto-Remediation",        ["Runbook automation via SSM/Lambda", "Self-healing patterns (restart, scale, rollback)", "Guardrails with approval workflows"], ACCENT2),
    ("Cost Intelligence",       ["RI/Savings Plan recommendation", "Anomaly spend alerts per OU", "Rightsizing across 200 accounts"], ACCENT3),
    ("Security Operations",     ["GuardDuty + SecurityHub correlation", "Automated threat response playbooks", "Compliance drift detection"], ACCENT3),
]
for i, (title, bullets, col) in enumerate(caps):
    c = i % 2
    r = i // 2
    x = 0.35 + c * 6.5
    y = 1.25 + r * 2.0
    bullet_card(s, x, y, 6.2, 1.85, title, bullets, title_color=col)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — Architecture Diagram
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "AIOps Reference Architecture", "AWS-native — 200 Account Enterprise Setup")

# ── LAYER LABELS ────────────────────────────────────────────────────────────
layers = [
    (0.55, "DATA SOURCES",     ACCENT3),
    (1.65, "INGESTION",        ACCENT1),
    (2.75, "AI/ML ENGINE",     ACCENT2),
    (3.85, "ACTION LAYER",     ACCENT1),
    (4.95, "CONSUMPTION",      ACCENT2),
]
for y, label, col in layers:
    add_rect(s, 0.08, y + 0.85, 0.28, 0.62, fill=col)
    add_text(s, label, 0.08, y + 0.87, 0.28, 0.58, size=6, bold=True, color=DARK_BG,
             align=PP_ALIGN.CENTER)

# ── ROW 0: Data Sources ─────────────────────────────────────────────────────
sources = ["CloudWatch\nMetrics", "CloudTrail\nLogs", "VPC Flow\nLogs", "Config\nChanges",
           "GuardDuty\nFindings", "Cost &\nBilling", "App\nMetrics", "X-Ray\nTraces"]
for i, s_name in enumerate(sources):
    x = 0.45 + i * 1.6
    add_rect(s, x, 0.9, 1.45, 0.65, fill=RGBColor(0x14,0x3D,0x6B), line=ACCENT3, line_w=0.8)
    add_text(s, s_name, x + 0.05, 0.92, 1.35, 0.6, size=8, color=LIGHT_GRAY,
             align=PP_ALIGN.CENTER)

# arrow row 0→1
add_text(s, "▼  Cross-Account Data Collection via AWS Organizations + EventBridge / Kinesis Data Streams",
         0.45, 1.58, 12.5, 0.3, size=9, color=ACCENT3, italic=True)

# ── ROW 1: Ingestion ─────────────────────────────────────────────────────────
ingestion = [
    ("EventBridge\nPipes",    ACCENT1), ("Kinesis Data\nFirehose",  ACCENT1),
    ("OpenSearch\nIngestion", ACCENT1), ("S3 Data\nLake",           ACCENT1),
    ("Managed Grafana\nAgent",ACCENT1),
]
for i, (name, col) in enumerate(ingestion):
    x = 0.45 + i * 2.55
    add_rect(s, x, 1.93, 2.35, 0.62, fill=RGBColor(0x0A,0x3D,0x62), line=col, line_w=1.0)
    add_text(s, name, x + 0.1, 1.95, 2.15, 0.58, size=9, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s, "▼  Unified Telemetry Store  →  AI/ML Processing",
         0.45, 2.58, 12.5, 0.3, size=9, color=ACCENT1, italic=True)

# ── ROW 2: AI/ML Engine ──────────────────────────────────────────────────────
ml_boxes = [
    ("Amazon\nDevOps Guru", ACCENT2), ("Amazon\nDetective",   ACCENT2),
    ("Bedrock\nClaude 4",   ACCENT2), ("SageMaker\nPipelines",ACCENT2),
    ("Cost\nAnomaly Det.",  ACCENT2),
]
for i, (name, col) in enumerate(ml_boxes):
    x = 0.45 + i * 2.55
    add_rect(s, x, 2.93, 2.35, 0.62, fill=RGBColor(0x05,0x4A,0x29), line=col, line_w=1.0)
    add_text(s, name, x + 0.1, 2.95, 2.15, 0.58, size=9, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s, "▼  Enriched Insights  →  Action Decisions",
         0.45, 3.58, 12.5, 0.3, size=9, color=ACCENT2, italic=True)

# ── ROW 3: Action Layer ───────────────────────────────────────────────────────
action_boxes = [
    ("Systems Manager\nRunbooks",  ACCENT1), ("Lambda\nRemediators", ACCENT3),
    ("SNS / PagerDuty\nAlerting",  ACCENT1), ("Jira / ServiceNow\nTickets", ACCENT1),
    ("Slack / Teams\nChatOps",     ACCENT2),
]
for i, (name, col) in enumerate(action_boxes):
    x = 0.45 + i * 2.55
    add_rect(s, x, 3.93, 2.35, 0.62, fill=RGBColor(0x4A,0x1A,0x00), line=col, line_w=1.0)
    add_text(s, name, x + 0.1, 3.95, 2.15, 0.58, size=9, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s, "▼  Dashboards  &  Reports  →  Teams",
         0.45, 4.58, 12.5, 0.3, size=9, color=ACCENT1, italic=True)

# ── ROW 4: Consumption ────────────────────────────────────────────────────────
cons_boxes = [
    ("Amazon Managed\nGrafana",       ACCENT2), ("CloudWatch\nDashboards",   ACCENT1),
    ("OpenSearch\nDashboards",        ACCENT2), ("Executive\nReporting S3",  ACCENT2),
    ("Bedrock Agent\nChat Interface", ACCENT2),
]
for i, (name, col) in enumerate(cons_boxes):
    x = 0.45 + i * 2.55
    add_rect(s, x, 4.93, 2.35, 0.62, fill=RGBColor(0x1A,0x2A,0x4A), line=col, line_w=1.0)
    add_text(s, name, x + 0.1, 4.95, 2.15, 0.58, size=9, color=WHITE, align=PP_ALIGN.CENTER)

# AWS Organizations badge
add_rect(s, 0.45, 5.7, 12.35, 0.35, fill=RGBColor(0x1B,0x1B,0x3A), line=YELLOW, line_w=1.0)
add_text(s, "AWS Organizations — 200 Accounts  |  Control Tower  |  SCPs  |  Trusted Advisor  |  Security Hub (Aggregator)",
         0.6, 5.72, 12.0, 0.3, size=9, color=YELLOW, align=PP_ALIGN.CENTER)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — AWS Services Deep Dive
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "AWS-Native AIOps Services", "The building blocks for your platform")

services = [
    ("Amazon DevOps Guru",      "ML-powered operational recommendations\nAnomaly detection for AWS resources\nInsight notifications via SNS", ACCENT1),
    ("Amazon Detective",        "Security investigation graph\nCorrelates GuardDuty + CloudTrail\nAuto builds behavior baselines", ACCENT2),
    ("Amazon Bedrock (Claude)", "Natural language incident analysis\nRunbook generation & summarisation\nChatOps AI assistant interface", ACCENT2),
    ("Cost Anomaly Detection",  "ML-based spend anomaly alerts\nPer-service, per-account monitoring\nSlack/email notification hooks", ACCENT3),
    ("CloudWatch Anomaly Det.", "Statistical baselines for all metrics\nBand-based alerting (no manual thresh.)\nWorks across all 200 accounts", ACCENT1),
    ("Security Hub + Findings", "Aggregated security posture score\nCross-account findings correlation\nAuto-suppression of known noise", ACCENT3),
    ("Systems Manager OpsItems","Auto-creates ops items from findings\nRunbook execution & approval gates\nIntegrates with ITSM tools", ACCENT1),
    ("Amazon OpenSearch",       "Log analytics at petabyte scale\nML anomaly detection plugin\nKibana-style dashboards", ACCENT2),
]
for i, (name, desc, col) in enumerate(services):
    c = i % 2
    r = i // 2
    x = 0.35 + c * 6.5
    y = 1.25 + r * 1.45
    add_rect(s, x, y, 6.2, 1.3, fill=MID_BG, line=col, line_w=1.0)
    add_text(s, name, x + 0.15, y + 0.08, 5.8, 0.38, size=13, bold=True, color=col)
    add_text(s, desc, x + 0.15, y + 0.48, 5.8, 0.75, size=10, color=LIGHT_GRAY)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Configuration Guide
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "Configuration Guide", "Setting up AIOps across 200 AWS Accounts")

steps = [
    ("1", "Enable AWS Organizations Delegated Admin",
     "Designate a Management/Security account as AIOps hub. Enable trusted access for DevOps Guru, Security Hub, Detective, and Cost Anomaly Detection in all member accounts via SCPs.",
     ACCENT1),
    ("2", "Deploy Control Tower + AFT",
     "Use Account Factory for Terraform (AFT) to push baseline CloudWatch, DevOps Guru enrollment, and Config Rules to every account via customisations pipeline.",
     ACCENT2),
    ("3", "Configure Cross-Account Observability",
     "Enable CloudWatch cross-account observability. Set monitoring account as sink. Deploy CloudWatch agent via Systems Manager Distributor across all EC2 fleets.",
     ACCENT1),
    ("4", "Stand Up Central OpenSearch Domain",
     "Deploy OpenSearch in monitoring account. Configure Kinesis Firehose subscriptions from each member account CloudWatch Logs group to stream into OpenSearch.",
     ACCENT2),
    ("5", "Enable & Train DevOps Guru",
     "Enable DevOps Guru in all accounts (via AFT). Allow 2-week learning period for ML baseline. Configure resource groupings by application/OU for scoped insights.",
     ACCENT3),
    ("6", "Wire Bedrock Agent for ChatOps",
     "Deploy Bedrock Agent with Claude 4. Connect to Lambda tools: query CloudWatch, OpenSearch, DevOps Guru APIs. Integrate with Slack/Teams via API Gateway webhook.",
     ACCENT2),
]
for i, (num, title, desc, col) in enumerate(steps):
    c = i % 2
    r = i // 2
    x = 0.35 + c * 6.5
    y = 1.25 + r * 2.0
    add_rect(s, x, y, 6.2, 1.85, fill=MID_BG, line=col, line_w=1.0)
    add_rect(s, x, y, 0.5, 1.85, fill=col)
    add_text(s, num, x + 0.02, y + 0.6, 0.46, 0.6, size=20, bold=True, color=DARK_BG, align=PP_ALIGN.CENTER)
    add_text(s, title, x + 0.6, y + 0.1, 5.45, 0.4, size=12, bold=True, color=col)
    add_text(s, desc,  x + 0.6, y + 0.52, 5.45, 1.2, size=9.5, color=LIGHT_GRAY)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — Benefits & ROI
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "Benefits & ROI", "What your organisation gains")

metrics = [
    ("80%",  "Alert Noise\nReduction",         ACCENT1),
    ("60%",  "Faster MTTR",                    ACCENT2),
    ("35%",  "Cloud Cost\nSavings",             ACCENT3),
    ("90%",  "Coverage\n(auto-enroll)",         YELLOW),
]
for i, (val, label, col) in enumerate(metrics):
    x = 0.4 + i * 3.25
    add_rect(s, x, 1.1, 3.0, 1.5, fill=MID_BG, line=col, line_w=2.5)
    add_text(s, val,   x + 0.15, 1.15, 2.7, 0.8, size=38, bold=True, color=col, align=PP_ALIGN.CENTER)
    add_text(s, label, x + 0.15, 1.92, 2.7, 0.55, size=11, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

benefits = [
    ("Operational Excellence",  ["Single pane of glass across all 200 accounts", "Proactive incident prevention vs reactive firefighting", "Self-healing reduces after-hours pages by 70%"]),
    ("Security Posture",         ["Continuous compliance monitoring at scale", "Automated threat response in minutes not hours", "Unified security score per OU and account"]),
    ("Cost Optimisation",        ["Real-time spend anomaly detection", "Rightsizing recommendations across entire fleet", "Idle resource detection with auto-scheduling"]),
    ("Team Productivity",        ["Junior engineers can handle Tier-1 incidents via AI chat", "Runbooks are auto-generated and kept current", "Reduces escalation burden on senior SREs"]),
]
for i, (title, bullets) in enumerate(benefits):
    c = i % 2
    r = i // 2
    x = 0.35 + c * 6.5
    y = 2.85 + r * 2.1
    col = [ACCENT1, ACCENT2, ACCENT3, YELLOW][i]
    bullet_card(s, x, y, 6.2, 1.9, title, bullets, title_color=col)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — Deployment Roadmap
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "Deployment Roadmap", "Phased approach — low risk, high value")

phases = [
    ("Phase 1\nWeeks 1–4",  "Foundation",
     ["Enable Security Hub aggregator", "CloudWatch cross-account observability", "Cost Anomaly Detection (all accounts)", "DevOps Guru — pilot OU (20 accounts)"],
     ACCENT1),
    ("Phase 2\nWeeks 5–8",  "Intelligence",
     ["Roll out DevOps Guru to all accounts", "Deploy OpenSearch + Kinesis pipeline", "Configure CloudWatch anomaly detection", "Integrate PagerDuty / SNS alerting"],
     ACCENT2),
    ("Phase 3\nWeeks 9–12", "Automation",
     ["SSM Runbook library (top 20 incident types)", "Lambda auto-remediators with guardrails", "Jira/ServiceNow OpsItems integration", "Bedrock ChatOps agent (internal beta)"],
     ACCENT3),
    ("Phase 4\nWeeks 13–16","Optimise & Scale",
     ["Full ChatOps rollout to all teams", "Custom ML models via SageMaker", "Executive dashboards & FinOps reports", "Continuous learning feedback loops"],
     YELLOW),
]

timeline_y = 1.2
add_rect(s, 0.4, timeline_y + 0.82, 12.5, 0.08, fill=ACCENT1)

for i, (phase_label, phase_name, tasks, col) in enumerate(phases):
    x = 0.4 + i * 3.23
    # dot on timeline
    add_rect(s, x + 1.2, timeline_y + 0.62, 0.36, 0.36, fill=col)

    # phase header
    add_rect(s, x, timeline_y + 1.1, 3.0, 0.7, fill=col)
    add_text(s, phase_label, x + 0.1, timeline_y + 1.12, 1.3, 0.65, size=9, bold=True, color=DARK_BG)
    add_text(s, phase_name,  x + 1.45, timeline_y + 1.22, 1.45, 0.45, size=13, bold=True, color=DARK_BG)

    # task card
    add_rect(s, x, timeline_y + 1.9, 3.0, 4.0, fill=MID_BG, line=col, line_w=1.0)
    ty = timeline_y + 2.05
    for task in tasks:
        add_text(s, f"• {task}", x + 0.15, ty, 2.75, 0.75, size=10, color=LIGHT_GRAY)
        ty += 0.78

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — Next Steps (Action Items)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
slide_title(s, "Next Steps", "Immediate actions to get started")

actions = [
    ("This Week",    ACCENT3, [
        "Identify AIOps champion (SRE lead or Cloud CoE owner)",
        "Designate monitoring/security aggregator AWS account",
        "Audit current alerting — count alarms across all 200 accounts",
        "Enable Security Hub free trial in management account",
    ]),
    ("Month 1",      ACCENT1, [
        "Enable DevOps Guru in 1 pilot OU (test accounts)",
        "Configure CloudWatch cross-account observability sink",
        "Enable Cost Anomaly Detection — immediate ROI",
        "Stand up OpenSearch domain in monitoring account",
    ]),
    ("Month 2–3",    ACCENT2, [
        "Roll out AFT customisation to enrol all 200 accounts",
        "Build top-10 SSM runbooks for most common incidents",
        "Integrate Bedrock Claude for incident summarisation",
        "Connect to your ITSM (Jira/ServiceNow) via OpsItems",
    ]),
    ("Enablement",   YELLOW, [
        "AWS Professional Services AIOps accelerator engagement",
        "Team training: AWS DevOps Guru + Bedrock workshops",
        "Define SLOs and error budgets for each service domain",
        "Establish AIOps Center of Excellence (CoE)",
    ]),
]

for i, (phase, col, items) in enumerate(actions):
    c = i % 2
    r = i // 2
    x = 0.35 + c * 6.5
    y = 1.25 + r * 2.9
    add_rect(s, x, y, 6.2, 2.7, fill=MID_BG, line=col, line_w=1.5)
    add_rect(s, x, y, 6.2, 0.5, fill=col)
    add_text(s, phase, x + 0.2, y + 0.07, 5.8, 0.38, size=15, bold=True, color=DARK_BG)
    for j, item in enumerate(items):
        add_text(s, f"  ✓  {item}", x + 0.15, y + 0.58 + j * 0.52, 5.85, 0.5, size=10.5, color=LIGHT_GRAY)

# ════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Closing / Summary
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_rect(s, 0, 1.8, 13.33, 3.2, fill=MID_BG)
accent_bar(s, ACCENT1)
add_rect(s, 0, 7.42, 13.33, 0.08, fill=ACCENT2)

add_text(s, "AIOps transforms 200-account chaos into",
         0.6, 2.0, 12.0, 0.7, size=30, bold=False, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "intelligent, self-healing AWS operations",
         0.6, 2.65, 12.0, 0.7, size=30, bold=True, color=ACCENT2, align=PP_ALIGN.CENTER)

kpis = [("80%", "Less Alert\nNoise"), ("60%", "Faster\nRecovery"), ("35%", "Cost\nSavings"), ("1 Pane", "Full\nVisibility")]
for i, (v, l) in enumerate(kpis):
    x = 1.5 + i * 2.7
    add_rect(s, x, 3.55, 2.3, 1.1, fill=DARK_BG, line=ACCENT1, line_w=1.5)
    add_text(s, v, x + 0.1, 3.6,  2.1, 0.5, size=22, bold=True, color=ACCENT1, align=PP_ALIGN.CENTER)
    add_text(s, l, x + 0.1, 4.08, 2.1, 0.5, size=10, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

add_text(s, "Start small. Expand fast. Let AI do the heavy lifting.",
         0.6, 4.85, 12.0, 0.5, size=16, italic=True, color=ACCENT3, align=PP_ALIGN.CENTER)
add_text(s, "Questions?  |  contact your AWS account team for an AIOps Workshop",
         0.6, 5.4, 12.0, 0.4, size=12, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# ── Save ─────────────────────────────────────────────────────────────────────
out = "/workshop/ai-ops/AIOps_AWS_200Accounts_Presentation.pptx"
prs.save(out)
print(f"Saved: {out}")
print(f"Slides: {len(prs.slides)}")
