"""
Example: "The Future of Remote Work"
=====================================
Demonstrates all six layout patterns using the DesignSystem library.
Run:
    pip install python-pptx
    python example_presentation.py
Output: remote_work.pptx
"""

from design_system import DesignSystem

ds  = DesignSystem(palette="Ocean Gradient")
prs = ds.new_presentation()

# ── Slide 1 — Title (dark) ────────────────────────────────────────────────
ds.add_title_slide(
    prs,
    title    = "The Future of Remote Work",
    subtitle = "Trends, Challenges, and Strategies for 2025 and Beyond",
    caption  = "Annual Workforce Insights Report · 2025",
)

# ── Slide 2 — Pattern E: Half-bleed panel + content ──────────────────────
ds.add_half_bleed_slide(
    prs,
    title       = "Why Remote Work Is Here to Stay",
    panel_label = "Context",
    body_lines  = [
        "74% of companies plan to permanently expand remote options "
        "following the post-pandemic period.",
        "",
        "Knowledge workers report a 13% productivity increase when "
        "working from home — Stanford, 2024.",
        "",
        "Talent pools are now global: top companies compete for engineers "
        "across time zones, not zip codes.",
    ],
    caption = "Source: Gartner Workforce Survey 2024 · Stanford Research 2024",
)

# ── Slide 3 — Pattern C: Big stat callout ────────────────────────────────
ds.add_stat_slide(
    prs,
    title   = "The Scale of the Shift",
    stat    = "62%",
    stat_label = "of US workers currently work remotely at least part-time",
    supporting_points = [
        "Up from 24% before 2020",
        "Remote job postings grew 8× in 4 years",
        "Office occupancy plateaued at ~47% nationally",
        "Hybrid models dominate: 3 days office, 2 remote is most common",
        "Asia-Pacific adoption accelerating fastest at +31% YoY",
    ],
    caption = "US Bureau of Labor Statistics · LinkedIn Job Market Report 2024",
)

# ── Slide 4 — Pattern B: Three cards ─────────────────────────────────────
ds.add_three_card_slide(
    prs,
    title = "Three Pillars of Remote Success",
    cards = [
        {
            "title": "Async-First Culture",
            "body":  (
                "Shift default communication from meetings to written "
                "documents. Record decisions. Use shared wikis. "
                "Respect time-zone overlap windows."
            ),
        },
        {
            "title": "Infrastructure & Security",
            "body":  (
                "Zero-trust network access, endpoint MDM, and encrypted "
                "storage are no longer optional. Treat every home office "
                "as a branch office."
            ),
        },
        {
            "title": "Intentional Connection",
            "body":  (
                "Schedule quarterly on-sites. Create virtual watercooler "
                "rituals. Measure belonging, not just satisfaction, in "
                "engagement surveys."
            ),
        },
    ],
    caption = "Framework adapted from GitLab Remote Playbook v12",
)

# ── Slide 5 — Pattern A: Two columns ─────────────────────────────────────
ds.add_two_column_slide(
    prs,
    title = "Manager Challenges vs. Employee Expectations",
    left_bullets = [
        "Managers cite:",
        "• Difficulty tracking output vs. hours",
        "• Reduced spontaneous collaboration",
        "• Onboarding complexity for new hires",
        "• Compliance across multi-state payroll",
    ],
    right_is_stat  = True,
    stat_number    = "91%",
    stat_label     = "of employees want to keep remote flexibility as a permanent benefit",
    caption = "McKinsey Future of Work Survey 2024",
)

# ── Slide 6 — Pattern D: 2×2 grid ────────────────────────────────────────
ds.add_grid_slide(
    prs,
    title  = "Remote Work Tool Landscape",
    blocks = [
        {
            "title": "Communication",
            "body":  "Slack, Teams, Loom — default to async video for nuanced topics; chat for quick pings.",
        },
        {
            "title": "Project Management",
            "body":  "Linear, Jira, Notion — single source of truth beats four competing spreadsheets.",
        },
        {
            "title": "Documentation",
            "body":  "Confluence, Notion, Coda — every decision documented = fewer re-litigated debates.",
        },
        {
            "title": "Culture & HR",
            "body":  "Donut, Lattice, Leapsome — invest in tooling that makes belonging measurable.",
        },
    ],
    caption = "Tool landscape current as of Q1 2025",
)

# ── Slide 7 — Pattern F: Timeline ────────────────────────────────────────
ds.add_timeline_slide(
    prs,
    title = "Roadmap to a Remote-Ready Organization",
    steps = [
        {
            "number": "1",
            "title":  "Audit",
            "body":   "Map every role by location-dependency. Identify blockers.",
        },
        {
            "number": "2",
            "title":  "Policy",
            "body":   "Draft a clear remote policy with eligibility, equipment allowances, and expectations.",
        },
        {
            "number": "3",
            "title":  "Tooling",
            "body":   "Standardize the communication + docs stack. Train managers first.",
        },
        {
            "number": "4",
            "title":  "Iterate",
            "body":   "Run quarterly surveys. Adjust policy based on data, not anecdote.",
        },
    ],
    caption = "Typical rollout: 6–9 months for orgs of 200–1,000 employees",
)

# ── Slide 8 — Conclusion (dark) ───────────────────────────────────────────
ds.add_conclusion_slide(
    prs,
    heading    = "Key Takeaways",
    takeaways  = [
        "Remote work is a permanent structural shift, not a temporary accommodation.",
        "Success requires intentional systems — not just tools.",
        "Managers need re-skilling more than employees do.",
        "Async-first culture unlocks both flexibility and productivity.",
        "Measure belonging and output together, never in isolation.",
    ],
    cta = "Download the full playbook at remotework.example.com/2025",
)

# ── Save ──────────────────────────────────────────────────────────────────
output_path = "remote_work.pptx"
prs.save(output_path)
print(f"Saved: {output_path}  ({len(prs.slides)} slides)")
