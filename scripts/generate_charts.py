"""
Generate publication-grade visual aids for the Cyber Threat Landscape Analysis
and Strategic Planning Report.
"""

import os
from pathlib import Path
os.environ.setdefault("MPLCONFIGDIR", str(Path(__file__).resolve().parent / ".mplcache"))
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

OUT_DIR = Path(__file__).resolve().parent.parent / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Executive cybersecurity palette
NAVY = "#0F172A"
DARK_SLATE = "#1E293B"
SLATE = "#475569"
MUTED = "#64748B"
BORDER = "#CBD5E1"
BG_LIGHT = "#F8FAFC"
WHITE = "#FFFFFF"

BLUE = "#1D4ED8"
BLUE_LIGHT = "#93C5FD"
TEAL = "#0D9488"
TEAL_LIGHT = "#99F6E4"
AMBER = "#D97706"
AMBER_LIGHT = "#FDE68A"
ORANGE = "#EA580C"
CRIMSON = "#DC2626"
CRIMSON_LIGHT = "#FCA5A5"
GREEN = "#15803D"
GREEN_LIGHT = "#BBF7D0"
PURPLE = "#6D28D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Segoe UI", "Calibri", "Arial", "DejaVu Sans"],
    "axes.edgecolor": BORDER,
    "axes.linewidth": 0.8,
    "figure.facecolor": WHITE,
    "axes.facecolor": WHITE,
})


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(colors=DARK_SLATE, labelsize=9.5)


def fig1_initial_access_and_velocity():
    """Figure 1: Verizon DBIR 2025 vs 2026 Shifts & Adversary Breakout vs Remediation Gap."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.8), gridspec_kw={"width_ratios": [1.15, 1.0]})
    fig.patch.set_facecolor(WHITE)

    # Panel A: 2025 vs 2026 Key Threat & Patching Metrics
    metrics = [
        "KEV Full Remediation\nRate (%)",
        "Vulnerability Exploitation\nas Initial Access (%)",
        "Breaches Involving\nRansomware (%)",
        "Median KEV Remediation\nTime (Days)",
    ]
    vals_2025 = [38, 20, 44, 32]
    vals_2026 = [26, 31, 48, 43]
    y = np.arange(len(metrics))
    h = 0.34

    bars_25 = ax1.barh(y + h / 2, vals_2025, height=h, color=BLUE_LIGHT, edgecolor=BLUE, linewidth=0.8, label="2025 DBIR")
    bars_26 = ax1.barh(y - h / 2, vals_2026, height=h, color=NAVY, edgecolor=NAVY, linewidth=0.8, label="2026 DBIR")

    # Highlight deteriorating KEV compliance in crimson on 2026 bar 0 and bar 3
    bars_26[0].set_color(CRIMSON)
    bars_26[0].set_edgecolor(CRIMSON)
    bars_26[3].set_color(ORANGE)
    bars_26[3].set_edgecolor(ORANGE)

    for idx, (b25, b26) in enumerate(zip(bars_25, bars_26)):
        unit = "d" if idx == 3 else "%"
        ax1.text(b25.get_width() + 0.9, b25.get_y() + b25.get_height() / 2,
                 f"{vals_2025[idx]}{unit}", va="center", ha="left", fontsize=9, color=SLATE, fontweight="bold")
        delta = vals_2026[idx] - vals_2025[idx]
        sign = "+" if delta > 0 else ""
        delta_col = CRIMSON if (idx in [1, 2, 3] and delta > 0) or (idx == 0 and delta < 0) else TEAL
        ax1.text(b26.get_width() + 0.9, b26.get_y() + b26.get_height() / 2,
                 f"{vals_2026[idx]}{unit} ({sign}{delta}{unit})", va="center", ha="left",
                 fontsize=9, color=delta_col, fontweight="bold")

    ax1.set_yticks(y)
    ax1.set_yticklabels(metrics, fontsize=9.5, fontweight="bold", color=DARK_SLATE)
    ax1.set_xlim(0, 64)
    ax1.set_xlabel("Percentage (%) / Remediation Duration (Days)", fontsize=9.5, color=SLATE, labelpad=6)
    ax1.set_title("A. Threat & Patching Shifts (2025 vs. 2026)", fontsize=11.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax1.xaxis.grid(True, linestyle="--", alpha=0.45, color=BORDER)
    ax1.set_axisbelow(True)
    ax1.legend(loc="lower right", frameon=True, facecolor=BG_LIGHT, edgecolor=BORDER, fontsize=9)
    style_axes(ax1)

    # Panel B: Velocity Gap (Log Scale in Minutes)
    stages = [
        "Fastest eCrime Breakout\n(CrowdStrike, 2026)",
        "Avg. eCrime Breakout\n(CrowdStrike, 2026)",
        "CISA BOD 26-04 Tier 1/2\n(High-Risk 3-Day SLA)",
        "Median Enterprise KEV\nPatch Time (DBIR, 2026)",
    ]
    minutes = [0.45, 29, 4320, 61920]
    human_labels = ["27 sec", "29 min", "3 days (4,320 min)", "43 days (61,920 min)"]
    colors = [CRIMSON, ORANGE, BLUE, SLATE]

    y2 = np.arange(len(stages))[::-1]
    bars_v = ax2.barh(y2, minutes, height=0.52, color=colors, edgecolor=NAVY, linewidth=0.6)
    ax2.set_xscale("log")
    ax2.set_xlim(0.15, 600000)
    ax2.set_yticks(y2)
    ax2.set_yticklabels(stages, fontsize=9.5, fontweight="bold", color=DARK_SLATE)
    ax2.set_xlabel("Time Window (Minutes, Log Scale)", fontsize=9.5, color=SLATE, labelpad=6)
    ax2.set_title("B. Adversary Breakout vs. Patching Latency", fontsize=11.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax2.xaxis.grid(True, which="major", linestyle="--", alpha=0.45, color=BORDER)
    ax2.set_axisbelow(True)

    for b, lbl in zip(bars_v, human_labels):
        ax2.text(b.get_width() * 1.25, b.get_y() + b.get_height() / 2,
                 lbl, va="center", ha="left", fontsize=9, fontweight="bold", color=NAVY)

    # Callout box highlighting the 2,135x gap (point cleanly to top edge of bar, away from "29 min" text)
    ax2.annotate(
        "2,135x Velocity Gap\nAvg. breakout (29 min) vs.\nmedian KEV patch (43 days)",
        xy=(14.0, 2.26), xytext=(220, 2.62),
        fontsize=8.8, fontweight="bold", color=CRIMSON,
        bbox=dict(boxstyle="round,pad=0.45", facecolor="#FEF2F2", edgecolor=CRIMSON, linewidth=1.0),
        arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.3, connectionstyle="arc3,rad=-0.18"),
    )
    style_axes(ax2)

    fig.suptitle(
        "Global Threat Dynamics: Initial Access Shift & The Defender Velocity Gap (2025–2026)",
        fontsize=13.5, fontweight="bold", color=NAVY, y=0.98
    )
    fig.text(
        0.5, 0.015,
        "Sources: Verizon (2025, 2026) DBIR; CrowdStrike (2026) Global Threat Report; CISA (2026b) BOD 26-04.",
        ha="center", fontsize=8.5, color=MUTED, style="italic"
    )
    plt.tight_layout(rect=[0.0, 0.04, 1.0, 0.93])
    fig.savefig(OUT_DIR / "fig1_initial_access_trends.png", dpi=300)
    plt.close(fig)


def fig2_breach_economics():
    """Figure 2: Breach Financial Impact (IBM 2025-2026) & Key Risk Multipliers."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.8), gridspec_kw={"width_ratios": [1.1, 1.05]})
    fig.patch.set_facecolor(WHITE)

    # Panel A: Average Data Breach Cost ($M USD)
    categories = [
        "2025 Global\nBaseline",
        "2026 Global\nBaseline",
        "Shadow AI\n(2026)",
        "Prompt\nInjection",
        "AI-Enabled\nBreach",
        "Model\nInversion",
    ]
    costs = [4.44, 4.99, 5.39, 5.89, 6.00, 6.07]
    bar_cols = [BLUE_LIGHT, BLUE, AMBER, ORANGE, CRIMSON, "#991B1B"]

    x = np.arange(len(categories))
    bars = ax1.bar(x, costs, width=0.56, color=bar_cols, edgecolor=NAVY, linewidth=0.6)
    ax1.set_xticks(x)
    ax1.set_xticklabels(categories, fontsize=8.6, fontweight="bold", color=DARK_SLATE)
    ax1.set_ylim(0, 7.8)
    ax1.set_ylabel("Average Breach Cost ($ Millions USD)", fontsize=9.5, color=SLATE)
    ax1.set_title("A. Global Data Breach Cost Escalation & AI Vectors", fontsize=11.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax1.yaxis.grid(True, linestyle="--", alpha=0.45, color=BORDER)
    ax1.set_axisbelow(True)

    for b, c in zip(bars, costs):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.14,
                 f"${c:.2f}M", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=NAVY, parse_math=False)

    # Executive callout strip inside Panel A (parse_math=False prevents '$' math parsing)
    ax1.text(
        0.02, 0.95,
        "U.S. Peak Average (2026): $11.50M  |  AI & Automation Savings: ~$2.00M saved\n"
        "Sophos Avg. Ransomware Recovery (excl. ransom): $1.70M (+11% YoY)",
        transform=ax1.transAxes, va="top", ha="left", fontsize=8.4, color=DARK_SLATE,
        parse_math=False,
        bbox=dict(boxstyle="round,pad=0.45", facecolor=BG_LIGHT, edgecolor=BLUE, linewidth=0.9)
    )
    style_axes(ax1)

    # Panel B: Critical Threat & Control Gap Indicators (%)
    indicators = [
        "Malware-Free Detections\n(CrowdStrike, 2026)",
        "Orgs Lacking Visibility >50%\nVendor Ecosystem (SecurityScorecard, 2026)",
        "Phishing Share of Social Eng.\nIncidents (ENISA, 2025)",
        "Orgs Experiencing Supply Chain\nIncident (Docker & Omdia, 2026)",
        "Ransomware Victims Refusing\nto Pay (Sophos, 2026: 70–80%)",
        "Compromised Corporate Accounts\nWith MFA Enabled (Obsidian, 2025)",
    ]
    pcts = [82, 78, 78, 77, 75, 60]
    cols_b = [CRIMSON, ORANGE, PURPLE, AMBER, TEAL, BLUE]

    y = np.arange(len(indicators))[::-1]
    bars2 = ax2.barh(y, pcts, height=0.56, color=cols_b, edgecolor=NAVY, linewidth=0.6)
    ax2.set_yticks(y)
    ax2.set_yticklabels(indicators, fontsize=8.6, fontweight="bold", color=DARK_SLATE)
    ax2.set_xlim(0, 102)
    ax2.set_xlabel("Reported Prevalence / Rate (%)", fontsize=9.5, color=SLATE)
    ax2.set_title("B. Enterprise Exposure & Evasion Benchmarks", fontsize=11.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax2.xaxis.grid(True, linestyle="--", alpha=0.45, color=BORDER)
    ax2.set_axisbelow(True)

    for idx, (b, p) in enumerate(zip(bars2, pcts)):
        txt = "70–80%" if idx == 4 else ("~78%" if idx == 2 else f"{p}%")
        ax2.text(b.get_width() + 1.5, b.get_y() + b.get_height() / 2,
                 txt, va="center", ha="left", fontsize=9.2, fontweight="bold", color=NAVY)
    style_axes(ax2)

    fig.suptitle(
        "Cyber Threat Economics & Enterprise Control-Gap Telemetry (2025–2026)",
        fontsize=13.5, fontweight="bold", color=NAVY, y=0.98
    )
    fig.text(
        0.5, 0.015,
        "Sources: IBM Security & Ponemon (2025, 2026); CrowdStrike (2026); ENISA (2025); Docker & Omdia (2026); SecurityScorecard (2026); Sophos (2026); Obsidian (2025).",
        ha="center", fontsize=8.3, color=MUTED, style="italic"
    )
    plt.tight_layout(rect=[0.0, 0.04, 1.0, 0.93])
    fig.savefig(OUT_DIR / "fig2_breach_economics.png", dpi=300)
    plt.close(fig)


def fig3_threat_risk_matrix():
    """Figure 3: 5x5 Risk Assessment Heatmap & Inherent vs. Residual Risk Reduction."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.8, 6.2), gridspec_kw={"width_ratios": [1.05, 1.08]})
    fig.patch.set_facecolor(WHITE)

    # Color zones for 5x5 matrix (Likelihood row 1..5, Impact col 1..5)
    def cell_color(l_val, i_val):
        score = l_val * i_val
        if score >= 17:
            return "#FEE2E2"  # Critical (Light Crimson)
        if score >= 12:
            return "#FFEDD5"  # High (Light Orange)
        if score >= 6:
            return "#FEF9C3"  # Medium (Light Amber)
        return "#DCFCE7"      # Low (Light Green)

    for l_val in range(1, 6):
        for i_val in range(1, 6):
            rect = mpatches.Rectangle((i_val - 0.5, l_val - 0.5), 1, 1,
                                      facecolor=cell_color(l_val, i_val),
                                      edgecolor="#94A3B8", linewidth=0.8)
            ax1.add_patch(rect)
            ax1.text(i_val + 0.38, l_val - 0.38, str(l_val * i_val),
                     fontsize=7.8, color="#64748B", ha="right", va="bottom", alpha=0.85)

    # Threat coordinates (Impact, Likelihood) across 8 profiles (T1-T8), neatly offset so zero badges overlap cell scores
    threats = [
        ("T1", "Ransomware (RaaS) & Multi-Extortion", 5, 5, 25, 3, 2, 6, (5.0, 5.08)),
        ("T2", "Zero-Day & Edge Device Exploitation", 4, 5, 20, 3, 2, 6, (3.76, 5.18)),
        ("T3", "Cloud Identity, Session & NHI Abuse", 5, 4, 20, 3, 2, 6, (5.0, 4.08)),
        ("T4", "Phishing, Social Eng. & BEC Fraud", 4, 5, 20, 3, 2, 6, (4.18, 4.95)),
        ("T5", "AI-Powered Attacks & LLM Threats", 4, 4, 16, 2, 3, 6, (3.76, 4.20)),
        ("T6", "Software Supply Chain & CI/CD Poisoning", 4, 4, 16, 3, 2, 6, (4.18, 3.94)),
        ("T7", "Nation-State APT & OT/ICS Disruption", 5, 3, 15, 3, 2, 6, (5.0, 3.08)),
        ("T8", "Post-Quantum HNDL Cryptographic Risk", 4, 3, 12, 3, 1, 3, (4.0, 3.08)),
    ]

    for tid, _, imp, lik, inh, rimp, rlik, rscore, (px, py) in threats:
        ax1.scatter(px, py, s=390, color=NAVY, edgecolor=WHITE, linewidth=1.5, zorder=5)
        ax1.text(px, py, tid, color=WHITE, fontsize=8.8, fontweight="bold", ha="center", va="center", zorder=6)

    # Legend for matrix zones
    zone_patches = [
        mpatches.Patch(facecolor="#DCFCE7", edgecolor="#94A3B8", label="Low (1–5)"),
        mpatches.Patch(facecolor="#FEF9C3", edgecolor="#94A3B8", label="Medium (6–11)"),
        mpatches.Patch(facecolor="#FFEDD5", edgecolor="#94A3B8", label="High (12–16)"),
        mpatches.Patch(facecolor="#FEE2E2", edgecolor="#94A3B8", label="Critical (17–25)"),
    ]
    ax1.legend(handles=zone_patches, loc="lower left", ncol=2, fontsize=8.2, frameon=True, facecolor=WHITE, edgecolor=BORDER)

    ax1.set_xlim(0.5, 5.5)
    ax1.set_ylim(0.5, 5.5)
    ax1.set_xticks([1, 2, 3, 4, 5])
    ax1.set_xticklabels(["1\nNegligible", "2\nMinor", "3\nModerate", "4\nMajor", "5\nCatastrophic"], fontsize=8.8, fontweight="bold")
    ax1.set_yticks([1, 2, 3, 4, 5])
    ax1.set_yticklabels(["1 Rare", "2 Unlikely", "3 Possible", "4 Likely", "5 Almost\nCertain"], fontsize=8.8, fontweight="bold")
    ax1.set_xlabel("Potential Business & Operational Impact", fontsize=9.8, fontweight="bold", color=NAVY, labelpad=8)
    ax1.set_ylabel("Annualized Threat Likelihood", fontsize=9.8, fontweight="bold", color=NAVY, labelpad=6)
    ax1.set_title("A. Inherent Risk Heatmap (Baseline Exposure)", fontsize=11.2, fontweight="bold", color=NAVY, loc="left", pad=12)

    # Panel B: Inherent vs. Projected Residual Risk Estimate
    labels = [f"{t[0]}: {t[1]}" for t in threats]
    inherent = [t[4] for t in threats]
    residual = [t[7] for t in threats]
    y = np.arange(len(threats))[::-1]

    ax2.barh(y + 0.17, inherent, height=0.33, color=CRIMSON, alpha=0.88, edgecolor=NAVY, linewidth=0.5, label="Inherent Risk (L × I)")
    ax2.barh(y - 0.17, residual, height=0.33, color=TEAL, edgecolor=NAVY, linewidth=0.5, label="Projected Residual Risk (Est.)")

    for yi, inh, res in zip(y, inherent, residual):
        pct_drop = int((inh - res) / inh * 100 + 0.5)
        ax2.text(inh + 0.4, yi + 0.17, f"{inh}", va="center", ha="left", fontsize=8.6, fontweight="bold", color=CRIMSON)
        ax2.text(res + 0.4, yi - 0.17, f"{res}  (-{pct_drop}% est.)", va="center", ha="left", fontsize=8.5, fontweight="bold", color=TEAL)

    ax2.axvline(17, color=CRIMSON, linestyle=":", linewidth=1.0, alpha=0.7)
    ax2.text(17.2, 7.45, "Critical Threshold (17)", fontsize=8, color=CRIMSON, fontweight="bold")
    ax2.axvline(12, color=ORANGE, linestyle=":", linewidth=1.0, alpha=0.7)
    ax2.text(12.2, 7.45, "High (12)", fontsize=8, color=ORANGE, fontweight="bold")

    ax2.set_yticks(y)
    ax2.set_yticklabels(labels, fontsize=8.5, fontweight="bold", color=DARK_SLATE)
    ax2.set_xlim(0, 30.0)
    ax2.set_ylim(-0.6, 7.8)
    ax2.set_xlabel("Composite Risk Score (Scale 1–25)", fontsize=9.8, fontweight="bold", color=NAVY, labelpad=8)
    ax2.set_title("B. Inherent vs. Projected Residual Risk (Analyst Estimate)", fontsize=11.2, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax2.xaxis.grid(True, linestyle="--", alpha=0.45, color=BORDER)
    ax2.set_axisbelow(True)
    ax2.legend(loc="lower right", frameon=True, facecolor=BG_LIGHT, edgecolor=BORDER, fontsize=8.8)
    style_axes(ax2)

    fig.suptitle(
        "Quantitative Cyber Risk Assessment: 5×5 Matrix & Projected Control Impact (T1–T8)",
        fontsize=13.3, fontweight="bold", color=NAVY, y=0.98
    )
    fig.text(
        0.5, 0.015,
        "Methodology adapted from NIST SP 800-30 Rev. 1 (2012). Residual scores represent projected analyst estimates assuming full 12-month plan adherence.",
        ha="center", fontsize=8.4, color=MUTED, style="italic"
    )
    plt.tight_layout(rect=[0.0, 0.04, 1.0, 0.93])
    fig.savefig(OUT_DIR / "fig3_threat_risk_matrix.png", dpi=300)
    plt.close(fig)


def fig4_nist_csf_defense_architecture():
    """Figure 4: Integrated Strategic Defense Architecture (NIST CSF 2.0 + CISA ZTMM 2.0)."""
    fig, ax = plt.subplots(figsize=(13.8, 7.2))
    fig.patch.set_facecolor(WHITE)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    # Title banner
    ax.text(50, 96.5, "Integrated Strategic Cyber Defense Architecture (NIST CSF 2.0 & CISA ZTMM 2.0)",
            ha="center", va="center", fontsize=13.5, fontweight="bold", color=NAVY)
    ax.text(50, 92.8, "Mapping Core Security Functions to Zero Trust Pillars, Threat Mitigations (T1–T8), and Operational SLAs",
            ha="center", va="center", fontsize=9.8, color=SLATE)

    # Top Cross-Cutting Bar: GOVERN (GV)
    gov_box = FancyBboxPatch((2.5, 76), 95, 13.5, boxstyle="round,pad=0.6,rounding_size=1.2",
                             facecolor=NAVY, edgecolor=NAVY, linewidth=1.2)
    ax.add_patch(gov_box)
    ax.text(4.5, 86.2, "GOVERN (GV)  —  Cross-Cutting Enterprise Risk, Compliance & AI/Quantum Oversight",
            ha="left", va="center", fontsize=10.8, fontweight="bold", color=WHITE)
    gov_items = [
        "• Board KRI Dashboard & Risk Appetite",
        "• Formal AI Governance & Shadow-AI Policy",
        "• Third-Party / SBOM / SSDF Assurance",
        "• Crypto Inventory (CBOM) & PQC Mandate",
    ]
    for i, item in enumerate(gov_items):
        ax.text(4.8 + i * 23.6, 80.2, item, ha="left", va="center", fontsize=8.6, color="#E2E8F0", fontweight="bold")

    # 5 Execution Function Columns
    cols = [
        {
            "title": "IDENTIFY (ID)",
            "pillar": "Visibility & Asset Intel",
            "color": BLUE,
            "bg": "#EFF6FF",
            "items": [
                "Continuous Attack Surface\nManagement (EASM)",
                "Non-Human Identity (NHI)\n& OAuth App Inventory",
                "CI/CD & SBOM Dependency\nGraph Mapping",
                "OT/ICS, BEC Vendor Loop\n& Shadow AI Discovery",
                "BOD 26-04 4-Factor KEV\nRisk Prioritization",
            ],
            "target": "Addresses: T2, T3, T4, T6, T8",
        },
        {
            "title": "PROTECT (PR)",
            "pillar": "Identity, Edge & Data",
            "color": TEAL,
            "bg": "#F0FDFA",
            "items": [
                "Phishing-Resistant MFA\n(FIDO2) & DMARC/BIMI",
                "BOD 26-04 Tier 1/2 (72h)\n& BOD 26-02 EoS Retirement",
                "Microsegmentation (ZTNA)\n& IT/OT Air-Gap/DMZ",
                "Signed Builds (SLSA) &\nAI Input/Output Guardrails",
                "Hybrid PQC (FIPS 203/204)\nfor High-Sensitivity Data",
            ],
            "target": "Addresses: T1–T8 (All)",
        },
        {
            "title": "DETECT (DE)",
            "pillar": "Telemetry & Analytics",
            "color": PURPLE,
            "bg": "#F5F3FF",
            "items": [
                "Identity Threat Detection\n& Response (ITDR / CAE)",
                "Network Detection (NDR)\non Core Edge & Routers",
                "Behavioral Anti-Phishing &\nEDR LotL Telemetry",
                "CI/CD Runtime & Package\nInstall Anomaly Alerts",
                "LLM Prompt Injection &\nAgent Behavior Auditing",
            ],
            "target": "Addresses: T1–T7",
        },
        {
            "title": "RESPOND (RS)",
            "pillar": "Automation & Containment",
            "color": ORANGE,
            "bg": "#FFF7ED",
            "items": [
                "1-10-60 SLA (Detect 1m,\nTriage 10m, Isolate 60m)",
                "Automated SOAR Session\n& OAuth Token Revocation",
                "Host & Segment Quarantine\nto Beat 29m Breakout",
                "Out-of-Band Callback\nfor Wire / BEC Verification",
                "BOD 26-04 Tier-1 Forensic\nTriage & Memory Capture",
            ],
            "target": "Addresses: T1–T7",
        },
        {
            "title": "RECOVER (RC)",
            "pillar": "Resilience & Continuity",
            "color": GREEN,
            "bg": "#F0FDF4",
            "items": [
                "Immutable, Air-Gapped\n3-2-1-1-0 Backups",
                "Golden-Image & Clean-\nRoom AD Reconstruction",
                "Quarterly Ransomware &\nBEC Fraud Tabletop Drills",
                "Verified Recovery Time\nObjectives (RTO < 4 hrs)",
                "Post-Incident Lessons &\nControl Tuning Loop",
            ],
            "target": "Addresses: T1, T4, T6, T7",
        },
    ]

    col_w = 17.8
    gap = 1.5
    start_x = 2.5

    for idx, c in enumerate(cols):
        cx = start_x + idx * (col_w + gap)
        # Main column card
        card = FancyBboxPatch((cx, 15.5), col_w, 56.5, boxstyle="round,pad=0.4,rounding_size=1.0",
                              facecolor=c["bg"], edgecolor=c["color"], linewidth=1.3)
        ax.add_patch(card)

        # Header band
        hdr = FancyBboxPatch((cx, 65.0), col_w, 7.0, boxstyle="round,pad=0.4,rounding_size=0.9",
                             facecolor=c["color"], edgecolor=c["color"], linewidth=1.0)
        ax.add_patch(hdr)
        ax.text(cx + col_w / 2, 69.5, c["title"], ha="center", va="center", fontsize=10.2, fontweight="bold", color=WHITE)
        ax.text(cx + col_w / 2, 66.5, c["pillar"], ha="center", va="center", fontsize=8.0, color="#F8FAFC")

        # Bullet items
        for j, item in enumerate(c["items"]):
            iy = 59.5 - j * 9.0
            pill = FancyBboxPatch((cx + 0.8, iy - 3.3), col_w - 1.6, 7.2,
                                  boxstyle="round,pad=0.25,rounding_size=0.6",
                                  facecolor=WHITE, edgecolor=BORDER, linewidth=0.7)
            ax.add_patch(pill)
            ax.text(cx + col_w / 2, iy + 0.3, item, ha="center", va="center",
                    fontsize=7.9, color=DARK_SLATE, fontweight="bold", linespacing=1.22)

        # Target footer tag
        ax.text(cx + col_w / 2, 17.5, c["target"], ha="center", va="center",
                fontsize=7.7, fontweight="bold", color=c["color"])

        # Connector arrow from GOVERN down to each column
        arr = FancyArrowPatch((cx + col_w / 2, 75.5), (cx + col_w / 2, 72.5),
                              arrowstyle="->", mutation_scale=11, color=NAVY, linewidth=1.2)
        ax.add_patch(arr)

    # Bottom Cross-Cutting Foundation Bar: CISA ZTMM 2.0 Five Pillars
    zt_box = FancyBboxPatch((2.5, 4.5), 95, 8.2, boxstyle="round,pad=0.5,rounding_size=1.0",
                            facecolor="#F1F5F9", edgecolor=SLATE, linewidth=1.1)
    ax.add_patch(zt_box)
    ax.text(50, 10.3, "CISA Zero Trust Maturity Model (ZTMM v2.0) Foundational Pillars & Cross-Cutting Automation",
            ha="center", va="center", fontsize=9.5, fontweight="bold", color=NAVY)
    pillars = ["1. Identity", "2. Devices", "3. Networks", "4. Applications & Workloads", "5. Data"]
    for k, p in enumerate(pillars):
        px = 11.5 + k * 19.2
        p_pill = FancyBboxPatch((px - 7.8, 5.4), 15.6, 3.2, boxstyle="round,pad=0.2,rounding_size=0.6",
                                facecolor=WHITE, edgecolor=BLUE, linewidth=0.9)
        ax.add_patch(p_pill)
        ax.text(px, 7.0, p, ha="center", va="center", fontsize=8.3, fontweight="bold", color=BLUE)

    fig.text(
        0.5, 0.012,
        "Architecture synthesized from NIST Cybersecurity Framework (CSF) 2.0, CISA ZTMM v2.0, OWASP LLM Top 10 (2025), and NIST FIPS 203/204/205.",
        ha="center", fontsize=8.5, color=MUTED, style="italic"
    )
    plt.tight_layout(rect=[0.0, 0.025, 1.0, 1.0])
    fig.savefig(OUT_DIR / "fig4_nist_csf_defense_architecture.png", dpi=300)
    plt.close(fig)


def fig5_strategic_roadmap():
    """Figure 5: 12-Month Phased Strategic Implementation Roadmap & Risk Reduction Curve."""
    fig, (ax1, ax2) = plt.subplots(
        2, 1, figsize=(13.5, 7.0),
        gridspec_kw={"height_ratios": [2.7, 1.0], "hspace": 0.34}
    )
    fig.patch.set_facecolor(WHITE)

    # Tasks: (label, start_month, duration_months, phase_color, priority)
    tasks = [
        ("1. BOD 26-04 Tiered KEV & 26-02 EoS Edge Audit", 0.0, 1.0, CRIMSON, "P0"),
        ("2. Immutable Air-Gapped Backups & IR Tabletop", 0.0, 1.0, CRIMSON, "P0"),
        ("3. DMARC/BEC Verification & Shadow-AI/OAuth Purge", 0.2, 1.0, CRIMSON, "P0"),
        ("4. FIDO2 / Passkey Phishing-Resistant MFA Rollout", 1.0, 2.0, ORANGE, "P1"),
        ("5. ITDR & Continuous Access Evaluation (CAE)", 1.2, 2.0, ORANGE, "P1"),
        ("6. NDR on Edge/Core & SOAR 1-10-60 Playbooks", 1.5, 2.5, ORANGE, "P1"),
        ("7. CI/CD Hardening, SLSA Signing & SBOM Gates", 3.0, 3.0, BLUE, "P1"),
        ("8. Zero Trust Microsegmentation & IT/OT DMZ", 3.2, 3.2, BLUE, "P1"),
        ("9. AI Guardrails & OWASP LLM/ATLAS Red-Teaming", 3.5, 3.0, BLUE, "P2"),
        ("10. Cryptographic Bill of Materials (CBOM) Scan", 6.0, 2.5, TEAL, "P2"),
        ("11. Hybrid PQC (ML-KEM / ML-DSA) TLS Pilot", 7.5, 3.0, TEAL, "P2"),
        ("12. Continuous Threat Exposure Mgmt (CTEM) Loop", 8.5, 3.5, TEAL, "P2"),
    ]

    y = np.arange(len(tasks))[::-1]
    # Phase shading bands
    phase_bands = [
        (0, 1, "#FEF2F2", "Phase 1\nImmediate\n(0–30d)"),
        (1, 3, "#FFF7ED", "Phase 2\nFoundational\n(31–90d)"),
        (3, 6, "#EFF6FF", "Phase 3\nArchitectural\n(Mo 4–6)"),
        (6, 12, "#F0FDFA", "Phase 4\nResilience & PQC\n(Mo 7–12)"),
    ]
    for s, e, bg, title in phase_bands:
        ax1.axvspan(s, e, color=bg, alpha=0.85, zorder=0)
        ax1.axvline(e, color=BORDER, linestyle="--", linewidth=0.9, zorder=1)
        ax1.text((s + e) / 2, len(tasks) - 0.15, title, ha="center", va="bottom",
                 fontsize=8.6, fontweight="bold", color=DARK_SLATE)

    for idx, (label, start, dur, col, prio) in enumerate(tasks):
        yi = y[idx]
        ax1.barh(yi, dur, left=start, height=0.58, color=col, edgecolor=NAVY, linewidth=0.6, zorder=3)
        ax1.text(start + dur / 2, yi, prio, ha="center", va="center",
                 fontsize=8.0, fontweight="bold", color=WHITE, zorder=4)

    ax1.set_yticks(y)
    ax1.set_yticklabels([t[0] for t in tasks], fontsize=8.8, fontweight="bold", color=DARK_SLATE)
    ax1.set_xlim(0, 12)
    ax1.set_ylim(-0.7, len(tasks) + 1.45)
    ax1.set_xticks(range(0, 13))
    ax1.set_xticklabels([f"M{m}" for m in range(0, 13)], fontsize=8.8, color=DARK_SLATE)
    ax1.set_title("A. 12-Month Phased Strategic Execution Roadmap (Priority Tiers P0–P2)",
                  fontsize=11.3, fontweight="bold", color=NAVY, loc="left", pad=14)
    style_axes(ax1)

    # Bottom Panel: Projected Enterprise Composite Risk Index Reduction Estimate (144 -> 45 across T1-T8, normalized 100 -> 31)
    months = np.array([0, 1, 3, 6, 9, 12])
    risk_index = np.array([100, 74, 54, 40, 35, 31])
    ax2.plot(months, risk_index, marker="o", linewidth=2.8, markersize=7.5, color=TEAL, markerfacecolor=NAVY, markeredgecolor=WHITE)
    ax2.fill_between(months, risk_index, 0, color=TEAL_LIGHT, alpha=0.35)
    for m, r in zip(months, risk_index):
        lbl = f"{r} (Baseline)" if m == 0 else f"{r} (-{100-r}% est.)"
        ha_align = "left" if m == 0 else ("right" if m == 12 else "center")
        x_pos = m + 0.12 if m == 0 else (m - 0.08 if m == 12 else m)
        y_off = 9.0 if m == 1 else 5.5
        ax2.text(x_pos, r + y_off, lbl, ha=ha_align, va="bottom", fontsize=8.6, fontweight="bold", color=NAVY)

    ax2.set_xlim(0, 12)
    ax2.set_ylim(0, 122)
    ax2.set_xticks(range(0, 13))
    ax2.set_xticklabels([f"Month {m}" for m in range(0, 13)], fontsize=8.6, color=DARK_SLATE)
    ax2.set_ylabel("Projected Risk\nIndex (Base 100)", fontsize=9.0, fontweight="bold", color=DARK_SLATE)
    ax2.set_title("B. Projected Cumulative Risk Exposure Reduction Estimate (-68.8% Est. Over 12 Months)",
                  fontsize=10.8, fontweight="bold", color=NAVY, loc="left", pad=8)
    ax2.yaxis.grid(True, linestyle="--", alpha=0.45, color=BORDER)
    ax2.set_axisbelow(True)
    style_axes(ax2)

    fig.suptitle(
        "Strategic Implementation Roadmap & Projected Risk Reduction Estimate",
        fontsize=13.5, fontweight="bold", color=NAVY, y=0.98
    )
    fig.text(
        0.5, 0.012,
        "Projected analyst estimate: aggregate Inherent Risk (144/200 across T1–T8) modeled to drop to Residual Risk (45/200, -68.8% est.) upon full execution.",
        ha="center", fontsize=8.4, color=MUTED, style="italic"
    )
    plt.subplots_adjust(left=0.29, right=0.97, top=0.89, bottom=0.09)
    fig.savefig(OUT_DIR / "fig5_strategic_roadmap_gantt.png", dpi=300)
    plt.close(fig)


if __name__ == "__main__":
    fig1_initial_access_and_velocity()
    fig2_breach_economics()
    fig3_threat_risk_matrix()
    fig4_nist_csf_defense_architecture()
    fig5_strategic_roadmap()
    print("Generated 5 charts in:", OUT_DIR)
