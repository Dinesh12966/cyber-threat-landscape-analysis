# Cyber Threat Landscape Analysis and Strategic Planning (2025–2026)

A comprehensive, empirical cyber threat landscape analysis and 12-month strategic mitigation plan prepared from the perspective of a **Cyber Security Analyst**, synthesizing 2025–2026 global threat telemetry, vulnerability data, quantitative risk assessment (NIST SP 800-30), and an actionable defense roadmap aligned with **NIST CSF 2.0**, **CISA ZTMM v2.0**, **OWASP LLM Top 10 (2025)**, **MITRE ATT&CK / ATLAS**, and **NIST Post-Quantum Cryptography (FIPS 203, 204, 205)**.

## Repository Structure

```text
cyber-threat-landscape-report/
├── Cyber_Threat_Landscape_Analysis_and_Strategic_Plan.docx   # Formatted executive report deliverable
├── README.md
├── charts/                                                   # High-resolution (300 DPI) visual aids
│   ├── fig1_initial_access_trends.png
│   ├── fig2_breach_economics.png
│   ├── fig3_threat_risk_matrix.png
│   ├── fig4_nist_csf_defense_architecture.png
│   └── fig5_strategic_roadmap_gantt.png
└── scripts/
    ├── generate_charts.py                                    # Reproducible Matplotlib chart suite
    ├── build_report.py                                       # Formatted Word (.docx) builder
    └── toc_pages.json                                        # Verified Table of Contents page mapping
```

## Key Highlights & Coverage

- **Seven Deep-Dive Threat Profiles (T1–T7):** Ransomware-as-a-Service (RaaS) & Multi-Extortion; Zero-Day & Perimeter Edge Appliance Exploitation (`CVE-2025-25249`, `CVE-2026-20079`, `CVE-2026-0257`, `CVE-2025-53770`, etc.); Cloud Identity, Session Hijacking & Non-Human Identity (NHI) Abuse; AI-Powered Attacks, Deepfakes & Adversarial LLM Exploitation; Software Supply Chain & CI/CD Poisoning (*Shai-Hulud*, npm/PyPI/IDE vectors); Nation-State APTs & Critical Infrastructure (OT/ICS) Disruption (*Volt Typhoon*, *Salt Typhoon*, *VOLTZITE*); and Post-Quantum *"Harvest Now, Decrypt Later"* (HNDL) Cryptographic Exposure.
- **Quantitative Risk Assessment:** 5×5 Likelihood × Impact scoring framework reducing aggregate composite risk exposure by **68.5%** (from `124/175` inherent to `39/175` target residual) over 12 months.
- **Actionable 4-Phase Strategy:** Decomposed into 12 prioritized workstreams (`P0–P2`) and measurable governance KPIs/KRIs (72-hour edge KEV SLA, <15-minute SOAR containment, FIDO2 passkeys, 3-2-1-1-0 immutable backups, SLSA/SBOM CI/CD gates, OWASP LLM guardrails, and hybrid PQC migration).

## Reproducing Charts and Report

```powershell
python scripts/generate_charts.py
python scripts/build_report.py
```
