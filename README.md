# Xoultech CBT Builder

Offline Python toolkit that validates `.docx` exam files against Template v3 and compiles approved exams into encrypted, standalone HTML CBT packages, emergency printable papers, score-image verification tools, and Excel result sheets[cite: 1, 2, 3].

## Files in This Repository

- `xoultech_core.py` — Shared parsing, template validation, Word equation (OMML to MathML) conversion, image handling, and printable paper/answer-key generation[cite: 3].
- `xoultech_checker.py` — Offline teacher checker that validates `.docx` question files and writes reports to `XOULTECH_CHECKS/` without holding passwords or building exams[cite: 2, 3].
- `xoultech_builder.py` — Builder and grading utility with an interactive menu (`1` Build exams, `2` Verify a score image, `3` Check question files, `4` Collect score images into Excel) and CLI flags[cite: 1].

## Requirements & Setup

Install the required Python packages once:

```bash
python -m pip install python-docx cryptography pillow openpyxl
