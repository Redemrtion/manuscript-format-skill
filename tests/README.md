# End-to-End Test Suite (`tests/`)

`run_all_tests.py` is a 100% self-contained, reproducible test suite covering all **5 real-world user scenarios**:

1. **Category 1 — From-Scratch Generation (ZH & EN)**: Generates standardized Chinese (`01a`) and English (`01b`) papers/reports from JSON specs with equations, 300 DPI grayscale figures, `0.55 cm` three-line tables, symbol tables, and dynamic cross-references.
2. **Category 2 — Messy Draft Rescue (ZH & EN)**: Generates realistic flashy/broken Chinese (`02a`) and English (`02b`) Word drafts, proves `verify_docx.py` catches 14–15 formatting violations, extracts structured data, and rebuilds spotless `0 issues` standard reports.
3. **Category 3 — Chinese → English**: Tests both automated format conversion (`03a`, `convert_zh_en.py --to en`) and full English-translated submission formatting (`03b`).
4. **Category 4 — English → Chinese**: Tests both automated format conversion (`04a`, `convert_zh_en.py --to zh`) and full Chinese-translated report formatting (`04b`).
5. **Category 5 — All 9 Opt-In Optional Thesis Modules (`05`)**: Tests `cover_zh`, `cover_en`, `declaration`, `include_toc`, `list_of_figures`, `list_of_tables`, `appendices`, `acknowledge`, and `achievements` together in one anonymized thesis document.

## Run

```bash
# Full run (Windows with WPS/Word COM: refreshes all TOC/TOF/TOT/SEQ/REF fields + PDF layout checks)
python tests/run_all_tests.py

# Cross-platform XML-only run (Linux / macOS / CI without WPS/Word)
python tests/run_all_tests.py --skip-wps
```

Outputs are written to `tests/output/` (gitignored).
