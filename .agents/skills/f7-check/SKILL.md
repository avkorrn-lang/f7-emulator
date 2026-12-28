---
name: f7-check
description: Independently verify the Form 7 oncology generator's Excel reports against original current and annual forms. Check identities, calculations, formulas, totals, rounding, coverage and approved manual rows. Use only in the f7-emulator project for report acceptance, verification requests or changes affecting report calculation or mapping.
---

# Проверка Ф7 — независимая приёмка

Treat inputs and supplied reports as read-only. A correct transfer is not proof the source data or business definition is correct.

1. Identify the exact report set, periods, editions, agreed definitions, source identities, aggregation rules, and any manually maintained rows. Record file hashes. Match on semantic identifiers, not count or filename alone. If missing/ambiguous, report it; never silently assign a zero or borrow another period.
2. Calculate expected values directly from the provided source cells using an independent workbook reader and approved mappings. Do not use the generator's calculation functions, generated intermediate data, or its self-test as the reference. Verify input columns/row labels and check duplicate or missing sources. Distinguish sum of components from overlapping aggregates.
3. Use [the manifest reference](references/manifest.md) and `scripts/check_excel.py` to compare expected cells, actual cell values, and optional formula contracts. Make a separate manifest per report or dataset as appropriate. Recalculate formulas on copies in an isolated spreadsheet engine (no macros, external network or link updates); pass those copies explicitly. A missing formula cache is unverified, never zero. Check unlisted populated numeric/formula cells as well as expected ones. Preserve the actual vs expected location and reason for differences.
4. For the previously accepted F7 oncology report layout ONLY, see [F7 repeat acceptance](references/f7.md). Its adapter encodes the known independent mappings. Confirm the form editions and report structure before running; adapt and retest for changed forms or layouts. For a changed F7 layout, use the general manifest to build verified mappings for the new edition, then test them before claiming acceptance.
5. Report counts by workbook and sheet: checked, matched, differences, missing/unverified, approved exclusions, unlisted cells, formula checks. Separate arithmetic correctness, source integrity, business definitions, and manual inputs. Say precisely what was not verified. If no authoritative independent expectations, do not claim validation. Highlight substantive discrepancies with the cell, source, expected vs actual, and explanation; do not edit originals or reports unless separately requested.

Keep project-specific manifests and scripts with the project only when authorized; never include real medical or other sensitive source data, credentials, generated data dumps, or private file paths in reusable skills. Use synthetic fixtures to test new mappings. Stop when verification coverage is accounted for; don't repeat the entire audit to solve one changed cell.
