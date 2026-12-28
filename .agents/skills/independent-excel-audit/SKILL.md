---
name: independent-excel-audit
description: Independently recalculate and reconcile generated Excel XLS/XLSX reports against supplied source workbooks and approved definitions; verify formulas, totals, rounding, coverage, and produce an acceptance protocol. Use for audit/acceptance, not ordinary formatting or ad-hoc spreadsheet analysis.
---

# Independent Excel acceptance

Treat inputs and supplied reports as read-only. A correct transfer is not proof the source data or business definition is correct.

1. Identify the exact report set, periods, editions, agreed definitions, source identities, aggregation rules, and any manually maintained rows. Record file hashes. Match on semantic identifiers, not count or filename alone. If missing/ambiguous, report it; never silently assign a zero or borrow another period.
2. Calculate expected values directly from the provided source cells using an independent workbook reader and approved mappings. Do not use the generator's calculation functions, generated intermediate data, or its self-test as the reference. Verify input columns/row labels and check duplicate or missing sources. Distinguish sum of components from overlapping aggregates.
3. Use [the manifest reference](references/manifest.md) and `scripts/check_excel.py` to compare expected cells, actual cell values, and optional formula contracts. Make a separate manifest per report or dataset as appropriate. Recalculate formulas on copies in an isolated spreadsheet engine (no macros, external network or link updates); pass those copies explicitly. A missing formula cache is unverified, never zero. Check unlisted populated numeric/formula cells as well as expected ones. Preserve the actual vs expected location and reason for differences.
4. For the previously accepted F7 oncology report layout ONLY, see [F7 repeat acceptance](references/f7.md). Its adapter encodes the known independent mappings. Confirm the form editions and report structure before running; adapt and retest for changed forms or layouts. Other projects use the general manifest instead.
5. Report counts by workbook and sheet: checked, matched, differences, missing/unverified, approved exclusions, unlisted cells, formula checks. Separate arithmetic correctness, source integrity, business definitions, and manual inputs. Say precisely what was not verified. If no authoritative independent expectations, do not claim validation. Highlight substantive discrepancies with the cell, source, expected vs actual, and explanation; do not edit originals or reports unless separately requested.

Keep project-specific manifests and scripts with the project only when authorized; never include real medical or other sensitive source data, credentials, generated data dumps, or private file paths in reusable skills. Use synthetic fixtures to test new mappings. Stop when verification coverage is accounted for; don't repeat the entire audit to solve one changed cell.
