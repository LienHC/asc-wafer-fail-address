# Fail Type Summary

Import and Analyze and Refresh Maps rebuild the `Fail Type Summary` worksheet. When rebuilding an older workbook, the report adopts the new name and removes the standalone Scan summary sheet.

One summary table lists Scan, March, and other available Patterns as separate rows. Each row shows the Pattern name, the first six LOT characters, and the two-digit Wafer number. Each WT group shows its DC Pass Chips count followed by W, R, RW, and X percentages.

The numerator is the number of distinct Chips with a positive count in the corresponding displayed four-quadrant Map category for the same WT and Pattern. A Chip counts once per category regardless of its captured Address count. A Chip can appear in several categories, so the percentages can total more than 100%.

The denominator counts distinct X/Y coordinates with a CATLST or FBC record for the same WT, excluding chips classified as C10, C11, C14, C15, C16, C17, or C20 in that WT. An FBC record can establish eligibility when a chip has no CATLST for that WT. All patterns use that WT’s count. Numerators are counted from the same eligible chips.

The summary displays percentages to two decimal places. Missing WT/Pattern panels and percentages with a zero denominator display a dash.

Each available WT/Pattern panel has a detail table and chart below the summary. The first four rows count W, R, RW and X independently. The next 15 rows count exact combinations, including zero-count combinations. For example, W + R requires positive W and R counts and zero positive RW and X counts. A Chip with all four Fail modes contributes once to each independent row and once to the W + R + RW + X combination.

Fail Count is a Chip count. DC Pass Chips is the denominator for the detail’s WT. The chart plots the counts and displays the denominator in its title. The detail table includes the share for each row. The 15 exact combination counts plus No recorded Fail (Chips) sum to DC Pass Chips. The latter row can include Chips without usable panel data.

Importing Address or FBC separately clears the summary, detail tables and charts until the full analysis is refreshed.

The report reads the generated Wafer Maps cell index. It uses the same Hard Fail, previous WT and previous Pattern eligibility already reflected in those Maps.

All table cells use Calibri 11, horizontal and vertical center alignment. Worksheet gridlines are hidden. W is yellow, R white, RW orange, and X grey.

Native validation is in current/tools/test_native_wr_performance.ps1. It covers worksheet migration, one table with two Patterns and three WTs, different DC Pass counts for the three WTs, WT-local CATLST and FBC eligibility, repeated rows for the same Chip, zero counts, multi-category Chips, all 15 combinations, chart data, missing panels, 3-to-1 WT reruns, division by zero and stale report invalidation.
