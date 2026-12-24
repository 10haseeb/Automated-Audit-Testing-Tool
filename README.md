# Automated Audit Testing & Working Papers

A fictional Ontario wholesaler with $4.89 million in annual sales. Python reconciles the ASPE financial statements, screens transactions and selects sales for follow-up. Excel shows the audit plan, evidence requests and open findings.

**Start with Dashboard.png**, then open **Audit Report.xlsx**. Seven potential exceptions require investigation. No supporting documents have been vouched and no opinion is expressed.

## Reproduce the review

1. Close the report, dashboard and input workbook. Double-click **Run Audit.cmd** on the configured Windows computer.
2. Review the five report tabs. The inputs remain unchanged. For a new scenario, edit the blue planning cells in Inputs.xlsx, recalculate in Excel and save before rerunning.

**Sampling** separates high-value and cut-off risks from a seeded random draw. The report explains coverage and why only established sample errors may be projected to the residual population.

**Implementation** lives in engine. The launcher uses Python, openpyxl, Pillow, Node.js and @oai/artifact-tool from the installed runtime. Run `python -B -m unittest discover -s engine` for regression checks. The private folder is outside the workflow. Exclude it from portfolio distribution.
