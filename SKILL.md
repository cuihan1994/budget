---
name: budget
description: Generate State Grid-style science and technology project budget tables, measurement notes, and DOCX budget basis documents. Use when the user asks to prepare a project budget, 国网预算编制, budget allocation, 科目列支, 总经费分解, tax-inclusive/non-tax calculation, or a Word budget table with compliant measurement basis.
---

# Budget

Use this skill to prepare a compliant project budget table and budget basis notes for research projects, especially State Grid-style science and technology budgets.

## Core Workflow

1. Determine the total budget, unit, tax basis, project type, and any excluded categories.
   - Confirm whether the total is tax-inclusive.
   - If tax is "3% of tax-exclusive amount", compute: `tax_exclusive = total / 1.03`, `tax = tax_exclusive * 0.03`.
   - Respect explicit exclusions such as "no equipment use fee" or "no site use fee".
2. Read `references/state-grid-budget.md` when applying compliance constraints or explaining the basis.
3. Allocate the budget by the required subject hierarchy.
4. Provide a measurement note for every nonzero amount and every intentionally zero amount.
5. Check key constraints:
   - Labor cost limits by project type.
   - Indirect cost cap.
   - Outsourced research cap and no outsourcing of core research.
   - Meeting/travel/international exchange threshold.
   - Expert consultation cap.
6. If the user asks for Word output, run `scripts/build_budget_docx.py`.

## Recommended Allocation Pattern

For an intellectual-output research project such as power system stability analysis, use a labor-heavy but compliant structure:

- Labor cost: normally below 65% of total budget.
- Equipment use and site use: set to zero when the user says not to list them.
- Business expense: use materials, references/printing/IP, and meeting/travel.
- Indirect cost: keep below the applicable cap.
- Outsourcing: only for non-core support such as data cleaning, auxiliary comparison, third-party test verification.
- Tax: compute from the user's stated tax basis, not from a guessed rate.

## Script Usage

Generate a DOCX with the default scenario used in this skill:

```powershell
python scripts/build_budget_docx.py `
  --output outputs\budget.docx `
  --project-name "电力系统稳定分析项目" `
  --total 100 `
  --tax-rate 0.03 `
  --tax-exclusive-basis `
  --no-equipment `
  --no-site
```

The script creates a Word document containing:

- Project budget table.
- Measurement explanation for each number.
- Budget basis paragraphs.
- Compliance check table.

## Required Subject Hierarchy

Always preserve the user's subject hierarchy when they provide one:

```text
（一）直接费
1.人工费
（1）专职研究人员人工费
（2）劳务外包人员人工费
（3）临时性研究人员人工费
2.设备使用费
（1）仪器设备使用费
（2）软件使用费
3.业务费
（1）材料费
（2）资料、印刷及知识产权费
（3）会议、差旅及国际合作交流费
4.场地使用费
（1）场地物业费
（2）场地使用租金
5.专家咨询费
（二）间接费
（三）外委支出费
1.外委研究支出费
2.仪器设备租赁费
3.外协测试试验与加工费
（四）税金
合 计
```

## Output Rules

- Use units consistently. If the user says "100万元", use 万元.
- For each line item, explain the arithmetic source of the number.
- For zero items, say "不列支" and why if useful.
- Do not exceed the total.
- Do not leave unexplained balancing amounts.
- If generating a DOCX, use black text, Chinese font 宋体, and Times New Roman for ASCII/digits unless the user asks otherwise.
