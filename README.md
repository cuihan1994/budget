# Budget Skill

用于编制国网风格科研项目预算表、逐项测算说明和 Word 版预算编制依据的 Codex Skill。

## 功能

- 按直接费、间接费、外委支出费和税金组织预算科目
- 支持含税总额及“税金为不含税金额的指定比例”计算
- 为每项费用生成数量、单价、工作量等测算依据
- 生成中文宋体、英文和数字 Times New Roman、黑色文字的 DOCX
- 内置人工费、间接费、外委支出等合规校核规则

## 使用

将本仓库作为 Skill 安装后，在 Codex 中调用：

```text
使用 $budget 编制一个总经费 100 万元的电力系统稳定分析项目预算，
税金按不含税金额的 3% 计算，不列支设备使用费和场地使用费，生成 Word。
```

通用文档生成脚本位于 `scripts/build_budget_docx.py`，预算规则摘要位于
`references/state-grid-budget.md`。
