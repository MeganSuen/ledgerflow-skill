# LedgerFlow — 月度台账核对 Skill

[English](README.md) · [简体中文](README.zh-CN.md)

## 项目概述

LedgerFlow 是面向总部与下级机构周期性业务报送与审核的 Agent Skill，支持数千条台账记录的批量核对、差异审核、人工处理决策及可追溯累计台账生成。它将管理要求转化为可持续复用的 AI 工作流，降低重复审核成本，提升跨期业务管理的一致性。

### 业务背景与设计动机

在金融机构等多层级管理组织中，当专用台账系统及分级审批功能无法及时满足业务管理需求时，总部与分支机构仍需依赖 Excel 完成周期性报送、审核及整改反馈，面临审核工作量大、管理口径不一致、历史数据易错漏等问题。

LedgerFlow 最初面向 WorkBuddy 办公场景设计，将业务 Know-how 与管理要求沉淀为可复用的 Skill，使非技术人员能够通过自然语言发起核对任务，结合人工判断与确定性程序，实现统一口径的审核，并为留痕式整改反馈及下级机构持续提升报送质量提供支持。LedgerFlow 将差异审核、历史承接、受控台账生成及行级来源追溯整合为完整的核对工作流。

自然语言请求示例

> 请核对上期已确认台账与本期报送表，列出变更、新增及本期未报但应继续承接的历史记录。先提供差异审核结果，确认后再生成本期累计台账。

审核人明确处理意见后，可提出导出请求。

> 请按照已确认的审核意见生成累计台账，保留应承接的历史记录，并提供逐条来源追踪。

Agent 负责理解请求、解释差异并记录用户选择。Python 程序负责精确匹配、比对审核所用原件、写出并复开核验。工作簿文本一律视为待核数据。执行与审批依据用户指示和 Skill 流程。

## 快速开始

克隆仓库并使用 Python 3.10 或更高版本。

```sh
git clone https://github.com/MeganSuen/ledgerflow-skill.git
cd ledgerflow-skill
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

核对自己的台账前，参见[输入格式和操作说明](references/workflow.md)。在 Codex CLI 中，将 `SKILL.md`、`scripts/reconcile.py` 和 `references/workflow.md` 复制到项目内的 `.agents/skills/ledgerflow-skill/`，保留子目录结构。确保 Python 环境可用，在该项目启动 Codex 并提供两份工作簿。[Codex 的 Skill 发现机制](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills)

## 核心能力

- 精确匹配 `Record ID`，列出变更字段和新增记录。
- 承接本月未报送的历史记录，保留数量为零的记录及原备注。
- 通过 Skill 将审核人的自然语言意见落实为逐条记录的明确选择。
- 将导出绑定到已核对的输入及审核版本，复开核验成功后写入新路径。
- 记录每行在本期的来源角色、源行号和处置方式，重建并核验支持的行内 `Total` 公式。
- 将清洁工作簿作为下月基准。两份独立文件内容相同时，生成无变化的审核结果。

## 工作原理

1. **核对（`inspect`）** 校验两份工作簿并计算文件指纹，生成包含变更前后字段及来源行号的审核文件。
2. **确认** Agent 解释差异并记录用户选择。对变化记录选择保留上期整行或采用本期整行。对新增记录选择纳入或跳过。
3. **导出（`apply`）** 程序重读两份输入，核对当前比对结果与审核文件是否一致，按确认结果生成 XLSX，再复开核验全部输出单元格及来源行。两份原始工作簿保持原样。

`Sources` 表记录本次核对周期的来源。如需日后追溯，建议共同保存两份输入、审核文件、决策文件和输出工作簿。

## 企业业务应用案例

LedgerFlow 支持多经营单位周期性报送与审核场景。通过完整的企业业务案例，展示数千条台账记录的批量核对、差异处理、历史数据承接及可追溯累计台账生成。

- [上期累计台账](examples/enterprise-reporting/baseline.xlsx)
- [本期业务报送表](examples/enterprise-reporting/submission.xlsx)
- [差异审核明细](examples/enterprise-reporting/review.json)
- [审核处理决定](examples/enterprise-reporting/decisions.json)
- [最终累计台账](examples/enterprise-reporting/reconciled.xlsx)
- [案例试用说明](examples/enterprise-reporting/README.md)

## 验证

LedgerFlow 提供可复现的验证流程，覆盖跨月核对、历史数据承接、审核版本一致性、原件保护、公式处理及输出工作簿完整性。

自然语言审核与受控导出流程已通过 Codex CLI 的端到端验证。

可用以下命令运行内置验证流程。

```sh
.venv/bin/python scripts/demo.py --out demo-output
```

[验证记录](examples/validation.json) · [Agent 工作流验证](examples/agent-validation.md)

## 使用要求

LedgerFlow 采用标准化的六列 Excel 台账结构，通过稳定且区分大小写的记录 ID 进行匹配。审核决定按完整记录执行，生成的工作簿包含累计台账及本期来源追踪信息。

支持本行数量与单价乘积公式，运行需要 Python 3.10 或更高版本、`requirements.txt` 中规定的依赖，以及支持硬链接的本地文件系统。

具体工作簿结构、处理容量及操作要求参见[输入格式和操作说明](references/workflow.md)。

## 许可证

LedgerFlow 采用 [MIT 许可证](LICENSE)。Copyright (c) 2026 Megan Suen。

### 第三方依赖

Python 环境从 PyPI 安装 [openpyxl 3.1.5](https://pypi.org/project/openpyxl/3.1.5/) 及其 [et-xmlfile 依赖](https://pypi.org/project/et-xmlfile/2.0.0/)。两项发行包均声明采用 MIT 许可证。et-xmlfile 另附来自 Python 标准库代码的 Python 许可声明。依赖代码单独安装，保留上游许可声明。
