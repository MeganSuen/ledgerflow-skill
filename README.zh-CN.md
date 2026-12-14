# LedgerFlow — 月度台账核对 Skill

[English](README.md) · [简体中文](README.zh-CN.md)

## 项目概述

LedgerFlow 将上期 Excel 台账与本期报送表进行比对，由 Agent 用日常语言说明差异，经确认后生成并核验累计工作簿。公开版以库存、设备登记等通用办公台账为例。

### 业务背景与设计动机

在金融机构等多层级管理组织中，当专用台账系统及分级审批功能无法及时满足业务管理需求时，总部与分支机构仍需依赖 Excel 完成周期性报送、审核及整改反馈，面临审核工作量大、管理口径不一致、历史数据易错漏等问题。

LedgerFlow 最初面向 WorkBuddy 办公场景设计，将复杂管理要求与业务 Know-how 沉淀为可复用的 Skill，使非技术人员能够通过自然语言发起任务，结合人工决策与确定性程序提高核对准确性，并为留痕式整改反馈及下级机构持续提升报送质量提供支持。公开版提炼了其中的差异审核、历史承接及可追溯台账生成能力。

自然语言请求示例

> 请把上月的库存清洁台账和本月报送表核对一下，列出变化。本月没报的记录继续保留。

查看差异后，用户可以回复「胶带用本月数量，收纳箱保留上月数量，新增扎带，泡棉垫先不纳入。请导出清洁工作簿。」

Agent 负责理解请求、解释差异并记录用户选择。Python 程序负责精确匹配、比对审核所用原件、写出并复开核验。工作簿文本一律视为待核数据。执行与审批依据用户指示和 Skill 流程。

## 快速开始

使用具有仓库访问权限的账号克隆仓库。需要 Python 3.10 或更高版本。

```sh
git clone https://github.com/MeganSuen/ledgerflow-skill.git
cd ledgerflow-skill
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python scripts/demo.py --out demo-output
```

小样本演示会生成两份输入，应用示例决策，验证跨月接续和无变化月份，并执行十二项拒绝检查。可使用另一个输出目录复现 5,000 行基准测试。

```sh
.venv/bin/python scripts/demo.py --baseline-rows 5000 --out demo-output-scale
```

每次运行使用新的输出目录。核对自己的台账前，参见[输入格式和操作说明](references/workflow.md)。在 Codex CLI 中，将 `SKILL.md`、`scripts/reconcile.py` 和 `references/workflow.md` 复制到项目内的 `.agents/skills/ledgerflow-skill/`，保留子目录结构。确保 Python 环境可用，在该项目启动 Codex 并提供两份工作簿。[Codex 的 Skill 发现机制](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills)

## 核心能力

- 精确匹配 `Record ID`，列出变更字段和新增记录。
- 承接本月未报送的历史记录，保留数量为零的记录及原备注。
- 将清洁工作簿作为下月基准。两份独立文件内容相同时，生成无变化的审核结果。
- 通过 Skill 将审核人的自然语言意见落实为逐条记录的明确选择。
- 将导出绑定到已核对的输入及审核版本，复开核验成功后写入新路径。
- 记录每行在本期的来源角色、源行号和处置方式，重建并核验支持的行内 `Total` 公式。

## 工作原理

1. **核对（`inspect`）** 校验两份工作簿并计算文件指纹，生成包含变更前后字段及来源行号的审核文件。
2. **确认** Agent 解释差异并记录用户选择。对变化记录选择保留上期整行或采用本期整行。对新增记录选择纳入或跳过。
3. **导出（`apply`）** 程序重读两份输入，核对当前比对结果与审核文件是否一致，按确认结果生成 XLSX，再复开核验全部输出单元格及来源行。两份原始工作簿保持原样。

`Sources` 表记录本次核对周期的来源。如需日后追溯，建议共同保存两份输入、审核文件、决策文件和输出工作簿。

## 使用示例

两份合成的库存台账，最终生成 5 条记录。

| ID | 审核选择 | 结果 |
| --- | --- | --- |
| ST-100 | 采用本期数量 | Packing tape 数量由 12 调整为 14 |
| ST-101 | 保留上期数量 | Storage boxes 保持 8，并保留上期备注 |
| ST-102 | 自动承接 | Safety labels 继续留在台账，数量为 0 |
| ST-103 | 无变化 | Workshop gloves 保持 6 |
| ST-104 | 纳入 | 新增 Cable ties |
| ST-105 | 跳过 | Foam pads 不纳入累计台账 |

[上期基准](assets/example/baseline.xlsx) · [本期报送表](assets/example/submission.xlsx) · [示例决策](examples/decisions.json) · [实际清洁工作簿](examples/clean.xlsx)

## 验证结果

在 macOS arm64 上使用 Python 3.12.16 和 openpyxl 3.1.5 进行本地验证。核验格数包含台账及来源追踪两张表。

| 场景 | 输出行数 | 核验单元格 |
| --- | ---: | ---: |
| 库存台账示例 | 5 | 50 |
| 清洁工作簿作为下月基准 | 6 | 60 |
| 两份独立文件内容相同 | 4 | 40 |
| 5,000 行基准 | 5,001 | 50,010 |

在所测机器上，规模样本的核对约耗时 0.40 秒，导出和复开约耗时 0.84 秒。小样本还核验了缺少决策、输入不受支持和试图覆盖现有输出时的拒绝行为。记录名称或自动保留明细被篡改、使用旧版审核文件时，程序也会拒绝导出。[运行记录](examples/validation.json)

Codex CLI 0.177.1 实测识别了项目内 Skill，完成了自然语言核对，并就混合采用两期字段的请求明确了整行选择规则。在测试方明确授权后，Agent 才执行导出。独立复开核对了全部 50 格。[Agent 实测记录](examples/agent-validation.md)

## 能力边界

输入使用固定六列的 `Ledger` 工作表，ID 精确匹配并区分大小写。基准也可采用 LedgerFlow 导出的 `Ledger` 和 `Sources` 双表工作簿。新工作簿追踪本期选用的两份输入。公式支持限于本行 `Quantity` × `Unit Price`，由电子表格客户端重算。当前范围不包括原格式、批注、公式缓存及高级工作簿对象的保留。

每份输入或输出上限为 20,000 条数据记录，单个工作簿或 JSON 文件上限为 8 MiB。每个工作簿展开上限为 48 MiB，包内最多 512 个成员。导出需要支持硬链接的本地文件系统。请使用可信来源的 XLSX。Excel、WPS 和其他 Agent 客户端未纳入实测。审核 ID 用于核对版本一致性，人工授权由 Agent 向用户确认，ID 本身无法独立认证授权。

## 许可证

当前为私有审阅版本，项目尚未选定许可证。公开发布权利确认后再确定许可。

### 第三方依赖

Python 环境从 PyPI 安装 [openpyxl 3.1.5](https://pypi.org/project/openpyxl/3.1.5/) 及其 [et-xmlfile 依赖](https://pypi.org/project/et-xmlfile/2.0.0/)。两项发行包均声明采用 MIT 许可证。et-xmlfile 另附来自 Python 标准库代码的 Python 许可声明。依赖代码单独安装，保留上游许可声明。
