# excel-ops-guard

面向非标 Excel 业务台账的 **只读数据断言引擎与自动化出包门禁**。用声明式 YAML 规则替代人工核表，解决多表口径打架、WPS/Excel 公式缓存丢失、跨表数据勾稽失败等一线运营高频痛点。

## 核心设计原则

1. **全程只读（Zero-Mutation）**：校验引擎绝不修改任何业务源文件，跑前跑后源表 SHA-256 严格一致。
2. **口径分层（Single Source of Truth）**：业务规则集中声明在 `config/rules.yaml`，代码不硬编码业务阈值；禁止拿业务台账内的“参数字典”作为校验标准（防止用错误尺子量错误数据）。
3. **失败朝安全一侧倒（Fail-Closed Gate）**：退出码 `1` 直接阻断 `pipeline/make_weekly_pack.py` 生成周度报告包；未执行成功的断言显式报告，绝不伪装通过。

## 校验架构与出包门禁

```mermaid
flowchart LR
  A["核心 Excel 台账<br/>(只读加载)"] --> B["loader.py<br/>表头动态定位 + 缓存检测"]
  C["config/rules.yaml<br/>声明式口径唯一源"] --> D["schema / logic / cross / deliverable<br/>6 层断言引擎"]
  B --> D
  D -->|ERROR = 0| E["退出码 0 · 放行周度报告打包"]
  D -->|ERROR > 0| F["退出码 1 · 阻断并输出诊断报告"]
```

## 6 层校验架构

| 模块 | 职责 | 典型拦截项 |
|---|---|---|
| `engine/loader.py` | 表头自动定位与归一化读取 | 不写死行号；自动识别公式无缓存值 |
| `engine/schema_checks.py` | 批次 1：结构与完整性 | `#REF!` / `#N/A` / `#DIV/0!` 全簿扫描、下拉校验断行、外键/唯一性、数值域 |
| `engine/logic_checks.py` | 批次 3：口径重算 | 课时公式重算、二维体验达标重算、横幅与明细对账、15 项健康度巡检 |
| `engine/cross_checks.py` | 批次 5：三方勾稽与环比 | 周度报告 ↔ 体验表 ↔ 排期流水三方对账、连续已结束周期腰斩预警（小样本防误报） |
| `engine/deliverable_checks.py` | 批次 6：交付物与回访雷达 | 归档路径核对、`.meta.json` sidecar 数值反查、T+0/1/3/7 逾期回访告警 |
| `tools/safe_xlsx.py` | 安全保存与条件格式修复 | 修复 `openpyxl` 保存导致的条件格式 `formula` 写空与 `dxf` 样式丢失 |

## 快速开始

```bash
pip install -r requirements.txt

# 检查单个工作簿的条件格式健康度
python3 tools/safe_xlsx.py check <your_workbook.xlsx>

# 查看断言引擎命令行开关
python3 engine/run_checks.py --help
```

## 目录结构

```text
01-excel-ops-guard/
├── config/rules.yaml          # 声明式口径与阈值配置
├── engine/                    # 6 层只读断言引擎
├── pipeline/                  # 带断言门禁的周度报告打包与月报同步脚本
├── tools/safe_xlsx.py         # openpyxl 条件格式安全检查与修复工具
└── requirements.txt
```
