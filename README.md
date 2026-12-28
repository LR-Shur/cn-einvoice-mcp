# cn-einvoice-mcp

纯 Python 标准库实现的 **Model Context Protocol (MCP) JSON-RPC 2.0 `stdio` 服务端**，封装离线中国电子发票解析与审计内核 [`cn-einvoice-kit`](../../../OpenSource_cn-einvoice-kit)，让任意兼容 MCP 的 AI 智能体（**Qwen-Agent / Claude Desktop / Cursor / OpenClaw**）直接离线处理混合 **数电票 XML / 国标 GB/T 33190 OFD / 文本层 PDF** 发票文件夹，完成防重复报销查重、价税勾稽核验、可抵扣进项税分类汇总，并导出带真实 `=SUM()` / `=SUMIF()` 公式的财务台账 Excel。

- **协议层零第三方依赖**：MCP `stdio` 服务端完全基于 Python 3.10+ 标准库实现，避免 `pydantic` / `anyio` / `mcp` SDK 版本冲突。
- **100% 本地离线运行**：发票文件（税号、开票明细、金额）绝不离开本机，大模型仅在本地工具返回的结构化汇总上做汇报与问答。
- **MIT 协议开源**：面向 **魔搭 AI 公开赛 2027（`AI Hackathon Tour 2027` · 个人智能体 / 端侧 AI 赛道）** 及开源社区长期维护。

---

## 提供的 5 个 MCP 工具

| 工具名称 | 核心参数 | 功能说明 |
| :--- | :--- | :--- |
| `parse_invoice_file` | `file_path` | 解析单份 `.xml` / `.ofd` / `.pdf` 电子发票，输出结构化 JSON、税目分类、是否可抵扣专票及单票勾稽状态 |
| `audit_invoice_folder` | `folder_path`, `expected_buyer=""` | 批量扫描目录，自动识别跨格式重复票、SHA-256 改名副本、红字冲销票、价税勾稽异常、抬头不符与非发票干扰文件 |
| `export_reimbursement_excel` | `folder_path`, `output_xlsx`, `expected_buyer=""` | 导出 2-Sheet 审计台账 `.xlsx`（含 `=SUM()` 原始合计、`=SUMIF()` 去重可报销合计、异常行高亮与 20 位文本票号防截断） |
| `detect_duplicate_invoices` | `folder_path` | 专注防重复报销核查：精确列出「原始票 ↔ 重复票」配对清单（跨格式 XML/PDF 重复 + SHA-256 副本）并计算拦截节省金额（元） |
| `summarize_tax_by_category` | `folder_path`, `expected_buyer=""`, `include_duplicates=false` | 按税务 `*分类*` 与销售方双重聚合支出、税额与**增值税专用发票可抵扣进项税额**，供 AI 一键生成月度财税简报 |

同时暴露 2 个只读 MCP Resources：`einvoice://docs/schema`（字段与状态码字典）、`einvoice://docs/workflow`（推荐智能体调用流程）。

---

## 快速安装

要求 Python `>= 3.10`。先安装底层解析包 `cn-einvoice-kit`，再安装本 MCP Server：

```bash
# 1. 安装核心离线解析库
pip install -e ../../OpenSource_cn-einvoice-kit

# 2. 安装 cn-einvoice-mcp
pip install -e .

# 3. 运行端到端真实子进程 stdio 协议测试
pytest -v
```

> 若未全局安装 `cn-einvoice-kit`，服务端也会自动探测同级目录 `OpenSource_cn-einvoice-kit/src` 或环境变量 `CN_EINVOICE_KIT_SRC`。

---

## 客户端接入配置（即拷即用）

仓库内 `configs/` 已提供三大主流客户端的标准配置文件：

- **Qwen-Agent（魔搭 / 通义千问智能体）**：[`configs/qwen_agent_mcp.json`](configs/qwen_agent_mcp.json)
- **Claude Desktop**：[`configs/claude_desktop_config.json`](configs/claude_desktop_config.json)
- **Cursor IDE**：[`configs/cursor_mcp.json`](configs/cursor_mcp.json)

典型配置片段：

```json
{
  "mcpServers": {
    "cn-einvoice": {
      "command": "python",
      "args": ["-m", "cn_einvoice_mcp"],
      "env": {
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

配置完成后，可以直接对你的 AI 助手说：

> 「帮我审计 `D:\2026Q1报销` 目录下的所有发票，购买方抬头必须是示例科技有限公司：先查重看拦下了多少钱，再按费用类别算一下可抵扣专票进项税，最后在桌面导出 `Q1报销汇总.xlsx`。」

---

## 实测样例结果（8 份脱敏合成混合票据）

在 `OpenSource_cn-einvoice-kit/examples/sample_invoices`（含 UTF-8/GBK XML、红字负票、国标 OFD、文本层 PDF、XML+PDF 跨格式重复票、勾稽错账票与非发票合同 PDF）上通过真实 `stdio` 子进程实测：

- `audit_invoice_folder`：扫描 **8 份**，正常通过 **5 份**（含红字冲销 `-¥330.00`），拦截异常 **3 份**（跨格式重复 `1` + 价税勾稽异常 `1` + 非发票合同 `1`），去重可报销合计 **`¥4,500.00`**。
- `detect_duplicate_invoices`：精准定位 `01_shudian_cloud_vat.xml` ↔ `06_duplicate_cloud_vat.pdf` 跨格式重复提交，拦截重复报销 **`¥1,060.00`**。
- `summarize_tax_by_category`：按 5 个标准税目聚合（计算机配套产品 `¥2,825.00`、信息技术服务 `¥730.00`、住宿服务 `¥530.00`、办公用品 `¥256.00`、物流辅助服务 `¥159.00`），自动拆分**专票可抵扣进项税 `¥385.00`** 与普票税额 `¥35.00`。
- `export_reimbursement_excel`：生成双表 `.xlsx`，Sheet 1 实时写入 `=SUM(J2:J9)` 与 `=SUMIF(B2:B9,"<>重复发票",J2:J9)`，20 位票号强制 `@` 文本格式。

---

## 开源协议与桌面端衍生工具

- 本仓库及底层 `cn-einvoice-kit` 均采用 **[MIT License](LICENSE)** 开源（Copyright © 2026 XiaoShu Studio）。
- 如果团队里的非技术财务/行政同事需要免配置 Windows 离线图形界面（拖拽预览、可撤销智能重命名、A4 二合一/四合一省纸拼版打印），可了解基于同一解析内核的桌面端 **BillCraft Studio（票据工坊）**。
