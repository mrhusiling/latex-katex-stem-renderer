[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# LaTeX / KaTeX / mhchem 令牌隔离归一化与 Unicode 转写引擎

[![CI](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml)
[![Live Portfolio](https://img.shields.io/badge/在线作品集-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

> **修复 `U+1D400–U+1D7FF` 数学字母豆腐块乱码，通过令牌隔离（Token Isolation）防止 HTML 转义破坏 `$a < b$` 不等式，支持几何符号与 `mhchem` 化学式渲染并输出 Excel 可读纯文本。**

---

## 执行过程演示与成品预览

![Live Execution Demo](assets/demo.gif)

### 处理前后对比（Before 原始输入 → After 成品交付）

![Before and After Preview](assets/preview.png)

> **隐私脱敏说明**：演示图、日志与测试样本中的实体名、邮箱、域名及单号均已按规范使用 `**` 脱敏处理，仓库仅保留通用核心技术实现，不含任何硬编码密钥或真实业务端点。

---

## 适用客户与解决的业务痛点

| 目标客户群体 | 人工痛点 | 自动化收益 |
| :--- | :--- | :--- |
| **在线教育与题库平台** | PDF/大模型输出的 `𝒙²`（`U+1D465` 等数学符号区）在手机或排版引擎显示成豆腐块乱码 | 精准映射修复全部数学字母变体为标准 ASCII 与合法上标 |
| **Web 与混合端开发工程师** | HTML 安全转义会把 `$a < b$` 变成 `&lt;` 导致 KaTeX 解析报错 | 四阶段 Token 隔离机制：先抽取公式占位，再转义外部 Markdown 与表格，最后无损还原 |
| **教研运营与报表人员** | 原始 `\frac{-b}{2a}` 和 `\ce{H2O}` 放入 Excel 表格中非技术人员看不懂 | 提供 `latex_to_clean_unicode` 将常见分式、根号、化学式自动转为可读 Unicode |

---

## 核心功能与处理流程

```mermaid
flowchart LR
    A["Messy OCR / LLM Math + mhchem Text"] --> B["Unicode Math-Alphanumeric Tofu Repair"]
    B --> C["Token Isolation ($$, $, \ce, IPA)"]
    C --> D["Safe Markdown + HTML Escape Outside Tokens"]
    D --> E["Browser KaTeX Preview + Plain-Unicode .xlsx"]
```

- **数学字母豆腐块全区修复**：覆盖粗体、斜体、无衬线、等宽数学字母与数字全区间。
- **四阶段 AST 风格令牌隔离**：无损保护行内/块级公式、化学式 `\ce{}` 及音标 `/.../`。
- **几何与单位自动升格**：将外文/文本中的 `△ABC`、`∠A`、`⊥`、`∥`、`25°` 自动转成合法 KaTeX。
- **Web 预览 + Excel 双输出**：附带 `demo/index.html` 交互调试页与批量 `.xlsx` 导出脚本。

---

## 核心代码片段

```python
s = re.sub(r"(\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\])", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\$[^$\n]+?\$|\\\([\s\S]*?\\\))", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\\ce\{((?:[^{}]|\{[^{}]*\})*)\})", lambda m: save_token(f"${m.group(0)}$"), s)
# Escape outside Markdown prose/tables, then detokenize untouched math payloads
```

---

## 快速运行与自动化测试

```bash
pip install -r requirements.txt
python stem_normalizer.py --output-dir out
# 运行单元测试：
python -m unittest discover -s tests -v
```

---

## 需要定制自动化脚本？

欢迎通过 [mrhusiling.github.io](https://mrhusiling.github.io#estimator) 或发送邮件至 `mr.husiling@gmail.com` 提交 1–2 份样例（可脱敏），下单前先为您提供 **20 行免费预览结果**。
