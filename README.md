# 论文生成智能体 · Thesis Agent

面向院校的 AI 论文生成系统：**四阶段编排 + 真实文献校验 + OOXML 格式审计**。已付费交付外部客户并在线运行。

> 在线体验：<https://ai.yingyacy.top/thesis.html>

---

## 它解决什么问题

人工写一篇 1 万字毕业论文通常 2-3 天；AI 一键出文虽然快，但有两个绕不过的坎：

1. **文献是编的** —— 模型会自信地输出不存在的引用
2. **格式对不上学校规范** —— 字体、行距、缩进、分节、页眉页脚，人工逐页核对容易漏

这个系统的取舍是：**生成可以慢 2-3 分钟（SSE 分阶段给进度），但引用必须真实、格式必须能被机器校验**。

---

## 架构

```mermaid
flowchart TD
    U[浏览器 thesis.html] -->|POST /generate<br/>SSE 分阶段进度| S[Express 服务 :3100]
    S --> P1[Phase 1 大纲生成]
    P1 --> P15[Phase 1.5 CrossRef 文献检索<br/>年限过滤 + 标题回退匹配]
    P15 --> P2[Phase 2 分章正文<br/>并行生成]
    P2 --> P3[Phase 3 图表数据提取<br/>按 图表:X-X 标记]
    P3 --> P4[Phase 4 合并<br/>标记去重 / 冲突消解]
    P4 --> GEN[report/thesis_gen.py<br/>python-docx 渲染 DOCX]
    GEN --> AUD[report/docx_format_audit.py<br/>1,828 行 OOXML 格式审计]
    AUD --> OUT[输出 .docx]
```

---

## 关键技术点

### 1. 四阶段编排与结构化契约

大纲 → 分章（并行）→ 图表数据提取 → 合并，阶段之间不靠自然语言交接，而是用 `[图表:X-X]` 的**标记契约**传递结构化数据。合并前对标记去重；同一编号的图和表指向同一组数据时**保留表格、丢弃重复图**（冲突消解规则），避免成文里出现"图 3-1 与表 3-1 数据打架"。

### 2. 引用真实性：不用模型记忆

文献不走模型参数记忆，改调 **CrossRef API**：
- 按发表年限过滤（只取近两年）
- 标题模糊命中失败时**回退到标题匹配**
- 只接受 API 真实返回的元数据

### 3. 输出兜底六层 + 阈值重试

`提示词正反例 → 编号去重 → 输出纠错 → 超长截断 → 异常降级 → 事后校验`

正文不足 **10,000 字**自动触发重试（上限 3 次）；生成过程用 **SSE** 分阶段推流，前端能看到当前进行到哪一阶段。

### 4. DOCX 格式审计器（1,828 行，`report/docx_format_audit.py`）

不依赖 `python-docx` 的有限接口，**直接解析 OOXML**：字体、字号、行距、缩进、分节、页眉页脚、表格与图片属性，与院校排版规范逐项比对，输出差异清单（Markdown / JSON 两种格式）。

```bash
python3 report/docx_format_audit.py 论文.docx --markdown 差异报告.md
```

### 5. 长文本截断定位（真实排障案例）

线上出现"正文写到 1 万字就断"。做对照实验：**同体积 ASCII 25K 通过、中文 27K 被截** → 锁定编码层。

根因：nginx `proxy_buffers` 的内存页是 4K/8K，而 UTF-8 中文每字 3 字节；超缓冲区内容转写临时文件时**静默截断**。
修复：`proxy_buffering off;`（见 `nginx.conf`）。

---

## 技术栈

| 层 | 选型 |
|---|---|
| 服务 | Node.js ESM + Express + multer + SSE |
| 文档 | Python + python-docx + lxml（OOXML）+ matplotlib |
| 模型 | DeepSeek（`api.deepseek.com/v1`，兼容 OpenAI 协议） |
| 文献 | CrossRef REST API |
| 部署 | Nginx 反代 + 子路径挂载 |

---

## 目录结构

```
.
├── server.js                  # Express 服务：四阶段编排 + SSE  + 生成/修改接口
├── demo/                      # 提示词与配置样例
│   ├── config.json            # 论文配置（脱敏空模板）
│   ├── outline_prompt.txt
│   ├── chapter_prose_prompt.txt
│   ├── figure_extract_prompt.txt
│   ├── generate_prompt.txt
│   └── thesis_prompt.txt
├── report/                    # Python 侧：渲染与校验
│   ├── thesis_gen.py          # 配置 → DOCX
│   ├── docx_format_audit.py   # OOXML 格式审计器（1,828 行）
│   ├── fill_booklet.py / add_booklet.py   # 论文册填充
│   ├── fill_review_form.py    # 评审表填充
│   ├── format_report.py       # 格式报告生成
│   └── extract_text.py
├── docs/
│   ├── 论文格式规范.md         # 从学校模板提取的规范（审计器比对基准）
│   └── 使用说明.md
└── nginx.conf
```

---

## 快速开始

```bash
# 1) Node 侧
npm install
export AI_KEY=sk-xxx          # DeepSeek API Key
node server.js                # 监听 :3100

# 2) Python 侧（渲染与审计）
pip install -r requirements.txt

# 3) 单跑格式审计
python3 report/docx_format_audit.py 你的论文.docx -m out.md
```

---

## 说明

- 本项目为**付费交付**项目，仓库内已做脱敏：不含客户论文正文、不含学生个人信息、不含 API Key。
- `docs/论文格式规范.md` 中的排版参数来自院校模板，属于格式规范本身，不含个人信息。
- 论文内容由 AI 生成，系统只保证**引用可溯源**与**格式合规**，不保证学术观点正确——最终需人工复核。
