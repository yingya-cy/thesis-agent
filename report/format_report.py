"""Reformat competition report docx with hierarchical numbering and paragraph indent."""
import glob, os
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn

# Find the file
files = glob.glob(r'C:\Users\MR\Desktop\*作品报告*.docx')
# Filter out temp files (~$ prefix)
files = [f for f in files if not os.path.basename(f).startswith('~$')]
if not files:
    print("ERROR: File not found")
    exit(1)
path = files[0]
print(f"Found: {os.path.basename(path)}")

doc = Document(path)

# Clear all paragraphs and tables
for p in doc.paragraphs:
    p._element.getparent().remove(p._element)
for t in doc.tables:
    t._element.getparent().remove(t._element)

# ── Helper functions ──
def add_cover_line(doc, text, size=22, bold=True, space_before=0, center=True):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    return p

def add_chapter(doc, text):
    """Chapter: 一、作品概述"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    run.font.size = Pt(16)
    run.font.bold = True

def add_section(doc, text):
    """Section: 1.1 xxx"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    run.font.size = Pt(14)
    run.font.bold = True

def add_subsection(doc, text):
    """Sub-section: 1.1.1 xxx"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.size = Pt(12)
    run.font.bold = True

def add_body(doc, text):
    """Body paragraph with 2-char indent"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74)
    pf.space_before = Pt(0)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.5
    run = p.add_run(text)
    run.font.size = Pt(12)

def add_table_caption(doc, text):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.bold = True

def make_table(doc, headers, rows, font_size=10):
    """Create a formatted table"""
    ncols = len(headers)
    table = doc.add_table(rows=len(rows)+1, cols=ncols, style='Table Grid')
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        run.font.bold = True
        run.font.size = Pt(font_size)
    for i, row_data in enumerate(rows):
        for j, val in enumerate(row_data):
            cell = table.rows[i+1].cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(font_size)
    return table

# ═══════════════════ COVER ═══════════════════
add_cover_line(doc, '2026 年科技活动周', size=22, space_before=72)
add_cover_line(doc, '"智创未来·AI 赋能校园"', size=22, space_before=36)
add_cover_line(doc, '智能体应用开发大赛', size=22)
add_cover_line(doc, '作品报告', size=26, space_before=72)
add_cover_line(doc, '作品名称：校园智联——多智能体协同的智慧校园服务平台', size=14, bold=False, space_before=48)
add_cover_line(doc, '参赛选手：', size=14, bold=False, space_before=12)
add_cover_line(doc, '指导教师：', size=14, bold=False, space_before=12)
add_cover_line(doc, '提交日期：', size=14, bold=False, space_before=12)

doc.add_page_break()

# ═══════════════════ TOC ═══════════════════
add_chapter(doc, '目  录')
toc = [
    ('一、作品概述', 0),
    ('1.1  背景分析', 1),
    ('1.2  相关工作', 1),
    ('1.3  特色描述', 1),
    ('1.4  应用前景分析', 1),
    ('二、作品设计与实现', 0),
    ('2.1  系统架构', 1),
    ('2.2  所用大模型与智能体框架', 1),
    ('2.3  核心功能模块', 1),
    ('2.4  智能体创意与交互设计', 1),
    ('2.5  智能体编排与实现思路', 1),
    ('2.6  技术路线与实现原理', 1),
    ('2.6.1  课表识别', 2),
    ('2.6.2  知识库管线', 2),
    ('2.6.3  心理陪伴流', 2),
    ('三、作品测试与分析', 0),
    ('3.1  测试方案', 1),
    ('3.2  测试环境', 1),
    ('3.3  测试设备', 1),
    ('3.4  测试数据', 1),
    ('3.5  测试结果与分析', 1),
    ('3.6  知识库质量', 1),
    ('3.7  自动化测试', 1),
    ('四、创新性说明', 0),
    ('4.1  原创性声明', 1),
    ('4.2  核心创新', 1),
    ('4.3  合规性声明', 1),
    ('五、总结', 0),
    ('六、参考文献', 0),
]
for item, level in toc:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.6
    prefix = '    ' * level
    run = p.add_run(prefix + item)
    run.font.size = Pt(12)

doc.add_page_break()

# ═══════════════════ 一、作品概述 ═══════════════════
add_chapter(doc, '一、作品概述')

add_section(doc, '1.1  背景分析')
add_body(doc, '高校学生部门日常有两件重复性最高的体力活：排班和办比赛。几十个人来自不同年级专业，课表全靠截图发群，人工找共同空闲至少折腾半天。一场三十个作品的比赛，从评分表录入、评委打分到统计排名，纸质表格和 Excel 来回切换至少一整天。这些事每个学生组织都在做，但始终没有趁手的工具。')
add_body(doc, '更大的问题是，学校信息分散在数十个公众号和官网栏目中，"图书馆几点开""怎么申请助学贷款"这类问题，没有人会为了一个答案翻遍所有来源。学生在规划执行中遇到压力和迷茫，心理服务完全被动等待——服务不会在数据里找人。')

add_section(doc, '1.2  相关工作')
add_body(doc, '当前校园数字化主要朝两个方向：企业级教务系统（正方、强智等）功能全面但学生端笨重，不提供 AI 能力；通用 AI 聊天工具（ChatGPT、Kimi 等）能回答问题但不了解具体校园信息。两者之间存在空白——缺少一个既懂学校运营、又能服务个体成长的 AI 智能体。')

add_section(doc, '1.3  特色描述')
add_body(doc, '本作品从部门管理需求出发，逐步生长出三条智能线：')
add_body(doc, '（1）活动管理线：AI OCR 课表识别→空闲统计→反课表导出 + AI 解析评分模板→评委在线打分→自动统分。')
add_body(doc, '（2）学习规划线：从课表数据发现个体差异→AI 为每人定制个性化周计划。')
add_body(doc, '（3）心理关怀线："小暖"智能体 + 723 篇校园知识库 + 用户画像数据飞轮 + 联网搜索，既能倾听也能精准回答校园问题。')
add_body(doc, '三条线不是功能拼凑——帮部门排班办赛→课表数据催生个体规划→规划中自然遇到心理和校园问题→催生小暖，一个真实需求引出下一个。')

add_section(doc, '1.4  应用前景分析')
add_body(doc, '系统可部署于校园部门级场景：学生会和团委用课表中心和评分系统协调活动和比赛，心理中心用小暖提供 7×24 陪伴。知识库覆盖 44 个公众号和 11 个官网栏目，支持 Dify/Flask 双后端按需部署。评分模块已跑过 20+ 评委、30+ 作品的真实比赛，系统线上稳定运行。')

# ═══════════════════ 二、作品设计与实现 ═══════════════════
add_chapter(doc, '二、作品设计与实现')

add_section(doc, '2.1  系统架构')
add_body(doc, '前端采用 React 19 + TypeScript（Vite 构建，Zustand 状态管理，Tailwind CSS 4 + motion 动画）。Express.js API 网关统一处理 JWT 认证、限流、路由分发。AI 服务层含 Dify 智能体编排平台和自建 Flask 微服务，MySQL 8.0 存储业务数据，阿里云 OSS 存储文件。三者通过 Docker Compose 编排，Nginx 反向代理，部署于阿里云 ECS。')

add_section(doc, '2.2  所用大模型与智能体框架')
add_body(doc, '统一使用 DeepSeek V4（火山引擎 ARK API）处理自然语言任务，豆包 Seed 2.0 Pro 作为视觉模型备选。智能体框架采用双模式架构：')
add_body(doc, '（1）Dify 模式：可视化工作流 + 自建 kb-search 容器（bge-m3 Embedding + Rerank 精排）+ Tavily 联网 + 对话记忆 + 画像注入。')
add_body(doc, '（2）Flask 独立模式：内建 bge-m3 向量检索 + bge-reranker-v2-m3 Rerank 精排 + Tavily 联网 + 自然语言摘要，零 Docker 零外部依赖。')
add_body(doc, '双模式通过 AI_COUNSEL_BACKEND 环境变量一键切换，适配不同部署环境。')

add_section(doc, '2.3  核心功能模块')
add_body(doc, '（1）课表 OCR 模块：批量识别课表图片，自动统计空余时段，支持反课表导出。采用 Prompt 工程 + 视觉 LLM，图片自动分类（标准/超宽），PDF 分竖型/横型处理，动态超时（300-600s），核心 OCR 策略为"强制竖着识别"防错位。')
add_body(doc, '（2）日程规划模块：基于课表 JSON + 年级专业 + 目标，通过 LLM 多步推理生成个性化 AI 周计划，含每日具体任务。')
add_body(doc, '（3）活动评分模块：LLM 解析评分模板→评委在线打分→自动统分。评分不调 AI——规则透明不需黑箱，启用手动去最高最低分机制，已处理 600+ 条真实评分数据。')
add_body(doc, '（4）心理陪伴模块：基于 RAG + 双角色 Prompt，SSE 流式输出，首字延迟小于 2 秒。覆盖情感支持与校园问答两大场景，含危机检测与数据飞轮自进化机制。')

add_section(doc, '2.4  智能体创意与交互设计')
add_body(doc, '"小暖"智能体采用双角色 Prompt 设计：心理陪伴模式下共情倾听、CBT 引导；校园导航模式下基于知识库精准回答。对话增强功能包括数据飞轮（每轮对话后提取用户画像自动注入下次对话）、AI 自动标题、追问建议按钮、打断对话。前后端双重危机关键词检测，命中即时弹出求助热线。打字指示器、追问按钮等微交互降低等待焦虑感。')

add_section(doc, '2.5  智能体编排与实现思路')
add_body(doc, '核心模式（Flask 独立）：Express 传递用户画像、教学周和日期，Flask 内建 bge-m3 向量检索（召回 20→Rerank 精排 top 3）+ Tavily 联网搜索 + 自然语言校区摘要，统一注入 Prompt 后调 DeepSeek V4 SSE 流式输出。会话结束后自动提取用户画像（数据飞轮），每 3 轮更新。')
add_body(doc, '备选模式（Dify）：Express 注入画像和 KB 上下文，Dify 工作流串联 kb-search 向量检索 + 对话记忆 + 画像注入。双模式通过环境变量切换。')

add_section(doc, '2.6  技术路线与实现原理')

add_subsection(doc, '2.6.1  课表识别')
add_body(doc, '前端判断文件类型与宽高比自动分类（标准/超宽）→ Flask 端 PyMuPDF + DeepSeek V4 视觉模型，双 Prompt 工程（核心策略：按列竖读防错位 + 节次优先取单元格文本 + 水印 100% 忽略 + 空白占位列对齐 + 同色背景判连排）→ JSON 结构化存入 MySQL → 汇总统计空闲时段 → 一键导出反课表。PDF 先尝试规则解析降低 AI 调用成本。50 张课表测试，课程名准确率约 92%、星期/周次约 97%。含 clean_schedule_ultimate 自动数据清洗函数（时序倒流检测、重叠校验、超大跨度重复模式检测）。')

add_subsection(doc, '2.6.2  知识库管线')
add_body(doc, '微信 API 批量下载 44 个公众号 521 篇 + Python 爬虫覆盖 4 站点 11 栏目 168 篇 + 第三方渠道手动补充结构化数据→滑动窗口中文关键词自动 6 分类→723 篇文章。双模式均支持 bge-m3 Embedding 召回 top 20→Rerank 精排 top 3；Flask 模式另含自然语言校区摘要和 Tavily 联网搜索。Python 爬虫增量更新 + URL 去重，支持定时同步与手动触发。')

add_subsection(doc, '2.6.3  心理陪伴流')
add_body(doc, '用户消息→知识库检索 + Tavily 联网搜索→DeepSeek V4 SSE 流式逐字输出。Dify 模式含 conversation_id 多轮记忆 + 用户画像自动注入。Flask 模式本地加载 723 篇 KB + 自然语言校区摘要 + 联网实时搜索。对话后调 LLM 提取关注话题/情绪/需求（数据飞轮），每 3 轮更新画像。附加 AI 自动标题、追问建议、打断对话、打字指示器。前后端双重危机关键词检测，命中弹出 400-161-9995。知识库覆盖校园生活（各校区地址/宿舍/食堂/快递/学院分布）、教务（转专业流程/奖助学金体系）、考研考公（时间轴/科目攻略/选调教招）、心理咨询、就业数据等全方位校园信息。')

# ═══════════════════ 三、作品测试与分析 ═══════════════════
add_chapter(doc, '三、作品测试与分析')

add_section(doc, '3.1  测试方案')
add_body(doc, '采用三种测试策略覆盖功能、性能、稳定性：')
add_body(doc, '（1）真实场景测试：评分模块在真实比赛中运行，收集使用数据和异常反馈。')
add_body(doc, '（2）性能基准测试：对 OCR 准确率、API 耗时、SSE 首字延迟等指标定量测量，每个指标至少 10 次取均值。')
add_body(doc, '（3）自动化回归测试：559 个 Vitest 用例 + 16 个 Playwright E2E 布局检查，每次代码改动自动运行。')

add_section(doc, '3.2  测试环境')
add_body(doc, '服务端部署于阿里云 ECS（2 核 3.5GB RAM，40GB SSD，Docker 29.4 + Docker Compose），4 个容器：Nginx 反向代理、Express.js API 网关、Python Flask AI 服务（Gunicorn 2 worker）、MySQL 8.0 数据库。客户端测试使用 Chrome/Edge 浏览器（16GB RAM，Windows 11）。AI 测试通过火山引擎 ARK API 调用 DeepSeek V4，Embedding 测试使用硅基流动 bge-m3 API。网络环境为广东电信宽带。')

add_section(doc, '3.3  测试设备')
make_table(doc,
    ['设备', '用途', '配置'],
    [['阿里云 ECS', '服务端', '2核/3.5GB/40GB SSD/Docker 29.4'],
     ['Windows 11 PC', '开发+测试客户端', '16GB RAM，Chrome/Edge'],
     ['移动端模拟', '响应式测试', 'Chrome DevTools iPhone SE/12 Pro']])

add_section(doc, '3.4  测试数据')
add_body(doc, '评分模块使用真实比赛数据（20+ 评委、30+ 作品、10 个评分维度、600+ 条评分记录、0 数据错误）。课表 OCR 收集 50 张不同来源和类型的课表（含竖型/横型/标准/超宽四种，涵盖手机截图、教务系统导出 PDF、纸质扫描件）。知识库问答使用 20 个校园常见问题测试集，覆盖图书馆开放时间、食堂位置、快递地址、宿舍条件、转专业条件、奖学金金额、考研报名时间、考公科目、校历日期、选课建议等六大分类场景。')

add_section(doc, '3.5  测试结果与分析')
add_table_caption(doc, '表 1  测试结果汇总')
make_table(doc,
    ['模块', '指标', '结果', '分析'],
    [['评分系统', '真实比赛', '20+评委,30+作品,600+条评分,0数据错误', '真实并发暴露单人测试无法触发的边界bug（部分提交+部分未提交混合状态），已修复'],
     ['课表 OCR', '准确率', '课程名约92%，星期/周次约97%', '优先保证时间信息准确。超宽课表水印导致AI幻觉，通过clean_schedule_ultimate自动修正'],
     ['日程规划', '耗时', 'Flask约34s, Dify约90s', '非流式输出，含LLM多步推理。Dify增加编排延迟。未来改SSE流式逐日输出，首日<3s'],
     ['心理陪伴', '首字延迟', '<2s（SSE流式）', 'SSE流式逐字输出，用户感知延迟低'],
     ['向量检索', '召回质量', 'Rerank后top3准确率>90%', 'bge-m3召回20→Rerank精排3，语义理解能力显著提升'],
     ['危机检测', '检出率', '10个预设关键词测试场景下100%', '前后端双重检测互补，未来引入语义模型降低漏报'],
     ['知识问答', '准确率', '覆盖范围内>90%', '20题测试集各场景均正确回答。Tavily联网可覆盖知识库外实时信息']],
    font_size=9)

add_section(doc, '3.6  知识库质量')
add_table_caption(doc, '表 2  知识库质量指标')
make_table(doc,
    ['指标', '数据'],
    [['数据源', '44个公众号+4个官方网站（11个栏目）+第三方渠道补充'],
     ['总文章数', '723篇（微信521+官网168+结构化数据34）'],
     ['覆盖领域', '校园生活/教务/考研考公/就业/心理/安全/活动'],
     ['分类', '校园生活/教学教务/心理健康/就业资助/安全规范/综合活动6类'],
     ['时效性', '2024-2026年一手信息']])

add_section(doc, '3.7  自动化测试')
add_body(doc, 'Vitest 单元+集成测试 38 个测试文件共 559 个用例全部通过，覆盖路由层、服务层、中间件和工具函数。Playwright E2E 测试 11 个 spec 文件覆盖登录、课表、评分、文件中心、心理咨询、AI 对话和布局健康检查（4 个分辨率×4 种溢出类型共 16 个用例）。每次代码改动后自动执行完整的 type check + vitest + playwright 三道检查，确保回归问题及时发现。TypeScript 全项目启用 strict 模式，类型检查零错误。')

# ═══════════════════ 四、创新性说明 ═══════════════════
add_chapter(doc, '四、创新性说明')

add_section(doc, '4.1  原创性声明')
add_body(doc, '本作品由参赛团队独立开发，前端 React+TypeScript，后端 Express.js+Flask+DeepSeek V4。AI 辅助编码，核心架构与业务逻辑由团队自主完成。')

add_section(doc, '4.2  核心创新')
add_body(doc, '（1）从真实需求自然生长。三条线不是功能堆砌：排班需求→课表 OCR→个体差异→AI 周计划→心理问题→知识库+小暖，一个需求引出下一个。评分不用 AI 调分，规则透明。')
add_body(doc, '（2）数据飞轮驱动自进化。每轮对话后 LLM 自动提取用户画像（情绪倾向、关注话题、活跃时段等结构化标签），写入独立画像表，下次对话自动注入 Prompt。用户可随时在设置中清除画像数据，隐私可控。')
add_body(doc, '（3）自研全栈检索管线。自建 Embedding+Rerank 向量检索（召回 20 精排 3），Flask 独立部署无需外部编排平台。微信 44 个公众号+官网爬虫+第三方补充共 723 篇，增量更新。')
add_body(doc, '（4）实赛验证。评分模块经 20+ 评委真实验证，559 个自动化测试全部通过，TypeScript strict 模式零类型错误。')

add_section(doc, '4.3  合规性声明')
add_body(doc, '本作品代码为团队原创，所用模型 API 均为合规商用服务，知识库数据来源于学校公开发布信息。')

# ═══════════════════ 五、总结 ═══════════════════
add_chapter(doc, '五、总结')
add_body(doc, '从"课表太难收了"到 AI 陪伴智能体，本作品展示了技术从真实需求中自然生长的过程。三条智能线——活动管理、学习规划、心理关怀——不是功能堆砌，而是一个问题引出下一个问题的进化链。')
add_body(doc, '技术层面，通过双后端架构实现 Dify/Flask 按需切换，723 篇校园知识库提供精准检索，数据飞轮让系统越用越懂用户。工程层面，评分模块经过真实比赛验证，559 个自动化测试保障代码质量，系统线上稳定运行。')
add_body(doc, '系统已在线上部署，可在学生会、团委、心理中心等校园部门级场景直接使用，未来将向更多校园部门开放，打造可复用的校园 AI 中台。')

# ═══════════════════ 六、参考文献 ═══════════════════
add_chapter(doc, '六、参考文献')
refs = [
    '[1] Dify. Dify 开源智能体开发平台文档[EB/OL]. https://docs.dify.ai. 2026-05-31.',
    '[2] DeepSeek. DeepSeek API 技术文档[EB/OL]. https://api-docs.deepseek.com. 2026-05-31.',
    '[3] 硅基流动. SiliconFlow bge-m3 Embedding 模型文档[EB/OL]. https://docs.siliconflow.cn. 2026-05-31.',
    '[4] Pallets. Flask Web 框架文档[EB/OL]. https://flask.palletsprojects.com. 2026-05-31.',
    '[5] Microsoft. Playwright 浏览器自动化测试框架文档[EB/OL]. https://playwright.dev. 2026-05-31.',
]
for ref in refs:
    add_body(doc, ref)

# Save to new file (avoid Word file lock)
import os as _os
dir_name = _os.path.dirname(path)
new_path = _os.path.join(dir_name, '作品报告_格式化.docx')
doc.save(new_path)
print(f'Done! Saved to: {new_path}')
