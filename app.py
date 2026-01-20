import streamlit as st
import random
import re
import pandas as pd
import io
import base64
from http import HTTPStatus
import dashscope # 阿里云官方SDK
import pdfplumber
from docx import Document
from pptx import Presentation

# ================= 配置区 =================
VISION_MODEL_CLOUD = "qwen-vl-max"
WRITER_MODEL_CLOUD = "qwen-max"

# ================= 策略池 =================
ALL_SCRIPT_TYPES = [
    "产品卖点型", 
    "场景体验型", 
    "科普知识型", 
    "用户证言型", 
    "对比测评型",
    "活动促销型"
]

STRATEGIES = {
    "hooks": [
        "痛点直击 (如:猫咪掉毛严重?)", 
        "利益吸引 (如:立省50元!)", 
        "视觉冲击 (如:猫咪干饭超香!)", 
        "悬念提问 (如:为什么猫需要IgY?)"
    ],
    "tones": ["温馨治愈", "专业严谨", "活泼有趣", "紧迫感(促销)", "信任感(科普)"]
}

# ================= 辅助函数 =================
def encode_image_to_base64(image_bytes):
    return base64.b64encode(image_bytes).decode('utf-8')

# ================= 核心逻辑：云端视觉解析 =================
def analyze_image_with_dashscope(image_bytes, filename, api_key):
    dashscope.api_key = api_key
    img_b64 = encode_image_to_base64(image_bytes)
    img_uri = f"data:image/png;base64,{img_b64}"
    
    prompt = f"""
    请作为产品经理分析这张图片（{filename}）：
    1. 提取【品牌名称】。
    2. 识别【产品属性】（成分、口味、包装规格）。
    3. 寻找【核心卖点】（如：美毛、去泪痕、适口性、0谷物等）。
    4. 判断【适用对象】（猫/狗？幼年/成年？）。
    请客观罗列信息。
    """
    
    messages = [{"role": "user", "content": [{"image": img_uri}, {"text": prompt}]}]
    
    try:
        response = dashscope.MultiModalConversation.call(model=VISION_MODEL_CLOUD, messages=messages)
        if response.status_code == HTTPStatus.OK:
            return response.output.choices[0].message.content[0]['text']
        else:
            return f"[API报错] {response.message}"
    except Exception as e:
        return f"[网络错误] {str(e)}"

# ================= 核心逻辑：云端写作大脑 =================
def write_script_with_dashscope(prompt, api_key):
    dashscope.api_key = api_key
    messages = [{'role': 'user', 'content': prompt}]
    try:
        response = dashscope.Generation.call(
            model=WRITER_MODEL_CLOUD,
            messages=messages,
            result_format='message'
        )
        if response.status_code == HTTPStatus.OK:
            return response.output.choices[0].message.content
        else:
            return f"❌ 生成失败: {response.code} - {response.message}"
    except Exception as e:
        return f"❌ 网络错误: {str(e)}"

# ================= 文档解析模块 =================
def extract_text_from_doc(uploaded_file):
    file_type = uploaded_file.name.split('.')[-1].lower()
    text_content = ""
    try:
        if file_type == 'pdf':
            with pdfplumber.open(uploaded_file) as pdf:
                for page in pdf.pages: text_content += (page.extract_text() or "") + "\n"
        elif file_type in ['docx', 'doc']:
            doc = Document(uploaded_file)
            for para in doc.paragraphs: text_content += para.text + "\n"
        elif file_type in ['pptx', 'ppt']:
            prs = Presentation(uploaded_file)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"): text_content += shape.text + "\n"
        elif file_type in ['xlsx', 'xls']:
            df = pd.read_excel(uploaded_file)
            text_content = df.to_string()
        elif file_type == 'txt':
            text_content = str(uploaded_file.read(), "utf-8")
    except Exception as e: return f"[文档读取异常: {str(e)}]"
    return text_content

# ================= Excel 格式化模块 (正则升级版) =================
def parse_markdown_to_excel_data(markdown_text, fallback_product_name=""):
    """
    【升级版】正则抓取，容忍 AI 的各种格式变异
    """
    metadata = {}
    
    # === 关键修改：更宽容的正则 ===
    # 解释：
    # (?:[\*\#>\-\s]*) -> 忽略前面的符号（* # > - 空格）
    # (?:视频)?标题     -> "视频标题" 或 "标题" 都认
    # [:：]            -> 中英文冒号都认
    patterns = {
        "视频标题": r"(?:[\*\#>\-\s]*)(?:视频)?标题\s*[:：]\s*(.*)",
        "发布文案": r"(?:[\*\#>\-\s]*)(?:发布)?文案\s*[:：]\s*(.*)",
        "产品名称": r"(?:[\*\#>\-\s]*)(?:产品)?(?:名称|品牌)\s*[:：]\s*(.*)", # 兼容 "产品名称" 或 "品牌"
        "主打功能": r"(?:[\*\#>\-\s]*)(?:主打|核心)(?:功能|卖点)\s*[:：]\s*(.*)" # 兼容 "主打功能" 或 "核心卖点"
    }
    
    for key, pattern in patterns.items():
        match = re.search(pattern, markdown_text, re.IGNORECASE)
        if match:
            # 取第一行，防止抓到换行后的无关内容
            content = match.group(1).strip()
            metadata[key] = content
        else:
            metadata[key] = ""

    # 保底逻辑：如果没抓到产品名，用侧边栏填的
    if not metadata.get("产品名称") and fallback_product_name:
        metadata["产品名称"] = fallback_product_name

    # 提取表格
    table_start = markdown_text.find("| 镜号 |")
    if table_start == -1: table_start = markdown_text.find("|镜号|")
    if table_start == -1: return metadata, [], []

    lines = markdown_text[table_start:].strip().split('\n')
    lines = [line for line in lines if '---' not in line and line.strip() and '|' in line]
    if not lines: return metadata, [], []

    standard_headers = ["镜号", "画面描述", "文案/独白", "时长建议", "拍摄要点", "备注"]
    rows = []
    for line in lines[1:]: 
        cols = [c.strip() for c in line.strip().strip('|').split('|')]
        if len(cols) > len(standard_headers): cols = cols[:len(standard_headers)]
        elif len(cols) < len(standard_headers): cols += [""] * (len(standard_headers) - len(cols))
        rows.append(cols)
    return metadata, standard_headers, rows

def create_excel_file(scripts_data):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        for idx, data in enumerate(scripts_data):
            safe_style_name = re.sub(r'[\\/*?:\[\]]', '', data['style'])
            sheet_name = f"脚本{idx+1}_{safe_style_name}"[:30]
            metadata = data['metadata']
            headers = data['headers']
            rows = data['rows']
            
            meta_data = [
                ["视频标题", metadata.get("视频标题", "")],
                ["发布文案", metadata.get("发布文案", "")],
                ["产品名称", metadata.get("产品名称", "")],
                ["主打功能", metadata.get("主打功能", "")],
                ["", ""]
            ]
            meta_df = pd.DataFrame(meta_data)
            if not rows: rows = [["", "", "生成错误", "", "", ""]]
            script_df = pd.DataFrame(rows, columns=headers)
            
            meta_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=0)
            script_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=6)
            
            workbook = writer.book
            worksheet = writer.sheets[sheet_name]
            wrap_fmt = workbook.add_format({'text_wrap': True, 'valign': 'top', 'border': 1})
            header_fmt = workbook.add_format({'bold': True, 'bg_color': '#D9D9D9', 'border': 1})
            widths = {'A': 6, 'B': 40, 'C': 40, 'D': 10, 'E': 20, 'F': 15}
            for col_letter, width in widths.items(): worksheet.set_column(f'{col_letter}:{col_letter}', width, wrap_fmt)
            for col_num, value in enumerate(headers): worksheet.write(6, col_num, value, header_fmt)
    return output.getvalue()

# ================= Step 2 逻辑封装 =================
def step2_prepare_and_write(combined_context, user_inputs, style_config, script_index, api_key):
    marketing = ""
    if user_inputs['campaign']: marketing += f"- 活动节点：{user_inputs['campaign']}\n"
    if user_inputs['mechanism']: marketing += f"- 促销机制：{user_inputs['mechanism']}\n"

    prompt = f"""
    【角色设定】
    你是一位顶尖的宠物内容营销专家兼短视频脚本架构师。

    【输入资料】
    1. 品牌：{user_inputs['brand']}
    2. 营销：{marketing}
    3. 核心知识库：
    {combined_context[:10000]}

    【创作参数】
    - 脚本序号：{script_index}
    - 类型：{style_config['type']} (黄金3秒：{style_config['hook']})

    【输出要求 - 严禁缺项】
    必须严格输出包含以下元数据的 Markdown 表格：
    **视频标题**：(30字以内，吸睛)
    **发布文案**：(带Tag)
    **产品名称**：{user_inputs['brand']}
    **主打功能**：(一句话总结)

    | 镜号 | 画面描述 | 文案/独白 | 时长建议 | 拍摄要点 | 备注 |
    | :--- | :--- | :--- | :--- | :--- | :--- |
    | 1 | ... | ... | ... | ... | ... |
    """
    return write_script_with_dashscope(prompt, api_key)

# ================= 前端界面 (Session State 记忆版) =================

st.set_page_config(page_title="专家级宠物脚本大师", layout="wide")
st.title("🐱 宠物脚本大师 (云端记忆版)")
st.caption("🚀 Qwen-Max 内核 | 页面不刷新 | 智能正则抓取")

# === 初始化 Session State (记忆箱) ===
if 'generated_scripts' not in st.session_state:
    st.session_state['generated_scripts'] = []
if 'excel_data' not in st.session_state:
    st.session_state['excel_data'] = None

with st.sidebar:
    st.header("🔑 密钥设置")
    api_key = st.text_input("请输入阿里云 DashScope API-KEY", type="password")
    if api_key: st.success("✅ 云端已连接")

    st.divider()
    st.header("1. 基础信息")
    brand_name = st.text_input("📌 品牌名称", value="")
    campaign = st.text_input("🎉 活动节点", placeholder="年货节")
    mechanism = st.text_input("💰 促销机制", placeholder="满300减50")
    
    st.divider()
    st.header("2. 全能投喂")
    uploaded_files = st.file_uploader(
        "📂 上传资料 (图片/PDF/Word/PPT)", 
        type=['png', 'jpg', 'jpeg', 'webp', 'pdf', 'docx', 'doc', 'pptx', 'xlsx', 'txt'], 
        accept_multiple_files=True
    )
    
    st.divider()
    st.header("3. 策略选择")
    selected_types = st.multiselect("✨ 选择视频类型", ALL_SCRIPT_TYPES, default=["产品卖点型"])
    total_scripts = st.number_input("📝 生成数量", 1, 20, 3)
    
    # 按钮逻辑：点击时只负责“生产”，不负责“展示”
    start_btn = st.button("🚀 开始生成", type="primary")

# === 生成逻辑 (只在点击按钮那一刻运行) ===
if start_btn:
    if not api_key:
        st.error("❌ 必须填写 API Key！")
    elif not uploaded_files or not brand_name:
        st.error("请上传资料并填写品牌！")
    else:
        # 清空旧数据
        st.session_state['generated_scripts'] = []
        st.session_state['excel_data'] = None
        
        # Step 1: 解析
        combined_context = ""
        st.info(f"☁️ Qwen-VL 正在分析资料...")
        progress_bar = st.progress(0)
        
        for i, file in enumerate(uploaded_files):
            file_type = file.name.split('.')[-1].lower()
            if file_type in ['png', 'jpg', 'jpeg', 'webp']:
                content = analyze_image_with_dashscope(file.getvalue(), file.name, api_key)
                combined_context += f"\n【图片信息】：\n{content}\n"
            else:
                content = extract_text_from_doc(file)
                combined_context += f"\n【文档信息】：\n{content}\n"
            progress_bar.progress((i + 1) / len(uploaded_files))
        
        # Step 2: 写作
        st.success(f"✅ 解析完成，Qwen-Max 开始创作...")
        user_inputs = {"brand": brand_name, "campaign": campaign, "mechanism": mechanism}
        type_pool = selected_types if selected_types else ALL_SCRIPT_TYPES
        
        for j in range(total_scripts):
            current_type = random.choice(type_pool)
            style = {
                "type": current_type,
                "hook": random.choice(STRATEGIES["hooks"]),
                "tone": random.choice(STRATEGIES["tones"])
            }
            
            md_content = step2_prepare_and_write(combined_context, user_inputs, style, j+1, api_key)
            
            if md_content.startswith("❌"):
                st.error(md_content)
            else:
                # 存入 Session State
                metadata, headers, rows = parse_markdown_to_excel_data(md_content, fallback_product_name=brand_name)
                st.session_state['generated_scripts'].append({
                    "style": style['type'],
                    "content": md_content,
                    "metadata": metadata,
                    "headers": headers,
                    "rows": rows,
                    "index": j+1
                })
        
        # Step 3: 生成 Excel 并存入 State
        if st.session_state['generated_scripts']:
            st.session_state['excel_data'] = create_excel_file(st.session_state['generated_scripts'])
            st.rerun() # 强制刷新页面，让下方的展示逻辑接手

# === 展示逻辑 (每次刷新页面都会运行，保证数据不丢失) ===
if st.session_state['generated_scripts']:
    st.success(f"🎉 已生成 {len(st.session_state['generated_scripts'])} 个脚本！")
    
    # 下载按钮 (现在点击它，因为有 session_state，页面刷新后内容依然还在)
    if st.session_state['excel_data']:
        st.download_button(
            label="📥 一键下载所有脚本 (Excel格式)",
            data=st.session_state['excel_data'],
            file_name=f"{brand_name}_专家级脚本.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
    
    st.divider()
    
    # 渲染脚本内容
    for script in st.session_state['generated_scripts']:
        with st.expander(f"🎬 脚本 {script['index']}：{script['style']}", expanded=False):
            st.markdown(script['content'])