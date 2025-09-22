import pandas as pd
from docxtpl import DocxTemplate
import docx
import re
from decimal import Decimal, ROUND_HALF_UP
import streamlit as st
import io
import zipfile
from openai import OpenAI


# ===================== (工具函数，无变化) =====================
def _clean(s: object) -> str:
    s = "" if s is None else str(s)
    s = re.sub(r'[\\/:*?"<>|]+', "_", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s or "未命名"


def round_half_up_to_int(x):
    if pd.isna(x): return ""
    try:
        d = Decimal(str(x))
        return int(d.quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    except Exception:
        return x


def to_int_no_round(x):
    if pd.isna(x): return None
    try:
        return int(float(x))
    except Exception:
        return None


def band_text(level: int) -> str:
    return {1: "前25%", 2: "前26%-50%", 3: "后26%-50%", 4: "后25%"}.get(level, "")


def level_text_long(level: int) -> str:
    return {1: "高水平", 2: "相对较高水平", 3: "相对较低水平", 4: "低水平"}.get(level, "")


def level_text_short(level: int) -> str:
    return {1: "高", 2: "较高", 3: "较低", 4: "低"}.get(level, "")


def get_text_from_docx(buffer):
    try:
        doc = docx.Document(buffer)
        return "\n".join([para.text for para in doc.paragraphs if para.text])
    except Exception as e:
        st.warning(f"无法读取Word文件内容: {e}")
        return ""


# ===================== Streamlit 应用界面 =====================
st.set_page_config(page_title="个性化报告自动生成与分析工具", layout="wide")
st.title("📊 个性化学生报告自动生成与分析工具")

# MODIFIED: Changed session state to handle multiple reports
if 'df' not in st.session_state: st.session_state.df = None
if 'tpl_content' not in st.session_state: st.session_state.tpl_content = None
if 'tpl_text' not in st.session_state: st.session_state.tpl_text = None
# NEW: Use a dictionary to store multiple loaded reports {student_name: report_text}
if 'loaded_reports' not in st.session_state: st.session_state.loaded_reports = {}
if "messages" not in st.session_state: st.session_state.messages = []

tab1, tab2 = st.tabs(["报告生成", "智能问答 (AI Chat)"])

with tab1:
    # --- 文件上传和报告生成部分 (逻辑基本无变化) ---
    st.header("第一步：上传文件")
    col1, col2 = st.columns(2)
    with col1:
        excel_file = st.file_uploader("上传学生数据 Excel (.xls 或 .xlsx)", type=['xls', 'xlsx'])
    with col2:
        tpl_file = st.file_uploader("上传 Word 报告模板 (.docx)", type=['docx'])

    st.header("第二步：配置生成参数")
    head_n = st.number_input("输入要生成的报告数量（输入0则生成全部）", min_value=0, value=5, step=1)

    st.header("第三步：开始生成报告")
    if st.button("🚀 点击开始生成", type="primary"):
        if excel_file and tpl_file:
            with st.spinner("正在读取数据和模板..."):
                try:
                    engine = "xlrd" if excel_file.name.endswith('.xls') else "openpyxl"
                    df = pd.read_excel(excel_file, engine=engine)
                    st.session_state.df = df

                    tpl_file.seek(0)
                    tpl_content_bytes = tpl_file.read()
                    st.session_state.tpl_content = io.BytesIO(tpl_content_bytes)

                    st.session_state.tpl_content.seek(0)
                    st.session_state.tpl_text = get_text_from_docx(st.session_state.tpl_content)

                    st.success(f"数据和模板读取成功！共 {len(df)} 条记录。")
                    st.dataframe(df.head())
                except Exception as e:
                    st.error(f"文件读取失败：{e}")
                    st.stop()

            # --- 核心处理逻辑 (与之前版本完全相同) ---
            SCORE_COLS = [
                "主观健康", "健康表现", "睡眠质量", "生活满意度", "心盛感", "愉悦", "乐观", "积极情绪", "抗逆力",
                "同理心",
                "社交自信", "社会责任感", "负责任的决策", "坚毅力", "生命意义感", "亲子沟通", "亲子关系", "家庭支持",
                "个性化关照",
                "同情理解", "教师支持", "同伴支持", "同伴亲密度", "同伴归属", "学校适应", "学校氛围", "学校归属感",
                "健康水平",
                "幸福水平", "情绪能力", "人际能力", "任务能力", "亲子连接", "师生连接", "同伴连接", "学校体验",
                "福祉水平", "心理能力",
                "关系连接"
            ]
            LEVEL_COLS = [f"{col}等级" for col in SCORE_COLS]
            subset = df if head_n == 0 else df.head(head_n)
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, 'a', zipfile.ZIP_DEFLATED, False) as zf:
                progress_bar = st.progress(0, text="报告生成中...")
                for i, (_, row) in enumerate(subset.iterrows(), start=1):
                    # ... (省略内部循环，与之前版本完全相同)
                    context = {k: ("" if pd.isna(v) else v) for k, v in row.items()}
                    for col in SCORE_COLS:
                        if col in df.columns: context[col] = round_half_up_to_int(row.get(col))
                    for lvl_col in LEVEL_COLS:
                        if lvl_col not in df.columns: continue
                        lvl_val = to_int_no_round(row.get(lvl_col))
                        if lvl_val is not None: context[lvl_col] = lvl_val
                        base_name = lvl_col.replace('等级', '')
                        context[f"{base_name}_分位文本"] = band_text(lvl_val) if lvl_val is not None else ""
                        context[f"{base_name}_水平文本"] = level_text_long(lvl_val) if lvl_val is not None else ""
                        context[f"{base_name}_水平短文本"] = level_text_short(lvl_val) if lvl_val is not None else ""
                    st.session_state.tpl_content.seek(0)
                    doc = DocxTemplate(st.session_state.tpl_content)
                    doc.render(context)
                    doc_buffer = io.BytesIO()
                    doc.save(doc_buffer)
                    doc_buffer.seek(0)
                    filename = f"{_clean(row.get('学校'))}-{_clean(row.get('年级'))}-{_clean(row.get('班级'))}-{_clean(row.get('姓名'))}.docx"
                    zf.writestr(filename, doc_buffer.getvalue())
                    progress_bar.progress(i / len(subset), text=f"正在生成: {filename}")
            progress_bar.success("✅ 所有报告已生成并打包！")
            st.header("第四步：下载报告")
            st.download_button("📥 下载所有报告 (.zip)", zip_buffer.getvalue(), "生成的学生报告.zip", "application/zip")
        else:
            st.warning("请先上传 Excel 数据和 Word 模板文件。")

with tab2:
    st.header("与您的数据进行智能对话")
    if st.session_state.df is None or st.session_state.tpl_content is None:
        st.info("请先在“报告生成”标签页上传文件并成功读取。")
    else:
        # MODIFIED: Section to load MULTIPLE reports
        st.subheader("加载特定报告以进行对比分析")
        if '姓名' in st.session_state.df.columns:
            student_list = st.session_state.df['姓名'].unique().tolist()

            # NEW: Use multiselect to allow choosing multiple students
            selected_students = st.multiselect("选择一位或多位学生来加载其报告内容：", options=student_list)

            col1, col2 = st.columns(2)
            with col1:
                if st.button("➕ 加载/追加报告", key="load_report", help="将选中的学生报告加入到AI的记忆中"):
                    with st.spinner(f"正在为 {len(selected_students)} 位学生生成并读取报告..."):
                        for student_name in selected_students:
                            if student_name in st.session_state.loaded_reports:
                                st.toast(f"'{student_name}'的报告已存在，无需重复加载。")
                                continue

                            student_rows = st.session_state.df[st.session_state.df['姓名'] == student_name]
                            if not student_rows.empty:
                                student_row = student_rows.iloc[0]
                                context = student_row.to_dict()

                                st.session_state.tpl_content.seek(0)
                                doc = DocxTemplate(st.session_state.tpl_content)
                                doc.render(context)

                                report_buffer = io.BytesIO()
                                doc.save(report_buffer)
                                report_buffer.seek(0)

                                report_text = get_text_from_docx(report_buffer)
                                st.session_state.loaded_reports[student_name] = report_text
                        st.success("报告加载/追加成功！")

            with col2:
                # NEW: Button to clear the loaded reports
                if st.button("🗑️ 清空已加载报告", key="clear_reports"):
                    st.session_state.loaded_reports = {}
                    st.success("已清空所有加载的报告。")

            # NEW: Display currently loaded reports
            if st.session_state.loaded_reports:
                st.expander("查看当前已加载的报告列表", expanded=False).write(
                    ", ".join(st.session_state.loaded_reports.keys())
                )
        else:
            st.warning("Excel文件中未找到'姓名'列，无法按学生加载报告。")
        st.divider()

        # --- 对话界面 ---
        st.subheader("对话窗口")
        api_key = "sk-3b2c3fc4ca97454cbf27169192bd2bb1"  # 请务必替换为您的API Key
        if api_key == "YOUR_DEEPSEEK_API_KEY" or not api_key:
            st.error("错误：尚未配置 DeepSeek API Key。")
        else:
            client = OpenAI(api_key=api_key, base_url="https://api.deepseek.com/v1")
            for message in st.session_state.messages:
                with st.chat_message(message["role"]):
                    st.markdown(message["content"])

            if prompt := st.chat_input("请在这里提问...(例如：对比一下张三和李四的报告)"):
                st.session_state.messages.append({"role": "user", "content": prompt})
                with st.chat_message("user"):
                    st.markdown(prompt)

                with st.spinner("AI 正在思考..."):
                    # MODIFIED: Greatly enhanced system prompt
                    system_prompt = """
你是**一位顶级的教育心理学数据分析专家**。你的核心任务是深入解读学生个人报告，并结合原始数据进行分析，为用户提供富有洞察力、专业且易于理解的解答。

**你的行为准则如下：**
1.  **数据驱动**：你的所有结论**必须**严格基于下面提供的上下文信息（Excel摘要、Word模板、已加载的报告原文）。严禁编造成上下文中不存在的信息。
2.  **深入思考**：在回答前，先在心中一步步分析问题。例如，当被问及“对比张三和李四”，你应该分别找到他们的报告和数据，逐项对比，最后总结异同。
3.  **表达清晰**：使用清晰、专业的语言。在引用数据时，最好能明确指出数据的来源，例如：“根据张三的报告原文描述...”或“从Excel数据上看，李四的分数是...”。
4.  **主动建议**：如果发现数据中有趣的关联或值得注意的模式，可以在回答完用户问题后，主动提出观察和建议。

--- 以下是本次对话的上下文信息 ---
"""

                    # 1. Add Excel data summary
                    context_data = st.session_state.df.head(5).to_markdown(index=False)
                    system_prompt += f"\n\n[ Excel 数据摘要 ]\n"
                    system_prompt += f"用户上传了包含 {len(st.session_state.df)} 行记录的Excel文件。以下是前5行预览：\n{context_data}"

                    # 2. Add Word template text
                    if st.session_state.tpl_text:
                        system_prompt += f"\n\n[ Word 模板原文 ]\n"
                        system_prompt += f"报告模板 '{tpl_file.name}' 的文本内容如下：\n{st.session_state.tpl_text}"

                    # 3. MODIFIED: Add ALL loaded reports
                    if st.session_state.loaded_reports:
                        system_prompt += "\n\n[ 已加载的学生报告原文 ]"
                        for student_name, report_text in st.session_state.loaded_reports.items():
                            system_prompt += f"\n\n--- '{student_name}'的报告 ---\n{report_text}"

                    system_prompt += "\n\n--- 上下文信息结束 ---\n请严格根据以上提供的上下文信息，清晰、准确地回答用户接下来的问题。"

                    messages_for_api = [{"role": "system", "content": system_prompt}]
                    messages_for_api.extend(st.session_state.messages)

                    try:
                        response_stream = client.chat.completions.create(
                            # MODIFIED: Use the specified stronger model
                            model="deepseek-coder",  # 您也可以换成 deepseek-chat 或其他模型
                            messages=messages_for_api,
                            stream=True
                        )
                        with st.chat_message("assistant"):
                            response_placeholder = st.empty()
                            full_response = ""
                            for chunk in response_stream:
                                if chunk.choices[0].delta.content is not None:
                                    full_response += chunk.choices[0].delta.content
                                    response_placeholder.markdown(full_response + "▌")
                            response_placeholder.markdown(full_response)
                        st.session_state.messages.append({"role": "assistant", "content": full_response})
                    except Exception as e:
                        st.error(f"调用 API 时出错: {e}")