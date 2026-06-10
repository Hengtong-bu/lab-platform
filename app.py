import streamlit as st
import pandas as pd
import random
import json
import os
from datetime import datetime, timedelta
from pptx import Presentation
import pdfplumber
import docx
from openai import OpenAI

# ================= 0. 数据存储引擎 (新增：用来保存帖子) =================
DATA_FILE = "lab_posts.json"

def load_posts():
    """从文件中读取帖子数据"""
    if not os.path.exists(DATA_FILE):
        return []
    with open(DATA_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

def save_posts(posts):
    """把帖子数据保存到文件里"""
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(posts, f, ensure_ascii=False, indent=4)

# ================= 1. 文件提取引擎组 (保持不变) =================
def extract_text_from_ppt(uploaded_file):
    prs = Presentation(uploaded_file)
    text_content = []
    for slide_number, slide in enumerate(prs.slides):
        slide_text = []
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.replace('\n', ' ').strip()
                if text:
                    slide_text.append(text)
        if slide_text:
            text_content.append(f"--- 第 {slide_number + 1} 页 ---")
            text_content.append(" ".join(slide_text))
    return "\n".join(text_content)

def extract_text_from_pdf(uploaded_file):
    text_content = []
    with pdfplumber.open(uploaded_file) as pdf:
        for page_number, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text:
                text_content.append(f"--- 第 {page_number + 1} 页 ---")
                text_content.append(text.strip())
    return "\n".join(text_content)

def extract_text_from_docx(uploaded_file):
    doc = docx.Document(uploaded_file)
    text_content = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            text_content.append(text)
    return "\n".join(text_content)

# ================= 2. AI 功能组 =================
# 2.1 AI 文档审阅
def analyze_document_with_ai(text_content, file_type):
    API_KEY = st.secrets["DEEPSEEK_API_KEY"]  # <--- 修改这里！！！
    client = OpenAI(api_key=API_KEY, base_url="https://api.deepseek.com")
    prompt = f"""
    你现在是一位严谨的大学教授，需要审核学生提交的学术文档。格式：{file_type}。
    请严格按照以下3个部分输出：
    ### 📝 内容简介
    ### 🧐 综合评价
    ### 💡 改进建议
    以下是内容：
    {text_content}
    """
    response = client.chat.completions.create(
        model="deepseek-v4-flash", messages=[{"role": "user", "content": prompt}], temperature=0.7 
    )
    return response.choices[0].message.content

# 2.2 AI 生成微信通知
def generate_wechat_notice(schedule_text):
    API_KEY = st.secrets["DEEPSEEK_API_KEY"]  # <--- 修改这里！！！
    client = OpenAI(api_key=API_KEY, base_url="https://api.deepseek.com")
    prompt = f"你现在是实验室负责人。请根据下面排班表，写一段发在微信群的通知。要有emoji，热情亲切。\n{schedule_text}"
    response = client.chat.completions.create(
        model="deepseek-v4-flash", messages=[{"role": "user", "content": prompt}], temperature=0.8
    )
    return response.choices[0].message.content

# 2.3 新增：AI 帖子点评
def evaluate_post_with_ai(post_content):
    API_KEY = st.secrets["DEEPSEEK_API_KEY"]  # <--- 修改这里！！！
    client = OpenAI(api_key=API_KEY, base_url="https://api.deepseek.com")
    prompt = f"""
    你现在是实验室里一位非常资深、知识渊博且极其鼓励师弟师妹的博后/副教授。
    有实验室成员分享了他最近学到的知识。请你阅读后，给出一个精彩的点评。
    要求：
    1. 肯定他的学习成果（提供正向情绪价值）。
    2. 补充 1-2 个相关的拓展知识点或实用建议，让他觉得“哇，学到了”。
    3. 语气要像聊天一样自然、随和，不要像冷冰冰的机器。
    
    以下是他分享的内容：
    {post_content}
    """
    response = client.chat.completions.create(
        model="deepseek-v4-flash", messages=[{"role": "user", "content": prompt}], temperature=0.7
    )
    return response.choices[0].message.content

# ================= 3. 构建精美的网页 UI =================
st.set_page_config(page_title="实验室超级系统", page_icon="🔬", layout="wide")

st.title("🔬 实验室全能 AI 系统")
# 🌟 新增第三个标签页！
tab1, tab2, tab3 = st.tabs(["📄 智能文档审阅", "📅 组会排班神器", "💡 知识分享社区"])

# ----------------- 标签页 1：文档审阅 (保持不变) -----------------
with tab1:
    st.markdown("### 智能审阅系统")
    uploaded_file = st.file_uploader("点击或拖拽上传学术文件", type=["pptx", "pdf", "docx"])
    if uploaded_file is not None:
        file_extension = uploaded_file.name.split('.')[-1].lower()
        if st.button("🚀 开始 AI 智能审阅", type="primary"):
            with st.spinner("正在解析..."):
                if file_extension == 'pptx': doc_text = extract_text_from_ppt(uploaded_file)
                elif file_extension == 'pdf': doc_text = extract_text_from_pdf(uploaded_file)
                elif file_extension == 'docx': doc_text = extract_text_from_docx(uploaded_file)
            with st.spinner("AI 导师正在深入研读，请稍候..."):
                ai_result = analyze_document_with_ai(doc_text, file_extension.upper())
            st.success("审阅完成！")
            st.markdown(ai_result)

# ----------------- 标签页 2：组会排班 (保持不变) -----------------
with tab2:
    st.markdown("### 智能组会排班系统")
    col1, col2 = st.columns(2)
    with col1:
        member_input = st.text_area("👥 输入成员名单（每行一个）", "张三\n李四\n王五", height=150)
    with col2:
        start_date = st.date_input("🗓️ 第一次组会日期")
        num_per_week = st.number_input("🧑‍🏫 每次组会人数", min_value=1, max_value=5, value=2)
        need_ai_notice = st.checkbox("🤖 让 AI 写一份微信群通知", value=True)
        
    if st.button("✨ 一键生成", type="primary"):
        members = [m.strip() for m in member_input.split('\n') if m.strip()]
        if members:
            random.shuffle(members)
            schedule_list = []
            curr_date = start_date
            for i in range(0, len(members), num_per_week):
                schedule_list.append({
                    "日期": curr_date.strftime("%Y-%m-%d"),
                    "汇报人": "、".join(members[i : i + num_per_week])
                })
                curr_date += timedelta(days=7)
            df = pd.DataFrame(schedule_list)
            st.dataframe(df, use_container_width=True)
            if need_ai_notice:
                with st.spinner("AI 正在写通知..."):
                    st.info(generate_wechat_notice(df.to_string(index=False)))

# ----------------- 标签页 3：知识分享社区 (全新登场！) -----------------
with tab3:
    st.markdown("### 💡 实验室知识共享与交流社区")
    st.markdown("把你在读文献、做实验中踩过的坑、学到的神仙技巧发出来吧！AI 资深学长会为你点评！")
    
    # 每次刷新页面都从文件读取最新帖子
    posts = load_posts()

    # --- 发帖区域 ---
    with st.expander("✍️ 点击这里发布新帖子", expanded=False):
        with st.form("new_post_form"):
            post_title = st.text_input("标题", placeholder="比如：今天搞懂了流式细胞术的数据处理")
            post_author = st.text_input("你的名字", placeholder="张三")
            post_content = st.text_area("内容", placeholder="详细说说你学到了什么...", height=150)
            submit_post = st.form_submit_button("🚀 发布")
            
            if submit_post:
                if post_title and post_author and post_content:
                    # 创建一条新的帖子数据
                    new_post = {
                        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "title": post_title,
                        "author": post_author,
                        "content": post_content,
                        "comments": [],      # 大家的评论
                        "ai_report": None    # AI 的点评报告
                    }
                    posts.insert(0, new_post) # 把新帖插到最前面
                    save_posts(posts)         # 保存到文件
                    st.success("发布成功！页面即将刷新...")
                    st.rerun()                # 刷新页面显示新帖
                else:
                    st.error("标题、名字和内容都不能为空哦！")

    st.divider()

    # --- 帖子展示区域 ---
    if not posts:
        st.info("还没有人发帖，快来抢沙发吧！")
    else:
        # 遍历展示每一条帖子
        for idx, post in enumerate(posts):
            # 用一个框把帖子包起来，好看一点
            with st.container(border=True):
                st.markdown(f"#### {post['title']}")
                st.caption(f"👤 作者: **{post['author']}** &nbsp;&nbsp;|&nbsp;&nbsp; 🕒 时间: {post['date']}")
                st.markdown(post['content'])
                
                # AI 点评模块
                if post.get('ai_report'):
                    st.success(f"**🤖 AI 资深学长点评：**\n\n{post['ai_report']}")
                else:
                    # 如果还没点评，显示按钮（注意：按钮的 key 必须唯一，所以用 idx 区分）
                    if st.button("召唤 AI 资深学长点评", key=f"ai_btn_{idx}"):
                        with st.spinner("AI 学长正在认真阅读你的分享..."):
                            report = evaluate_post_with_ai(post['content'])
                            posts[idx]['ai_report'] = report
                            save_posts(posts)
                            st.rerun()

                st.markdown("---")
                # 评论区模块
                st.markdown("##### 💬 留言区")
                if post['comments']:
                    for comment in post['comments']:
                        st.markdown(f"- **{comment['user']}**: {comment['text']}")
                else:
                    st.markdown("*还没有人留言，快来说两句吧！*")
                
                # 提交评论的小表单
                col_name, col_text, col_btn = st.columns([2, 5, 1.5])
                with col_name:
                    c_user = st.text_input("你的名字", key=f"c_user_{idx}", label_visibility="collapsed", placeholder="名字")
                with col_text:
                    c_text = st.text_input("评论内容", key=f"c_text_{idx}", label_visibility="collapsed", placeholder="写下你的评论...")
                with col_btn:
                    if st.button("留言", key=f"c_btn_{idx}"):
                        if c_user and c_text:
                            posts[idx]['comments'].append({"user": c_user, "text": c_text})
                            save_posts(posts)
                            st.rerun()