import streamlit as st
import pandas as pd
import random
import difflib
import json
import re
import io
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ================= 页面配置 =================
st.set_page_config(page_title="奶酪单词 - 自动抽测系统", page_icon="✏️", layout="wide")
st.title(" 英译中单词自测 - 艾宾浩斯抽测批改系统")
st.markdown("无需安装任何软件！上传你的词库和进度，一键生成测试卷与自动批改。")

# ================= 核心算法 =================
def fuzzy_match(user_input, correct_meaning):
    if not isinstance(user_input, str): return False
    user_input = user_input.replace('；', ';').replace('，', ',').strip()
    if not user_input: return False
    correct_parts = [p for p in re.split(r'[^a-zA-Z\u4e00-\u9fa5]+', correct_meaning) if p]
    user_parts = [p for p in re.split(r'[^a-zA-Z\u4e00-\u9fa5]+', user_input) if p]
    correct_chi_parts = [p for p in correct_parts if re.search(r'[\u4e00-\u9fa5]', p)]
    user_chi_parts = [p for p in user_parts if re.search(r'[\u4e00-\u9fa5]', p)]
    if not user_chi_parts or not correct_chi_parts:
        return difflib.SequenceMatcher(None, user_input.lower(), correct_meaning.lower()).ratio() > 0.6
    for upart in user_chi_parts:
        for cpart in correct_chi_parts:
            if upart in cpart or cpart in upart or difflib.SequenceMatcher(None, upart, cpart).ratio() > 0.6:
                return True
    return False

# ================= 侧边栏：数据上传 =================
st.sidebar.header("📁 第一步：上传你的数据")
uploaded_db = st.sidebar.file_uploader("1. 上传词库 (Excel格式)", type=["xlsx", "xls"])
uploaded_progress = st.sidebar.file_uploader("2. 上传上次的进度文件 (JSON格式，首次使用无需上传)", type=["json"])

vocab_dict = {}
progress = {}

if uploaded_db is not None:
    df = pd.read_excel(uploaded_db, header=None)
    for idx, row in df.iterrows():
        words_str = str(row[0]).strip()
        meaning_str = str(row[1]).strip()
        words = re.split(r'\s+', words_str)
        for w in words:
            if w: vocab_dict[w] = meaning_str
    st.sidebar.success(f"✅ 词库加载成功！共 {len(vocab_dict)} 个单词。")
else:
    st.sidebar.warning("👈 请先在左侧上传你的单词库 Excel 文件！")

if uploaded_progress is not None:
    progress = json.load(uploaded_progress)
    st.sidebar.success("✅ 历史进度加载成功！")

# ================= 主界面 =================
tab1, tab2, tab3 = st.tabs(["📝 1. 生成今日测试卷", "💯 2. 上传答卷并批改", "📊 3. 学习进度总览"])

# --------- 标签页 1：生成测试卷 ---------
with tab1:
    st.subheader("生成测试卷")
    num_words = st.number_input("请输入本次要抽测的单词数量：", min_value=1, max_value=500, value=50)
    
    if st.button("🚀 生成测试卷", type="primary"):
        if not vocab_dict:
            st.error("请先在左侧上传词库文件！")
        else:
            now = datetime.now()
            available_words = []
            for word in vocab_dict.keys():
                data = progress.get(word, {"streak": 0, "next_review": None, "ever_wrong": False})
                if isinstance(data, int): data = {"streak": data, "next_review": None, "ever_wrong": False}
                streak = data.get("streak", 0)
                next_review_str = data.get("next_review")
                
                if streak < 3:
                    if not next_review_str:
                        available_words.append(word)
                    else:
                        if now >= datetime.fromisoformat(next_review_str):
                            available_words.append(word)
            
            actual_num = min(num_words, len(available_words))
            if actual_num == 0:
                st.success("🎉 太棒了！今天需要复习的单词都已经抽测完毕，或者所有单词都已经掌握！")
            else:
                selected_words = random.sample(available_words, actual_num)
                test_df = pd.DataFrame({"单词 (Word)": selected_words, "词性与释义 (请在此列作答)": [""] * actual_num})
                
                # 写入内存用于下载
                output = io.BytesIO()
                test_df.to_excel(output, index=False)
                st.download_button(
                    label="📥 点击下载空白测试卷",
                    data=output.getvalue(),
                    file_name=f"单词测试卷_{now.strftime('%Y-%m-%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.info(f"💡 提示：当前到达复习时间且尚未完全掌握的单词仅有 {len(available_words)} 个，已为你抽取 {actual_num} 个。请下载后填写，填完在第二个标签页上传批改。")

# --------- 标签页 2：批改测试卷 ---------
with tab2:
    st.subheader("批改测试卷")
    uploaded_test = st.file_uploader("在此处上传你填写完毕的测试卷 (Excel文件)：", type=["xlsx", "xls"])
    
    if st.button("💯 立即批改", type="primary"):
        if not vocab_dict:
            st.error("请先在左侧上传词库文件！")
        elif uploaded_test is None:
            st.error("请先上传填写好的答卷！")
        else:
            test_df = pd.read_excel(uploaded_test)
            results = []
            mistake_data = []
            correct_count = 0
            now = datetime.now()
            
            for idx, row in test_df.iterrows():
                word = str(row.get("单词 (Word)", "")).strip()
                user_answer = row.get("词性与释义 (请在此列作答)")
                if pd.isna(user_answer): user_answer = row.get("你的答案")
                correct_meaning = vocab_dict.get(word, "")
                
                data = progress.get(word, {"streak": 0, "next_review": None, "ever_wrong": False})
                if isinstance(data, int): data = {"streak": data, "next_review": None, "ever_wrong": False}
                
                if pd.isna(user_answer) or str(user_answer).strip() == "":
                    is_correct, user_answer = False, ""
                else:
                    is_correct = fuzzy_match(str(user_answer), correct_meaning)
                
                if is_correct:
                    data["streak"] += 1
                    correct_count += 1
                    res_text = "✅ 正确"
                    if data["streak"] >= 2: data["ever_wrong"] = False
                    
                    if data["streak"] == 1: interval = timedelta(hours=12)
                    elif data["streak"] == 2: interval = timedelta(days=1)
                    else: interval = timedelta(days=3650)
                    data["next_review"] = (now + interval).isoformat()
                else:
                    data["streak"] = 0
                    data["next_review"] = now.isoformat()
                    data["ever_wrong"] = True
                    res_text = "❌ 错误 (连对清零)"
                
                progress[word] = data
                results.append({"单词 (Word)": word, "你的答案": user_answer, "判定结果": res_text, "标准词性与释义": correct_meaning, "当前连对次数": data["streak"]})
            
            # 生成批改后的表格并上色
            result_df = pd.DataFrame(results)
            graded_output = io.BytesIO()
            result_df.to_excel(graded_output, index=False)
            graded_output.seek(0)
            wb = load_workbook(graded_output)
            ws = wb.active
            green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            for row_idx in range(2, ws.max_row + 1):
                val = str(ws.cell(row=row_idx, column=3).value)
                fill_color = green_fill if "✅" in val else red_fill if "❌" in val else None
                if fill_color:
                    for col_idx in range(1, ws.max_column + 1): ws.cell(row=row_idx, column=col_idx).fill = fill_color
            
            final_excel = io.BytesIO()
            wb.save(final_excel)
            
            # 提取错词本
            for w, m in vocab_dict.items():
                if progress.get(w, {}).get("ever_wrong", False):
                    mistake_data.append({"单词 (Word)": w, "标准释义": m, "当前连对次数 (满2次移出)": progress[w].get("streak", 0)})
            mistake_output = io.BytesIO()
            pd.DataFrame(mistake_data if mistake_data else [{"信息": "当前暂无错词"}]).to_excel(mistake_output, index=False)

            st.success(f"批改完成！本次正确率: {correct_count} / {len(results)}")
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("📥 下载批改结果 (红绿高亮)", data=final_excel.getvalue(), file_name=f"批改结果_{now.strftime('%H-%M')}.xlsx")
            with col2:
                # 关键：必须让用户下载新进度并保存
                new_progress_json = json.dumps(progress, ensure_ascii=False, indent=4)
                st.download_button("💾 保存最新进度文件 (下次复习时上传)", data=new_progress_json, file_name="progress_ebbinghaus.json")
            with col3:
                st.download_button("📓 下载最新错词本", data=mistake_output.getvalue(), file_name="错词本.xlsx")

# --------- 标签页 3：进度总览 ---------
with tab3:
    st.subheader("学习进度总览")
    if st.button("📊 生成/刷新报告"):
        if not vocab_dict:
            st.error("请先在左侧上传词库文件！")
        else:
            report_data = []
            mastered, learning, new_word = 0, 0, 0
            for word, meaning in vocab_dict.items():
                data = progress.get(word, {"streak": 0, "next_review": None})
                if isinstance(data, int): data = {"streak": data, "next_review": None}
                streak = data.get("streak", 0)
                next_review = data.get("next_review")
                
                if next_review is None:
                    status, rt = "未测试", "尚未开始"
                    new_word += 1
                else:
                    if streak >= 3:
                        status, rt = "已掌握", "不再抽测"
                        mastered += 1
                    else:
                        status = "学习中"
                        rt = datetime.fromisoformat(next_review).strftime("%Y-%m-%d %H:%M")
                        learning += 1
                report_data.append({"单词": word, "释义": meaning, "连续正确": streak, "状态": status, "下次复习时间": rt})
            
            st.write(f"**总词数**: {len(vocab_dict)} | **🏅 已掌握**: {mastered} | **📖 学习中**: {learning} | **🆕 未测试**: {new_word}")

            st.dataframe(pd.DataFrame(report_data))
