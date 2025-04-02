# 完整的 Gradio 程式，具備靜態職能輸入與分離匯出 Log

import gradio as gr
import pandas as pd
import re
import tempfile
import os

# === 基本資料與關鍵字設定 ===
blacklist_names = [
    "楊淵修", "賴元偉", "沈玟妏", "葉世湛", "溫柏榆", "鄭智陽", "吳錫雄", "陳星吏", "張智鈞", "陳春宇",
    "林錦新", "林惠芬", "李鳳鳴", "李葳", "陸淑菁", "葉莉貞", "張文豪", "賴俊龍", "陳美寬", "江可迪",
    "曾麗靜", "張家誠", "張耀中", "葉莉貞", "陳麗雯", "周博仁", "林欣郁", "林世峰", "蘇佳敏", "簡瑋婷",
    "詹仕清", "楊仁銘", "劉德瑜", "洪敬軒", "陳宗佑", "張正達", "李如璇", "薛莘儒", "林美艷", "趙本翰",
    "藍曼琪", "楊恩捷", "黃靜芳", "李祈德", "楊家宇", "羅文強", "游勝璋"
]

remote_area_keywords = ["台東", "臺東", "花蓮"]
island_area_keywords = ["澎湖", "蘭嶼", "金門", "馬祖", "小琉球", "綠島"]
remote_area_prefixes = ["038", "089"]
island_area_prefixes = ["06", "082", "0826", "0836"]

def check_prefix(prefixes, number):
    number = re.sub(r"[^0-9]", "", str(number))
    return any(number.startswith(p) for p in prefixes)

def select_by_gender_ratio(df, female_to_male_ratio=(1, 1), total_count=6):
    female_target = int((female_to_male_ratio[0] / sum(female_to_male_ratio)) * total_count)
    male_target = total_count - female_target

    females = df[df["性別"] == "女"].sort_values(by=["總分", "職能指標總和"], ascending=[False, True])
    males = df[df["性別"] == "男"].sort_values(by=["總分", "職能指標總和"], ascending=[False, True])

    selected_females = females.head(female_target)
    selected_males = males.head(male_target)

    shortfall = total_count - (len(selected_females) + len(selected_males))
    filler = df.drop(selected_females.index).drop(selected_males.index).head(shortfall) if shortfall > 0 else pd.DataFrame()
    return pd.concat([selected_females, selected_males, filler]).sort_values(by=["總分", "職能指標總和"], ascending=[False, True])

def generate_final_list(scored_df, total_num, f_ratio, m_ratio):
    scored_df = scored_df.reset_index(drop=False)
    selected = select_by_gender_ratio(scored_df, (f_ratio, m_ratio), int(total_num))
    selected["錄取狀態"] = ["正取 " + str(i + 1) for i in range(len(selected))]

    selected_indices = selected["index"].tolist()
    waitlist = scored_df[~scored_df["index"].isin(selected_indices)].copy()
    waitlist["錄取狀態"] = ["候補 " + str(i + 1) for i in range(len(waitlist))]

    selected = selected.drop(columns="index")
    waitlist = waitlist.drop(columns="index")
    updated = pd.concat([selected, waitlist], ignore_index=True)
    return selected, waitlist, updated, updated

def export_excel_file(selected_df, waitlist_df, course_name="課程名單"):
    try:
        safe_name = re.sub(r'[\\/*?:"<>|]', "_", course_name)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx", prefix=safe_name + "_") as tmp_file:
            with pd.ExcelWriter(tmp_file.name, engine='openpyxl') as writer:
                selected_df.to_excel(writer, index=False, sheet_name="正取名單")
                waitlist_df.to_excel(writer, index=False, sheet_name="候補名單")
        return tmp_file.name, f"🎉 匯出成功：{os.path.basename(tmp_file.name)}"
    except Exception as e:
        return None, f"❌ 匯出發生錯誤：{e}"

def check_constraints_before_selection(enrolled_students, scored_df, total_num, f_ratio, m_ratio):
    log_msgs = []
    df = pd.DataFrame(enrolled_students)
    df["電子信箱"] = df["email"].fillna("NaN")
    df["姓名"] = df["userName"].fillna("NaN")
    df["key"] = df["姓名"] + "_" + df["電子信箱"]

    duplicated = df[df.duplicated("key", keep=False)]
    missing_email = df[df["電子信箱"].isin(["", "NaN", None])]
    missing_name = df[df["姓名"].isin(["", "NaN", None])]

    if not missing_email.empty:
        log_msgs.append(f"⚠️ 有 {len(missing_email)} 筆缺少 email")
    if not missing_name.empty:
        log_msgs.append(f"⚠️ 有 {len(missing_name)} 筆缺少姓名")
    if not duplicated.empty:
        log_msgs.append(f"⚠️ 有 {len(duplicated)} 筆重複報名（姓名+email）")

    male_count = df[df["gender"] == "男"].shape[0]
    female_count = df[df["gender"] == "女"].shape[0]
    total_count = len(df)

    expected_female = int((f_ratio / (f_ratio + m_ratio)) * total_num)
    expected_male = total_num - expected_female

    critical_errors = []
    if expected_male > male_count:
        critical_errors.append(f"❌ 正取男性 {expected_male} > 報名男性 {male_count}")
    if expected_female > female_count:
        critical_errors.append(f"❌ 正取女性 {expected_female} > 報名女性 {female_count}")
    if total_num > total_count:
        critical_errors.append(f"❌ 正取總人數 {total_num} > 報名總人數 {total_count}")

    all_logs = log_msgs + critical_errors
    return "\n".join(all_logs), len(critical_errors) == 0

def precheck_constraints(enrolled_students, scored_df, total_num, f_ratio, m_ratio):
    log_text, passed = check_constraints_before_selection(
        enrolled_students, scored_df, total_num, f_ratio, m_ratio
    )
    return log_text, gr.update(interactive=passed)

def compute_scores_and_explanations(course_skills, student_df, enrolled_list, blacklist, remote_keywords, island_keywords):
    enrolled_df = pd.DataFrame(enrolled_list)
    results = []

    student_df["電子信箱"] = student_df["電子信箱"].fillna("NaN").astype(str)
    student_df["姓名"] = student_df["姓名"].fillna("NaN").astype(str)
    all_skill_columns = student_df.columns.difference(["姓名", "電子信箱"])

    for _, row in enrolled_df.iterrows():
        name = row.get("userName", "NaN")
        email = row.get("email", "NaN")
        gender = row.get("gender", "")
        organ = row.get("organ", "")
        phone = row.get("phone", "")
        mobile = row.get("mobile", "")

        match = student_df[(student_df["姓名"] == name) & (student_df["電子信箱"] == email)]
        if match.empty:
            skill_status = {skill: 0 for skill in course_skills}
            total_skills = 0
        else:
            skill_status = {skill: match.iloc[0].get(skill, 0) for skill in course_skills}
            total_skills = match[all_skill_columns].iloc[0].sum()

        lacking_skills = [skill for skill, val in skill_status.items() if val == 0]
        score1 = len(lacking_skills) * 4

        score2 = 0
        region_score = []

        if (any(k in organ for k in remote_keywords) or
            check_prefix(remote_area_prefixes, phone) or
            check_prefix(remote_area_prefixes, mobile)):
            score2 += 3
            region_score.append("住偏遠地區 → +3 分")

        if (any(k in organ for k in island_keywords) or
            check_prefix(island_area_prefixes, phone) or
            check_prefix(island_area_prefixes, mobile)):
            score2 += 5
            region_score.append("住離島地區 → +5 分")

        score3 = -3 if email in blacklist else 0
        total_score = score1 + score2 + score3

        explain_parts = []
        if lacking_skills:
            explain_parts.append(f"缺 {len(lacking_skills)} 項職能（{'、'.join(lacking_skills)}）")
        else:
            explain_parts.append("已具備課程所有職能")
        if region_score:
            explain_parts.extend(region_score)
        if score3 < 0:
            explain_parts.append("黑名單報名者 → 扣 3 分")

        explanation = "，".join(explain_parts) + f" → 共得 {total_score} 分"

        results.append({
            "姓名": name,
            "電子信箱": email,
            "性別": gender,
            "服務單位": organ,
            "職能指標總和": total_skills,
            "總分": total_score,
            "說明": explanation,
            "錄取狀態": "未錄取"
        })

    df = pd.DataFrame(results)
    df.insert(0, "流水號", range(1, len(df) + 1))
    return df.sort_values(by=["總分", "職能指標總和"], ascending=[False, True])

# === Gradio UI ===
def setup_gradio_interface():
    with gr.Blocks(title="課程報名與職能推薦分析") as demo:
        gr.Markdown("## 📥 上傳報名名單與學員職能指標")

        with gr.Row():
            enrolled_file = gr.File(label="上傳：報名名單 CSV", file_types=[".csv"])
            competency_file = gr.File(label="上傳：學員職能指標.xlsx", file_types=[".xlsx"])

        enroll_log = gr.Text(label="📋 報名資訊 Log", interactive=False)

        gr.Markdown("### 🧠 請輸入課程需具備的職能指標（最多三項）")
        with gr.Row():
            skill1 = gr.Textbox(label="職能指標 1", placeholder="例如：資料管理")
            skill2 = gr.Textbox(label="職能指標 2", placeholder="例如：資訊政策與新知")
            skill3 = gr.Textbox(label="職能指標 3", placeholder="可留空")

        analyze_btn = gr.Button("🧮 分析職能推薦分數")
        scored_table = gr.Dataframe(label="📊 個別學員推薦說明", wrap=True)

        with gr.Row():
            total_number = gr.Number(label="正取人數", value=30)
            male_ratio = gr.Number(label="男性人數", value=20)
            female_ratio = gr.Number(label="女性人數", value=10)

        check_btn = gr.Button("🛡️ 資料檢查")
        log_output = gr.Textbox(label="🪵 Log 訊息", lines=6, interactive=False)
        select_btn = gr.Button("✅ 產生正取與候補名單", interactive=False)
        final_selection = gr.Dataframe(label="🎉 正取名單")
        waitlist_selection = gr.Dataframe(label="🕓 候補名單")

        export_btn = gr.Button("⬇️ 匯出 Excel（含正取/候補）")
        file_output = gr.File(label="下載 Excel 檔案")
        export_log_output = gr.Textbox(label="📤 匯出狀態 Log", lines=2, interactive=False)

        scored_result_state = gr.State()
        enrolled_students_state = gr.State()
        course_name_state = gr.State()

        def load_enrolled_students_from_csv(file):
            if file is None:
                return [], "", ""
            df = pd.read_csv(file)
            df["姓名"] = df.get("姓名", "").fillna("NaN")
            df["電子信箱"] = df.get("電子信箱", "").fillna("NaN")
            students = [
                {
                    "userName": row.get("姓名", "NaN"),
                    "email": row.get("電子信箱", "NaN"),
                    "gender": row.get("性別", ""),
                    "organ": row.get("機關名稱", ""),
                    "phone": row.get("聯絡電話", ""),
                    "mobile": row.get("聯絡手機", "")
                } for _, row in df.iterrows()
            ]
            course_name = df["課程名稱"].dropna().iloc[0] if "課程名稱" in df.columns else "課程名單"
            total_count = len(df)
            male_count = len(df[df["性別"] == "男"])
            female_count = len(df[df["性別"] == "女"])
            log_text = f"📘 課程名稱：{course_name}\n👥 報名人數：{total_count} 位\n👨 男性：{male_count} 位\n👩 女性：{female_count} 位"
            return students, log_text, course_name

        def analyze_competency(file, enrolled_students, skill1, skill2, skill3):
            if file is None or not enrolled_students:
                return pd.DataFrame(), None, ""
            student_df = pd.read_excel(file)
            gpt_course_skills = [s for s in [skill1, skill2, skill3] if s.strip() != ""]
            if not gpt_course_skills:
                return pd.DataFrame(), None, "⚠️ 請至少輸入一項職能指標"
            scored = compute_scores_and_explanations(
                course_skills=gpt_course_skills,
                student_df=student_df,
                enrolled_list=enrolled_students,
                blacklist=blacklist_names,
                remote_keywords=remote_area_keywords,
                island_keywords=island_area_keywords
            )
            return scored, scored, gr.update()

        enrolled_file.change(
            fn=load_enrolled_students_from_csv,
            inputs=[enrolled_file],
            outputs=[enrolled_students_state, enroll_log, course_name_state]
        )

        analyze_btn.click(
            fn=analyze_competency,
            inputs=[competency_file, enrolled_students_state, skill1, skill2, skill3],
            outputs=[scored_table, scored_result_state, enroll_log]
        )

        check_btn.click(
            fn=precheck_constraints,
            inputs=[enrolled_students_state, scored_result_state, total_number, female_ratio, male_ratio],
            outputs=[log_output, select_btn]
        )

        select_btn.click(
            fn=generate_final_list,
            inputs=[scored_result_state, total_number, female_ratio, male_ratio],
            outputs=[final_selection, waitlist_selection, scored_result_state, scored_table]
        )

        export_btn.click(
            fn=export_excel_file,
            inputs=[final_selection, waitlist_selection, course_name_state],
            outputs=[file_output, export_log_output]
        )

        return demo

# First, try importing gradio. If it fails, attempt to install it.
try:
    import gradio as gr
except ImportError:
    import sys
    import gradio as gr

# Run the interface
if __name__ == "__main__":
    demo = setup_gradio_interface()
    port = int(os.environ.get("PORT", 7860))
    #demo.launch()
    demo.launch(server_name="0.0.0.0", server_port=port)
