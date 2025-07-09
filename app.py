import gradio as gr
import pandas as pd
import re
import tempfile
import os
import csv
from io import StringIO
import requests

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
island_area_prefixes = ["082", "0826", "0836"]

def check_prefix(prefixes, number):
    number = re.sub(r"[^0-9]", "", str(number))
    return any(number.startswith(p) for p in prefixes)

def generate_final_list(scored_df, total_num, f_count, m_count):
    if scored_df.empty or "性別" not in scored_df.columns:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    # 保持已排序的 dataframe（推薦總分高 → 職能總分低 → 報名順序早）
    females = scored_df[scored_df["性別"] == "女"]
    males = scored_df[scored_df["性別"] == "男"]

    selected_females = females.head(f_count)
    selected_males = males.head(m_count)

    selected_indices = set(selected_females.index).union(selected_males.index)
    selected = pd.concat([selected_females, selected_males]).sort_index()

    shortfall = total_num - len(selected)
    if shortfall > 0:
        filler = scored_df.drop(index=selected_indices).head(shortfall)
        selected = pd.concat([selected, filler])

    selected = selected.drop_duplicates().sort_values(by=["推薦總分", "職能總分", "報名順序"], ascending=[False, True, True])
    selected["錄取狀態"] = ["正取 " + str(i + 1) for i in range(len(selected))]

    waitlist = scored_df.drop(index=selected.index).copy()
    waitlist["錄取狀態"] = ["候補 " + str(i + 1) for i in range(len(waitlist))]

    updated = pd.concat([selected, waitlist], ignore_index=True)

    return selected, waitlist, updated, updated

def handle_final_selection(scored_df, total_num, f_count, m_count):
    if scored_df is None or scored_df.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    return generate_final_list(scored_df, total_num, f_count, m_count)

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

def check_constraints_before_selection(enrolled_students, scored_df, total_num, f_count, m_count):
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

    critical_errors = []
    if m_count > male_count:
        critical_errors.append(f"❌ 正取男性 {m_count} > 報名男性 {male_count}")
    if f_count > female_count:
        critical_errors.append(f"❌ 正取女性 {f_count} > 報名女性 {female_count}")
    if total_num > total_count:
        critical_errors.append(f"❌ 正取總人數 {total_num} > 報名總人數 {total_count}")
    if (f_count + m_count) > total_num:
        critical_errors.append(f"❌ 男女總人數 {f_count+m_count} > 正取總人數 {total_num}")

    all_logs = log_msgs + critical_errors
    return "\n".join(all_logs), len(critical_errors) == 0

def precheck_constraints(enrolled_students, scored_df, total_num, f_count, m_count):
    log_text, passed = check_constraints_before_selection(
        enrolled_students, scored_df, total_num, f_count, m_count
    )
    return log_text, gr.update(interactive=passed)

def call_api_and_fill_skills(course_input, course_profile, course_hour):
    # 呼叫外部職能推薦 API
    url = "https://rd-ai-knowledge-navigator.onrender.com/process"
    headers = {"Content-Type": "application/json"}
    data = {
        "title": course_input,
        "content": course_profile,
        "hour": course_hour
    }

    try:
        response = requests.post(url, json=data, headers=headers, timeout=50)
        if response.status_code == 200:
            response_json = response.json()
            top_competencies = response_json.get("top_competencies", [])
            if len(top_competencies) >= 1:
                # 回傳前三項職能對應到 skill1, skill2, skill3
                return (
                    f"✅ 推薦成功：{', '.join(top_competencies[:3])}",
                    top_competencies[0] if len(top_competencies) > 0 else "",
                    top_competencies[1] if len(top_competencies) > 1 else "",
                    top_competencies[2] if len(top_competencies) > 2 else ""
                )
            else:
                return "⚠️ 無法推薦職能", "", "", ""
        else:
            return f"❌ 錯誤：{response.status_code}", "", "", ""
    except Exception as e:
        return f"❌ 錯誤：{e}", "", "", ""

def compute_scores_and_explanations(course_skills, student_df, enrolled_list, blacklist, remote_keywords, island_keywords):
    enrolled_df = pd.DataFrame(enrolled_list)
    results = []

    student_df["電子信箱"] = student_df["電子信箱"].fillna("NaN").astype(str)
    student_df["姓名"] = student_df["姓名"].fillna("NaN").astype(str)
    all_skill_columns = student_df.columns.difference(["姓名", "電子信箱"])

    for idx, row in enrolled_df.iterrows():
        name = row.get("userName", "NaN")
        email = row.get("email", "NaN")
        gender = row.get("gender", "")
        organ = str(row.get("organ", "") or "")
        phone = str(row.get("phone", "") or "")
        mobile = str(row.get("mobile", "") or "")
        order = row.get("報名順序", idx + 1)  # fallback just in case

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
            "報名順序": order,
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
    df = df.rename(columns={
        "總分": "推薦總分",
        "職能指標總和": "職能總分"
    })

    # 排序邏輯：推薦總分高 ➜ 職能總分低 ➜ 報名順序早
    df = df.sort_values(
        by=["推薦總分", "職能總分", "報名順序"],
        ascending=[False, True, True]
    )
    cols = ["報名順序"] + [col for col in df.columns if col != "報名順序"]
    df = df[cols]

    return df

def normalize_phone(text):
    if not text or pd.isna(text):
        return ""
    text = str(text).strip()
    text = re.sub(r'\s+', '', text)
    text = re.sub(r'[轉分機]+', '#', text)
    text = re.sub(r'[（(](\d{2,4})[)）](\d+)', r'\1-\2', text)
    text = re.sub(r'^(\d{2,4})(\d{6,8})$', r'\1-\2', text)
    text = re.sub(r'[^\d\-#]', '', text)
    if text.startswith("00-"):
        return ""
    text = re.sub(r'#([^\d]+)', '', text)
    if text.count("#") > 1:
        parts = text.split("#")
        text = parts[0] + "#" + parts[1]
    text = re.sub(r'^[-#]+|[-#]+$', '', text)
    return text

def fix_broken_csv_lines(file_bytes):
    raw_text = file_bytes.decode('utf-8-sig')
    lines = raw_text.splitlines()
    fixed_lines = []
    buffer = ""
    expected_col_count = None

    for line_num, line in enumerate(lines):
        candidate = buffer + " " + line if buffer else line
        try:
            row = next(csv.reader([candidate], quotechar='"'))
        except Exception as e:
            raise ValueError(f"❌ 第 {line_num+1} 行格式錯誤：{e}")
        if expected_col_count is None and len(row) > 1:
            expected_col_count = len(row)
        if len(row) < expected_col_count:
            buffer = candidate
            continue
        elif len(row) > expected_col_count:
            fixed_lines.append(candidate)
            buffer = ""
            continue
        else:
            fixed_lines.append(candidate)
            buffer = ""

    if buffer:
        fixed_lines.append(buffer)

    df = pd.read_csv(StringIO("\n".join(fixed_lines)), quotechar='"')

    if "連絡電話" in df.columns:
        df["連絡電話"] = df["連絡電話"].apply(normalize_phone)
    if "聯絡手機" in df.columns:
        df["聯絡手機"] = df["聯絡手機"].apply(normalize_phone)

    return df

def load_enrolled_students_from_csv(file):
    if file is None:
        return [], "", "", ""

    try:
        df = fix_broken_csv_lines(file)
    except Exception as e:
        return [], f"❌ 檔案處理失敗：{e}", "（未能載入課程）", ""

    # 過濾掉未填報資料
    df = df[df["狀態"] != "未填報-未填寫"].copy()

    # 欄位標準化與必要欄位處理
    df = df.rename(columns={
        "姓名": "姓名",
        "性別": "性別",
        "機關名稱": "機關名稱",
        "公務電話(含區碼與分機)": "連絡電話",
        "連絡電話(手機)": "聯絡手機",
        "公務信箱": "電子信箱",
        "名稱": "報名代碼",
        "課程名稱": "課程名稱" if "課程名稱" in df.columns else ""
    })

    for col in ["姓名", "性別", "機關名稱", "連絡電話", "聯絡手機", "電子信箱", "報名代碼"]:
        df[col] = df.get(col, "").fillna("").astype(str)

    df["報名順序"] = list(range(len(df), 0, -1))
    df = df.sort_values(by="報名順序")

    students = [
        {
            "userName": row.get("姓名", "NaN"),
            "email": row.get("電子信箱", "NaN"),
            "gender": row.get("性別", ""),
            "organ": row.get("機關名稱", ""),
            "phone": row.get("連絡電話", ""),
            "mobile": row.get("聯絡手機", "")
        } for _, row in df.iterrows()
    ]

    total_count = len(df)
    male_count = len(df[df["性別"] == "男"]) if "性別" in df.columns else 0
    female_count = len(df[df["性別"] == "女"]) if "性別" in df.columns else 0
    course_name = df["課程名稱"].dropna().iloc[0] if "課程名稱" in df.columns and not df["課程名稱"].dropna().empty else "（無課程名稱）"
    email_missing = df["電子信箱"].isin(["", "NaN"]).sum()
    email_duplicated = df["電子信箱"].duplicated().sum()

    phone_missing = 0
    if "連絡電話" in df.columns and "聯絡手機" in df.columns:
        phone_missing = df[
            (df["連絡電話"].fillna("").str.strip() == "") &
            (df["聯絡手機"].fillna("").str.strip() == "")
        ].shape[0]

    log_text = f"""📘 課程名稱：{course_name}
👥 報名人數：{total_count} 位
👨 男性：{male_count} 位
👩 女性：{female_count} 位
📧 缺漏 Email：{email_missing} 筆
📛 重複 Email：{email_duplicated} 筆
📞 缺漏電話：{phone_missing} 筆"""

    return students, log_text, course_name, course_name

def analyze_competency(file, enrolled_students, skill1, skill2, skill3):
    if file is None or not enrolled_students:
        return pd.DataFrame(), None, ""

    try:
        student_df = pd.read_excel(file.name)
    except Exception as e:
        return pd.DataFrame(), None, f"❌ 職能檔案讀取錯誤：{e}"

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

def setup_gradio_interface():
    with gr.Blocks(
        title="課程報名與職能推薦分析",
        theme = gr.themes.Origin(
            primary_hue="teal",
            secondary_hue="violet",
        )
    ) as demo:
        gr.Markdown("# 課程報名與職能推薦分析")

        with gr.Column():  # 主 Column，用於劃分 Step

            with gr.Group():
                gr.Markdown("## Step 1: 匯入報名名單與職能指標")
                gr.Markdown("📥 上傳報名名單與學員職能指標")
                with gr.Row():
                    enrolled_file = gr.File(label="上傳：報名名單 CSV", file_types=[".csv"], type="binary")
                    competency_file = gr.File(label="上傳：學員職能指標.xlsx", file_types=[".xlsx"])
                enroll_log = gr.Text(label="📋 報名資訊 Log", interactive=False)

            with gr.Group():
                gr.Markdown("## Step 2: 設定課程資訊與職能推薦")
                gr.Markdown("📚 設定課程資訊")
                with gr.Row():
                    course_title_input = gr.Textbox(label="課程名稱")
                    course_hour_input = gr.Textbox(label="課程時數")
                with gr.Row():
                    course_intro_input = gr.Textbox(label="課程簡介")
                with gr.Row():
                    get_skills_btn = gr.Button("🧠 計算職能指標")
                with gr.Row():
                    skill_recommend_log = gr.Textbox(label="推薦狀態", interactive=False)
                gr.Markdown("### 🧠 課程職能指標 (可手動調整)")
                with gr.Row():
                    skill1 = gr.Textbox(label="職能指標 1")
                    skill2 = gr.Textbox(label="職能指標 2")
                    skill3 = gr.Textbox(label="職能指標 3")

            with gr.Group():
                gr.Markdown("## Step 3: 分析職能推薦分數")
                gr.Markdown("🧮 分析職能推薦分數")
                analyze_btn = gr.Button("🧮 職能推薦分析")
                scored_table = gr.Dataframe(label="📊 個別學員推薦說明", wrap=True)

            with gr.Group():
                gr.Markdown("## Step 4: 設定錄取人數與產生名單")
                gr.Markdown("✅ 設定錄取人數與產生名單")
                with gr.Row():
                    total_number = gr.Number(label="正取總人數", value=30, precision=0)
                    female_count = gr.Number(label="女性錄取人數", value=10, precision=0)
                    male_count = gr.Number(label="男性錄取人數", value=20, precision=0)

                check_btn = gr.Button("🛡️ 資料檢查")
                log_output = gr.Textbox(label="🪵 Log 訊息", lines=6, interactive=False)
                select_btn = gr.Button("產生正取與候補名單", interactive=False)
                with gr.Row():
                    final_selection = gr.Dataframe(label="🎉 正取名單")
                    waitlist_selection = gr.Dataframe(label="🕓 候補名單")

            with gr.Group():
                gr.Markdown("## Step 5: 匯出名單")
                gr.Markdown("⬇️ 匯出名單")
                export_btn = gr.Button("匯出 Excel（含正取/候補）")
                file_output = gr.File(label="下載 Excel 檔案")
                export_log_output = gr.Textbox(label="📤 匯出狀態 Log", lines=2, interactive=False)

        # State (用於跨步驟傳遞資料)
        scored_result_state = gr.State()
        enrolled_students_state = gr.State()
        course_name_state = gr.State()

        # Events
        enrolled_file.change(
            fn=load_enrolled_students_from_csv,
            inputs=[enrolled_file],
            outputs=[
                enrolled_students_state,
                enroll_log,
                course_name_state,
                course_title_input
            ]
        )

        get_skills_btn.click(
            fn=call_api_and_fill_skills,
            inputs=[course_title_input, course_intro_input, course_hour_input],
            outputs=[skill_recommend_log, skill1, skill2, skill3]
        )

        analyze_btn.click(
            fn=analyze_competency,
            inputs=[competency_file, enrolled_students_state, skill1, skill2, skill3],
            outputs=[scored_table, scored_result_state, enroll_log]
        )

        check_btn.click(
            fn=precheck_constraints,
            inputs=[enrolled_students_state, scored_result_state, total_number, female_count, male_count],
            outputs=[log_output, select_btn]
        )

        select_btn.click(
            fn=handle_final_selection,
            inputs=[scored_result_state, total_number, female_count, male_count],
            outputs=[final_selection, waitlist_selection, scored_result_state, scored_table]
        )

        export_btn.click(
            fn=export_excel_file,
            inputs=[final_selection, waitlist_selection, course_name_state],
            outputs=[file_output, export_log_output]
        )

        return demo

try:
    import gradio as gr
except ImportError:
    import sys
    import gradio as gr

if __name__ == "__main__":
    demo = setup_gradio_interface()
    port = int(os.environ.get("PORT", 7860))
    #demo.launch()
    demo.launch(server_name="0.0.0.0", server_port=port)
