import hmac
import io
import os
import re
import unicodedata
from typing import Literal
import openpyxl
import streamlit as st
from pydantic import BaseModel, Field
from google import genai
from google.genai import types

MODEL_NAME = "gemini-3.5-flash-lite"

HazardCode = Literal[
    "①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧",
    "⑨", "⑩", "⑪", "⑫", "⑬", "⑭", "⑮", "⑯",
    "⑰", "⑱", "⑲", "⑳", "㉑", "㉒", "㉓", "㉔",
    "㉕", "㉖", "㉗", "㉘", "㉙", "㉚", "㉛", "㉜",
]

RiskCode = Literal[
    "A", "B", "C", "D", "E", "F", "G", "H",
    "I", "J", "K", "L", "M", "N", "O", "P",
    "Q", "R", "S", "T", "U",
]

ImportanceLevel = Literal["high", "medium", "low"]

HAZARD_LABELS: dict[HazardCode, str] = {
    "①": "①火気・可燃物", "②": "②高所（脚立含）", "③": "③回転物", "④": "④電気",
    "⑤": "⑤高温・高湿", "⑥": "⑥刃物", "⑦": "⑦重量物（20kg以上）", "⑧": "⑧薬品・薬液",
    "⑨": "⑨酸欠", "⑩": "⑩油圧", "⑪": "⑪暗所", "⑫": "⑫突起物",
    "⑬": "⑬開口", "⑭": "⑭天候（地震含）", "⑮": "⑮一人作業", "⑯": "⑯上下作業",
    "⑰": "⑰残圧", "⑱": "⑱液体（水・油）", "⑲": "⑲害虫", "⑳": "⑳アスベスト・粉塵",
    "㉑": "㉑５S不足", "㉒": "㉒狭所", "㉓": "㉓第３者", "㉔": "㉔重機",
    "㉕": "㉕確認不足", "㉖": "㉖横着・思い込み", "㉗": "㉗消火設備", "㉘": "㉘製品",
    "㉙": "㉙運搬・通行", "㉚": "㉚壁・床", "㉛": "㉛天候・天災", "㉜": "㉜その他",
}

RISK_LABELS: dict[RiskCode, str] = {
    "A": "A.転落・転倒（人）", "B": "B.倒壊・転倒（物）", "C": "C.墜落・落下・飛来",
    "D": "D.感電", "E": "E.火傷（薬傷含）", "F": "F.切創・切断",
    "G": "G.挟まれ・巻込まれ", "H": "H.死亡", "I": "I.重症（骨折・失明等）",
    "J": "J.火災・爆発", "K": "K.交通事故・車両接触", "L": "L.騒音・振動",
    "M": "M.熱中症・体調不良", "N": "N.健康被害（腰痛等）", "O": "O.破損・故障・生産阻害",
    "P": "P.法令違反", "Q": "Q.品質阻害", "R": "R.接触",
    "S": "S.汚損・破損", "T": "T.賠償", "U": "U.その他",
}

HAZARD_CELLS: dict[HazardCode, str] = {
    "①": "C8", "②": "E8", "③": "G8", "④": "I8", "⑤": "K8", "⑥": "M8", "⑦": "O8", "⑧": "Q8",
    "⑨": "C9", "⑩": "E9", "⑪": "G9", "⑫": "I9", "⑬": "K9", "⑭": "M9", "⑮": "O9", "⑯": "Q9",
    "⑰": "C10", "⑱": "E10", "⑲": "G10", "⑳": "I10", "㉑": "K10", "㉒": "M10", "㉓": "O10", "㉔": "Q10",
    "㉕": "C11", "㉖": "E11", "㉗": "G11", "㉘": "I11", "㉙": "K11", "㉚": "M11", "㉛": "O11", "㉜": "Q11",
}

RISK_CELLS: dict[RiskCode, str] = {
    "A": "C12", "B": "E12", "C": "G12", "D": "I12", "E": "K12", "F": "M12", "G": "O12", "H": "Q12",
    "I": "C13", "J": "E13", "K": "G13", "L": "I13", "M": "K13", "N": "M13", "O": "O13", "P": "Q13",
    "Q": "C14", "R": "E14", "S": "G14", "T": "I14", "U": "K14",
}

HAZARD_TABLE_TEXT = "\n".join(f"- {k}: {v}" for k, v in HAZARD_LABELS.items())
RISK_TABLE_TEXT = "\n".join(f"- {k}: {v}" for k, v in RISK_LABELS.items())

FATAL_CONTEXT_PATTERN = re.compile(
    r"(高圧|特高|6600V|6\.6kV|22kV|66kV|活線|墜落|転落.*2m|吊り荷|玉掛け|クレーン|重機|酸欠|硫化水素|爆発|粉塵爆発|死亡)"
)
SEVERE_INJURY_I_PATTERN = re.compile(
    r"(高圧|特高|6600V|6\.6kV|22kV|66kV|活線|墜落|転落|足場|高所作業車|吊り荷|玉掛け|クレーン|重機|切断|骨折|失明|重症)"
)
ASSET_DAMAGE_O_PATTERN = re.compile(
    r"(溶接|溶断|切削|追加工|穴あけ.*(筐体|盤|架台|配管)|母線|主幹|PLC|I/O|インターロック|系統切替|切替試験|トリップ|停止影響)"
)
HEAVY_LOAD_7_PATTERN = re.compile(
    r"(20\s*kg|25\s*kg|30\s*kg|重量物|大型照明|大型投光器|高天井照明)"
)
PROTRUSION_12_PATTERN = re.compile(
    r"(H鋼|アングル|梁|架台|突出|出っ張り|突起|ボルト残)"
)
CONFINED_22_PATTERN = re.compile(
    r"(狭所|狭隘|ピット|マンホール|槽内|ダクト内|天井裏|潜り|床下|閉所)"
)
CRITICAL_VERIFY_25_PATTERN = re.compile(
    r"(LOTO|ロックアウト|タグアウト|検電|無電圧|非常停止|インターロック|誤通電|活線|停電確認|退避確認)"
)
CONTACT_R_PATTERN = re.compile(
    r"(車両|フォークリフト|重機|台車|搬送車|通行|第三者|第３者|接触|干渉)"
)
FALL_FLY_C_PATTERN = re.compile(
    r"(高所|脚立|上下作業|吊り荷|玉掛け|クレーン|落下|墜落|飛来|天井|照明|撤去|解体|アンカー|打抜|飛散)"
)
SOIL_DAMAGE_S_PATTERN = re.compile(
    r"(汚損|汚れ|粉塵|切り粉|切粉|油|塗料|塗装|水滴|漏水|サビ|錆|変色|養生|拭き)"
)
PRODUCT_QUALITY_Q_PATTERN = re.compile(
    r"(製品品質|品質阻害|ロット|不良品|歩留|検査工程|出荷|コンタミ|異物混入)"
)

IMPORTANCE_SCORE: dict[str, int] = {
    "high": 200,
    "medium": 100,
    "low": 20,
}

RISK_PRIORITY_SCORE: dict[str, int] = {
    "H": 100, "I": 90, "D": 80, "O": 75, "C": 70, "F": 65, "G": 65,
    "A": 60, "E": 55, "J": 55, "K": 50, "R": 40, "N": 30, "S": 25,
    "L": 20, "M": 20, "P": 20, "Q": 15, "T": 10, "U": 5,
}

MAX_STEP_CHARS = 38
MAX_COUNTERMEASURE_CHARS = 28
MAX_GOAL_CHARS = 75
MAX_EXCEL_ROWS = 10


class KytItem(BaseModel):
    thought_process: str = Field(description="工程の危険源とリスク選定の根拠（該当コードの定義と照合）")
    importance: ImportanceLevel = Field(description="工程の重要度（主工程=high、通常=medium、付帯=low）")
    work_step_and_crew: str = Field(description=f"作業手順・作業内容（基本1工程1行、{MAX_STEP_CHARS}文字以内。架空名は禁止）")
    hazards: list[HazardCode] = Field(min_length=1, description="工程に実際に該当する危険源コードのみ")
    risks: list[RiskCode] = Field(min_length=1, description="工程に実際に該当するリスクコードのみ")
    countermeasure_short: str = Field(description=f"リスクに対する対策・対応（{MAX_COUNTERMEASURE_CHARS}文字以内で端的に）")


class KySheetOutput(BaseModel):
    kyt_items: list[KytItem] = Field(min_length=3, max_length=MAX_EXCEL_ROWS, description="作業前KYTを網羅した工程一覧（3〜10行）")
    daily_goal: str = Field(description=f"kyt_items全体を網羅した本日の行動目標（{MAX_GOAL_CHARS}文字以内）")


SYSTEM_INSTRUCTION = f"""
あなたは電気制御・産業設備工事の安全管理AIです。
入力された工事名称・作業内容から作業前KYT（3〜10行、通常3〜6行）を網羅的かつ厳密に作成してください。

【危険源コード定義（必ずこの対応表に従うこと）】
{HAZARD_TABLE_TEXT}

【リスクコード定義（必ずこの対応表に従うこと）】
{RISK_TABLE_TEXT}

厳格な制約:
1. 基本は1工程1行とし、異なる作業を「および」「ならびに」「と」で1行にまとめないこと。
   - 屋外照明・壁掛け・アンカー・ビス止め等の工事では、ドリル穴あけ・器具固定の工程を必ず独立させること。
   - 1行に収める例外は、同一機器の結線と直後の復電・点灯確認など、危険源が変わらない一連の作業のみに限定すること。
   - 復電・点灯確認を行う場合は、高圧や大規模設備でない限り「退避」ではなく、端子カバー確認・声かけ・指差確認を優先すること（㉑5S不足を無理に付けない）。
2. 重要度（importance）は「基本は medium、感電・墜落・挟まれ・設備停止/破損に直結する主工程は high、搬入・養生・片付け・軽微な仕上げは low」とし、行が増える場合は重要度の高い工程を選別して最大{MAX_EXCEL_ROWS}行（推奨3〜6行）に収めること。
3. 文字数上限を厳守すること。
   - work_step_and_crew: {MAX_STEP_CHARS}文字以内
   - countermeasure_short: {MAX_COUNTERMEASURE_CHARS}文字以内
   - daily_goal: {MAX_GOAL_CHARS}文字以内
4. 危険源の厳格な選定:
   - ⑦（重量物・20kg以上）: 数値・大型照明・重量物記載がある場合のみ。通常LED照明では選ばない。
   - ⑫（突起物）: H鋼・架台・ボルト突出など設備側の固定突起物限定。ドリル本体や一般穴あけでは選ばない。
   - ㉒（狭所）: 人の身体が入り姿勢制限・退避困難が生じる空間限定。盤内作業や通線だけでは選ばない。
   - ㉕（確認不足）: 誤通電・非常停止解除・LOTO不備など重大事故に直結するもの限定。通常の端子照合では選ばない。
   - 脚立・高所は ②、火気・可燃物なしに ①、薬品なしに ⑧、油圧なしに ⑩ を選ばないこと。
   - 配線・結線・ブレーカ投入・復電がある場合は ④ と D（感電）を優先すること。
5. リスクの厳格な選定:
   - C（墜落・落下・飛来）: 人へ工具・部材・破片が落ちる／飛ぶ恐れがある場面限定。手元だけの穴あけ・バリ取りでは選ばない。
   - S（汚損・破損）: 粉塵・切り粉・油・塗料・水などの付着・汚れ起因に限定。
   - O（破損・故障・生産阻害）: 既存設備・稼働ラインへの直接加工・割り込み・切替で故障や停止が起きる恐れがあるときのみ。
   - I（重症）・H（死亡）: 重大な後遺障害や致命傷が現実的に想定される作業のみ。
   - Q（品質阻害）: 製品・ロット・検査工程への影響が想定される場合のみ。一般的な設備工事や接点接続では原則選ばない。
   - R（接触）: 車両・フォークリフト・重機・台車・通行者などとの接触想定時限定。仕上げ作業では選ばない。
6. work_step_and_crew は簡潔に記述し、入力にない架空名・役割（「作業員A」「作業員B」「電気主任」等）は禁止すること。
7. daily_goal は kyt_items の全工程の重要リスクと対策を網羅した本日の行動目標・安全宣言とすること。
"""


def normalize_time_range(raw: str) -> str:
    text = unicodedata.normalize("NFKC", raw.strip())
    text = re.sub(r"\s*[~〜～\-－—]+\s*", " ～ ", text)
    return text


def truncate_text(text: str, max_chars: int) -> str:
    cleaned = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", text)).strip()
    if len(cleaned) <= max_chars:
        return cleaned
    return cleaned[: max_chars - 1].rstrip("、・ ") + "…"


def resolve_merged_cell(ws, coord: str):
    cell = ws[coord]
    if not isinstance(cell, openpyxl.cell.cell.MergedCell):
        return cell
    for rng in ws.merged_cells.ranges:
        if coord in rng:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return cell


def require_password() -> None:
    expected = os.environ.get("APP_PASSWORD") or st.secrets.get("APP_PASSWORD", "")
    if not expected:
        st.error("APP_PASSWORD が Secrets に設定されていません。管理者に確認してください。")
        st.stop()

    if st.session_state.get("authenticated"):
        return

    st.subheader("ログイン")
    with st.form("login_form"):
        pw = st.text_input("パスワード", type="password")
        submitted = st.form_submit_button("認証", type="primary")

    if submitted:
        if hmac.compare_digest(pw, expected):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("パスワードが一致しません。")

    st.stop()


def item_priority_score(item: KytItem, index: int) -> tuple[int, int]:
    imp_score = IMPORTANCE_SCORE.get(item.importance, 100)
    risk_score = max((RISK_PRIORITY_SCORE.get(r, 0) for r in item.risks), default=0)
    hazard_bonus = 10 if any(h in ("②", "③", "④", "⑥") for h in item.hazards) else 0
    return (imp_score + risk_score + hazard_bonus, -index)


def select_priority_items(items: list[KytItem], limit: int = MAX_EXCEL_ROWS) -> list[KytItem]:
    if len(items) <= limit:
        return items
    ranked = sorted(enumerate(items), key=lambda pair: item_priority_score(pair[1], pair[0]), reverse=True)
    kept_indices = sorted(idx for idx, _ in ranked[:limit])
    return [items[idx] for idx in kept_indices]


def sanitize_ky_output(output: KySheetOutput, work_name: str, work_detail: str) -> KySheetOutput:
    combined_text = f"{work_name}\n{work_detail}"
    allow_fatal = bool(FATAL_CONTEXT_PATTERN.search(combined_text))
    allow_severe_i = bool(SEVERE_INJURY_I_PATTERN.search(combined_text))
    allow_asset_o = bool(ASSET_DAMAGE_O_PATTERN.search(combined_text))
    allow_heavy_7 = bool(HEAVY_LOAD_7_PATTERN.search(combined_text))
    allow_protrusion_12 = bool(PROTRUSION_12_PATTERN.search(combined_text))
    allow_confined_22 = bool(CONFINED_22_PATTERN.search(combined_text))
    allow_verify_25 = bool(CRITICAL_VERIFY_25_PATTERN.search(combined_text))
    allow_contact_r = bool(CONTACT_R_PATTERN.search(combined_text))
    allow_fall_fly_c = bool(FALL_FLY_C_PATTERN.search(combined_text))
    allow_soil_s = bool(SOIL_DAMAGE_S_PATTERN.search(combined_text))
    allow_quality_q = bool(PRODUCT_QUALITY_Q_PATTERN.search(combined_text))

    sanitized_items: list[KytItem] = []
    for item in output.kyt_items:
        step_text = truncate_text(item.work_step_and_crew, MAX_STEP_CHARS)
        countermeasure = truncate_text(item.countermeasure_short, MAX_COUNTERMEASURE_CHARS)

        step_has_fatal = allow_fatal or bool(FATAL_CONTEXT_PATTERN.search(step_text))
        step_has_severe_i = allow_severe_i or bool(SEVERE_INJURY_I_PATTERN.search(step_text))
        step_has_asset_o = allow_asset_o or bool(ASSET_DAMAGE_O_PATTERN.search(step_text))
        step_has_heavy_7 = allow_heavy_7 or bool(HEAVY_LOAD_7_PATTERN.search(step_text))
        step_has_protrusion_12 = allow_protrusion_12 or bool(PROTRUSION_12_PATTERN.search(step_text))
        step_has_confined_22 = allow_confined_22 or bool(CONFINED_22_PATTERN.search(step_text))
        step_has_verify_25 = allow_verify_25 or bool(CRITICAL_VERIFY_25_PATTERN.search(step_text))
        step_has_contact_r = allow_contact_r or bool(CONTACT_R_PATTERN.search(step_text))
        step_has_fall_fly_c = allow_fall_fly_c or bool(FALL_FLY_C_PATTERN.search(step_text))
        step_has_soil_s = allow_soil_s or bool(SOIL_DAMAGE_S_PATTERN.search(step_text))
        step_has_quality_q = allow_quality_q or bool(PRODUCT_QUALITY_Q_PATTERN.search(step_text))

        filtered_hazards = [
            h for h in item.hazards
            if (h != "⑦" or step_has_heavy_7)
            and (h != "⑫" or step_has_protrusion_12)
            and (h != "㉒" or step_has_confined_22)
            and (h != "㉕" or step_has_verify_25)
        ]
        if not filtered_hazards:
            fallback_hazards: list[HazardCode] = ["②", "④", "③", "⑥"]
            picked_h = [h for h in fallback_hazards if h in item.hazards]
            filtered_hazards = picked_h[:1] if picked_h else ["㉜"]

        filtered_risks = [
            k for k in item.risks
            if (k != "H" or step_has_fatal)
            and (k != "I" or step_has_severe_i)
            and (k != "O" or step_has_asset_o)
            and (k != "R" or step_has_contact_r)
            and (k != "C" or step_has_fall_fly_c)
            and (k != "S" or step_has_soil_s)
            and (k != "Q" or step_has_quality_q)
        ]
        if not filtered_risks:
            fallback_candidates: list[RiskCode] = ["D", "A", "F", "G"]
            picked = [k for k in fallback_candidates if k in item.risks]
            filtered_risks = picked[:1] if picked else ["U"]

        sanitized_items.append(
            item.model_copy(
                update={
                    "work_step_and_crew": step_text,
                    "countermeasure_short": countermeasure,
                    "hazards": filtered_hazards,
                    "risks": filtered_risks,
                }
            )
        )

    selected_items = select_priority_items(sanitized_items, limit=MAX_EXCEL_ROWS)
    trimmed_goal = truncate_text(output.daily_goal, MAX_GOAL_CHARS)
    return output.model_copy(update={"kyt_items": selected_items, "daily_goal": trimmed_goal})


def generate_ky_sheet(work_name: str, work_detail: str) -> KySheetOutput:
    api_key = os.environ.get("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY", "")
    client = genai.Client(api_key=api_key)
    prompt = f"工事名称: {work_name}\n工事概要・作業内容:\n{work_detail}"
    resp = client.models.generate_content(
        model=MODEL_NAME,
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            response_schema=KySheetOutput,
            temperature=0.0,
        ),
    )
    parsed = KySheetOutput.model_validate_json(resp.text)
    return sanitize_ky_output(parsed, work_name, work_detail)


def render_excel(
    template_bytes: bytes,
    work_name: str,
    work_date: str,
    work_time_range: str,
    output: KySheetOutput,
) -> bytes:
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb.active

    resolve_merged_cell(ws, "C4").value = work_name
    resolve_merged_cell(ws, "B5").value = work_date.strip()
    resolve_merged_cell(ws, "G5").value = normalize_time_range(work_time_range)

    for idx in range(MAX_EXCEL_ROWS):
        r = 22 + idx
        for col in ("A", "B", "C", "J", "L", "N"):
            resolve_merged_cell(ws, f"{col}{r}").value = None

    used_hazards: set[HazardCode] = set()
    used_risks: set[RiskCode] = set()

    for idx, item in enumerate(output.kyt_items[:MAX_EXCEL_ROWS]):
        r = 22 + idx
        resolve_merged_cell(ws, f"C{r}").value = item.work_step_and_crew
        resolve_merged_cell(ws, f"J{r}").value = "、".join(item.hazards)
        resolve_merged_cell(ws, f"L{r}").value = "、".join(item.risks)
        resolve_merged_cell(ws, f"N{r}").value = item.countermeasure_short
        used_hazards.update(item.hazards)
        used_risks.update(item.risks)

    for h in used_hazards:
        cell = resolve_merged_cell(ws, HAZARD_CELLS[h])
        if isinstance(cell.value, str):
            cell.value = cell.value.replace("□", "☑", 1)

    for k in used_risks:
        cell = resolve_merged_cell(ws, RISK_CELLS[k])
        if isinstance(cell.value, str):
            cell.value = cell.value.replace("□", "☑", 1)

    resolve_merged_cell(ws, "D18").value = output.daily_goal

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


st.set_page_config(page_title="作業安全確認書（KY）作成AI", layout="wide")
st.title("作業安全確認書（KY）作成AI")

require_password()

if st.button("ログアウト"):
    st.session_state["authenticated"] = False
    st.rerun()

template_file = st.file_uploader("原紙Excel（.xlsx）をアップロード", type=["xlsx"])

col1, col2, col3 = st.columns([2, 1.2, 1.2])
with col1:
    work_name = st.text_input("工事名称（必須）", placeholder="例：制御盤改造および安全柵アンカー固定工事")
with col2:
    work_date = st.text_input("作業日時（必須）", placeholder="例：2026年12月22日（火）")
with col3:
    work_time_range = st.text_input("作業時間（必須）", placeholder="例：08:30 ～ 17:00")

work_detail = st.text_area(
    "工事概要・作業内容",
    placeholder="例：三相200V主幹遮断器OFF・LOTO後、端子台増設と40×40アルミフレーム安全柵（M12アンカー打設）を実施。",
    height=130,
)

if st.button("KY作成・Excel出力", type="primary"):
    if template_file is None:
        st.error("原紙Excel（.xlsx）をアップロードしてください。")
    elif not (work_name.strip() and work_date.strip() and work_time_range.strip() and work_detail.strip()):
        st.error("工事名称・作業日時・作業時間・工事概要を入力してください。")
    else:
        result = generate_ky_sheet(work_name.strip(), work_detail.strip())

        st.subheader("本日の行動目標（KYT網羅）")
        st.info(result.daily_goal)

        st.subheader("作業前KYT（開始・終了時間は非出力）")
        st.dataframe(
            [
                {
                    "重要度": item.importance,
                    "作業手順・作業内容": item.work_step_and_crew,
                    "危険源": "、".join(item.hazards),
                    "リスク": "、".join(item.risks),
                    "リスク対策・対応": item.countermeasure_short,
                }
                for item in result.kyt_items
            ],
            width="stretch",
        )

        xlsx_bytes = render_excel(
            template_bytes=template_file.getvalue(),
            work_name=work_name.strip(),
            work_date=work_date.strip(),
            work_time_range=work_time_range.strip(),
            output=result,
        )
        st.download_button(
            label="作業安全確認書（.xlsx）をダウンロード",
            data=xlsx_bytes,
            file_name=f"作業安全確認書_{work_name.strip()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
