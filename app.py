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

HIGH_VOLTAGE_SHOCK_PATTERN = re.compile(
    r"(高圧|特高|6600V|6\.6kV|22kV|66kV|活線|受電設備|キュービクル)"
)

SEVERE_INJURY_I_PATTERN = re.compile(
    r"(高圧|特高|6600V|6\.6kV|22kV|66kV|活線|墜落|転落|足場|高所作業車|吊り荷|玉掛け|クレーン|重機|切断|骨折|失明|重症)"
)

ASSET_DAMAGE_O_PATTERN = re.compile(
    r"(溶接|溶断|切削|追加工|穴あけ.*(筐体|盤|架台|配管)|母線|主幹|PLC|I/O|インターロック|系統切替|切替試験|トリップ|停止影響)"
)

class KytItem(BaseModel):
    thought_process: str = Field(description="工程の危険源とリスク選定の根拠（該当コードの定義と照合）")
    work_step_and_crew: str = Field(description="作業手順・作業内容（入力にある操作スイッチ・担当者のみ記載し、作業員A/B等の架空名は禁止）")
    hazards: list[HazardCode] = Field(min_length=1, description="工程に実際に該当する危険源コードのみ")
    risks: list[RiskCode] = Field(min_length=1, description="工程に実際に該当するリスクコードのみ")
    countermeasure_short: str = Field(description="リスクに対する対策・対応を一言で")

class KySheetOutput(BaseModel):
    kyt_items: list[KytItem] = Field(min_length=3, max_length=10, description="作業前KYTを網羅した工程一覧（3〜10行）")
    daily_goal: str = Field(description="kyt_items全体を網羅して導出した本日の行動目標・安全宣言")

SYSTEM_INSTRUCTION = f"""
あなたは電気制御・産業設備工事の安全管理AIです。
入力された工事名称・作業内容から作業前KYT（3〜10行）を網羅的かつ厳密に作成してください。

【危険源コード定義（必ずこの対応表に従うこと）】
{HAZARD_TABLE_TEXT}

【リスクコード定義（必ずこの対応表に従うこと）】
{RISK_TABLE_TEXT}

厳格な制約:
1. 入力に含まれる作業要素（準備・設置、ドリル・穴あけ・固定、配線・結線・復電確認など）を省略せず、3〜4行程度に分解すること。
   - 屋外照明・壁掛け・アンカー・ビス止め等の工事では、ドリル穴あけ・器具固定の工程を必ず独立させること。
   - 電源線の結線・配線固定と復電・点灯確認は別行にせず1工程にまとめること。
   - 復電・点灯確認を行う場合は、高圧や大規模設備でない限り「退避」ではなく、端子カバー確認・声かけ・指差確認を優先すること（㉑5S不足を無理に付けない）。
2. 工程に存在しない危険源・リスクは絶対に選ばないこと。
   - 脚立・高所作業があるなら ② を優先し、火気・可燃物の記載がないのに ① を選ばないこと。
   - 薬品・薬液の記載がないのに ⑧ を選ばないこと。
   - 油圧装置の記載がないのに ⑩ を選ばないこと。
   - 電動工具・ドリル・カッター等の刃物/回転部がある場合は ③ や ⑥ を検討し、無関係なコードは外すこと。
   - 配線・通電・照明結線がある場合は ④ を検討し、D（感電）は高圧・特高・活線など重大な感電リスクがある場合を優先すること。
3. リスク O（破損・故障・生産阻害）は「既存設備・既設配線・稼働中ラインに直接加工・割り込み・切替を行い、故障や停止させる恐れがあるとき」のみ選ぶこと。
   - 空きブレーカからの分岐配線、新規照明の増設、単なる結線・復電・点灯確認では原則選ばないこと。
4. リスク I（重症・骨折・失明等）は重大な後遺障害や骨折・失明が現実的に想定される作業のみに限定すること。
   - 通常の低圧照明工事・脚立作業・配線結線では原則選ばず、A/C、F/G などを使うこと。
5. リスク H（死亡）は極めて危険な作業のみに限定すること。
   - 高圧/特高の活電作業、2m超の墜落・転落、酸欠・有毒ガス、爆発、重機・吊り荷との接触など、致命傷が現実的に想定される場合のみ選ぶこと。
6. work_step_and_crew は作業手順・作業内容を簡潔に記述すること。入力にない「作業員A」「作業員B」「電気主任」等の仮名・役割は絶対に追加しないこと。
7. countermeasure_short はその工程のリスクに対する対策を一言で端的に書くこと。
8. daily_goal は kyt_items の全工程の重要リスクと対策を網羅した本日の行動目標・安全宣言とすること。
"""

def normalize_time_range(raw: str) -> str:
    text = unicodedata.normalize("NFKC", raw.strip())
    text = re.sub(r"\s*[~〜～\-－—]+\s*", " ～ ", text)
    return text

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

def sanitize_ky_output(output: KySheetOutput, work_name: str, work_detail: str) -> KySheetOutput:
    combined_text = f"{work_name}\n{work_detail}"
    allow_fatal = bool(FATAL_CONTEXT_PATTERN.search(combined_text))
    allow_hv_shock = bool(HIGH_VOLTAGE_SHOCK_PATTERN.search(combined_text))
    allow_severe_i = bool(SEVERE_INJURY_I_PATTERN.search(combined_text))
    allow_asset_o = bool(ASSET_DAMAGE_O_PATTERN.search(combined_text))

    sanitized_items: list[KytItem] = []
    for item in output.kyt_items:
        step_text = item.work_step_and_crew
        step_has_fatal = allow_fatal or bool(FATAL_CONTEXT_PATTERN.search(step_text))
        step_has_hv_shock = allow_hv_shock or bool(HIGH_VOLTAGE_SHOCK_PATTERN.search(step_text))
        step_has_severe_i = allow_severe_i or bool(SEVERE_INJURY_I_PATTERN.search(step_text))
        step_has_asset_o = allow_asset_o or bool(ASSET_DAMAGE_O_PATTERN.search(step_text))

        filtered_risks = [
            k for k in item.risks
            if (k != "H" or step_has_fatal)
            and (k != "D" or step_has_hv_shock)
            and (k != "I" or step_has_severe_i)
            and (k != "O" or step_has_asset_o)
        ]
        if not filtered_risks:
            fallback_candidates: list[RiskCode] = ["A", "C", "F", "G", "S"]
            picked = [k for k in fallback_candidates if k in item.risks]
            filtered_risks = picked[:1] if picked else ["U"]
        sanitized_items.append(item.model_copy(update={"risks": filtered_risks}))

    return output.model_copy(update={"kyt_items": sanitized_items})

def generate_ky_sheet(work_name: str, work_detail: str) -> KySheetOutput:
    api_key = os.
