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
    thought_process: str = Field(description="工程の危険源とリスク選定の根拠")
    importance: ImportanceLevel = Field(description="工程の重要度（high / medium / low）")
    work_step_and_crew: str = Field(description=f"作業手順・作業内容（基本1工程1行、{MAX_STEP_CHARS}文字以内。架空名は禁止）")
    hazards: list[HazardCode] = Field(min_length=1, description="危険源コード")
    risks: list[RiskCode] = Field(min_length=1, description="リスクコード")
    countermeasure_short: str = Field(description=f"リスクに対する対策・対応（{MAX_COUNTERMEASURE_CHARS}文字以内）")


class KySheetOutput(BaseModel):
    kyt_items: list[KytItem] = Field(min_length=3, max_length=MAX_EXCEL_ROWS)
    daily_goal: str = Field(description=f"本日の行動目標（{MAX_GOAL_CHARS}文字以内）")


class AuditedRow(BaseModel):
    row_index: int = Field(description="0始まりの工程インデックス")
    issues: list[str] = Field(default_factory=list, description="検出した矛盾・不自然さ・過剰/不足の指摘")
    hazards: list[HazardCode] = Field(min_length=1, description="監査後の危険源コード")
    risks: list[RiskCode] = Field(min_length=1, description="監査後のリスクコード")
    countermeasure_short: str = Field(description=f"監査後の対策（{MAX_COUNTERMEASURE_CHARS}文字以内）")


class AuditOutput(BaseModel):
    rows: list[AuditedRow]
    daily_goal: str = Field(description=f"監査後の行動目標（{MAX_GOAL_CHARS}文字以内）")


SYSTEM_INSTRUCTION = f"""
あなたは電気制御・産業設備工事の安全管理AIです。
入力された工事名称・作業内容から作業前KYT（3〜10行、通常3〜6行）を作成してください。

【危険源コード定義】
{HAZARD_TABLE_TEXT}

【リスクコード定義】
{RISK_TABLE_TEXT}

制約:
1. 基本は1工程1行とし、架空の作業員名・役割は禁止。
2. 文字数上限を厳守（工程:{MAX_STEP_CHARS}字、対策:{MAX_COUNTERMEASURE_CHARS}字、目標:{MAX_GOAL_CHARS}字）。
3. 工程と対策に整合した危険源・リスクを選ぶこと。
4. 入力に明示されていない管理措置名（施錠管理・LOTO・札掛け等）を工程名へ勝手に追加しない。必要な場合は対策欄に収める。
"""

AUDIT_SYSTEM_INSTRUCTION = f"""
あなたは厳格なKYT監査官です。
下書きの作業前KYTを批判的にレビューし、矛盾や不自然なコード選択を指摘したうえで修正案を出してください。

【危険源コード定義】
{HAZARD_TABLE_TEXT}

【リスクコード定義】
{RISK_TABLE_TEXT}

監査チェック項目:
1. `U`（その他）・`㉜`（その他）への逃げは、具体的なコードで説明できないか再検討すること。
2. `㉘`（製品）は、対象が製品・出荷品・ロットの文脈にないのに付いていないか確認すること。
3. `Q`（品質阻害）・`O`（破損・故障・生産阻害）は、生産機・製品ライン・出荷品に直結する案件のみ許可する。屋外照明や付帯設備の単体故障・結線不良を理由に「許容範囲」と自己正当化して残すことは禁止し、対象外なら必ず除外すること。
4. `C`（墜落・落下・飛来）は、工具・部材・機材の落下や墜落の文脈があるか確認すること。切粉や粉塵だけの工程では外すこと。
5. `㉕`（確認不足）の多用を禁止する。対策欄に「確認・指差呼称」があるという理由だけで全行に付けず、物理・環境・設備側の危険源を優先し、`㉕` は確認行為そのものが支配的な行に絞ること。
6. 対策欄（保護めがね、切粉養生、検電、LOTO、足場等）と `hazards` / `risks` の因果関係が矛盾していないか確認すること。コード名は定義表どおりに表記すること（例: `A` は「転落・転倒（人）」）。
7. 根拠のない重大リスク（`H`/`I`）や重量物（`⑦`）の過大付与がないか確認すること。
8. `issues` の指摘内容と修正後の `hazards` / `risks` を必ず一致させること（指摘で外す・減らすと書いたコードを出力に残さないこと）。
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


def get_gemini_client() -> genai.Client:
    api_key = os.environ.get("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY", "")
    return genai.Client(api_key=api_key)


def generate_draft_ky_sheet(client: genai.Client, work_name: str, work_detail: str) -> KySheetOutput:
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
    return KySheetOutput.model_validate_json(resp.text)


def audit_ky_sheet(
    client: genai.Client,
    work_name: str,
    work_detail: str,
    draft: KySheetOutput,
) -> tuple[KySheetOutput, list[str]]:
    draft_lines = []
    for i, item in enumerate(draft.kyt_items):
        draft_lines.append(
            f"[{i}] 工程={item.work_step_and_crew} | 重要度={item.importance} | "
            f"危険源={','.join(item.hazards)} | リスク={','.join(item.risks)} | "
            f"対策={item.countermeasure_short}"
        )

    audit_prompt = (
        f"工事名称: {work_name}\n"
        f"工事概要: {work_detail}\n"
        f"現在の行動目標: {draft.daily_goal}\n"
        "下書き工程一覧:\n" + "\n".join(draft_lines)
    )
    resp = client.models.generate_content(
        model=MODEL_NAME,
        contents=audit_prompt,
        config=types.GenerateContentConfig(
            system_instruction=AUDIT_SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            response_schema=AuditOutput,
            temperature=0.0,
        ),
    )
    audited = AuditOutput.model_validate_json(resp.text)
    audit_map = {row.row_index: row for row in audited.rows}

    merged_items: list[KytItem] = []
    collected_issues: list[str] = []

    for i, item in enumerate(draft.kyt_items):
        row = audit_map.get(i)
        if row is None:
            merged_items.append(
                item.model_copy(
                    update={
                        "work_step_and_crew": truncate_text(item.work_step_and_crew, MAX_STEP_CHARS),
                        "countermeasure_short": truncate_text(item.countermeasure_short, MAX_COUNTERMEASURE_CHARS),
                    }
                )
            )
            continue

        for issue in row.issues:
            collected_issues.append(f"行{i + 1}: {issue}")

        merged_items.append(
            item.model_copy(
                update={
                    "work_step_and_crew": truncate_text(item.work_step_and_crew, MAX_STEP_CHARS),
                    "hazards": row.hazards,
                    "risks": row.risks,
                    "countermeasure_short": truncate_text(row.countermeasure_short, MAX_COUNTERMEASURE_CHARS),
                }
            )
        )

    selected_items = select_priority_items(merged_items, limit=MAX_EXCEL_ROWS)
    final_goal = truncate_text(audited.daily_goal or draft.daily_goal, MAX_GOAL_CHARS)
    return KySheetOutput(kyt_items=selected_items, daily_goal=final_goal), collected_issues


def generate_ky_sheet(work_name: str, work_detail: str) -> tuple[KySheetOutput, list[str]]:
    client = get_gemini_client()
    draft = generate_draft_ky_sheet(client, work_name, work_detail)
    return audit_ky_sheet(client, work_name, work_detail, draft)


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
    st.session_state.pop("ky_bundle", None)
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

if "ky_bundle" not in st.session_state:
    st.session_state["ky_bundle"] = None

if st.button("KY作成・Excel出力", type="primary"):
    if template_file is None:
        st.error("原紙Excel（.xlsx）をアップロードしてください。")
    elif not (work_name.strip() and work_date.strip() and work_time_range.strip() and work_detail.strip()):
        st.error("工事名称・作業日時・作業時間・工事概要を入力してください。")
    else:
        clean_name = work_name.strip()
        result, audit_issues = generate_ky_sheet(clean_name, work_detail.strip())
        xlsx_bytes = render_excel(
            template_bytes=template_file.getvalue(),
            work_name=clean_name,
            work_date=work_date.strip(),
            work_time_range=work_time_range.strip(),
            output=result,
        )
        st.session_state["ky_bundle"] = {
            "result": result,
            "audit_issues": audit_issues,
            "xlsx_bytes": xlsx_bytes,
            "filename": f"作業安全確認書_{clean_name}.xlsx",
        }

bundle = st.session_state.get("ky_bundle")
if bundle is not None:
    result: KySheetOutput = bundle["result"]
    audit_issues: list[str] = bundle["audit_issues"]

    st.subheader("本日の行動目標（KYT網羅）")
    st.info(result.daily_goal)

    if audit_issues:
        st.subheader("自己監査の指摘ログ")
        st.write("\n".join(f"- {msg}" for msg in audit_issues))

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

    st.download_button(
        label="作業安全確認書（.xlsx）をダウンロード",
        data=bundle["xlsx_bytes"],
        file_name=bundle["filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
