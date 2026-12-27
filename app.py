import io
import json
import os
import re
import pymupdf
import streamlit as st
from docx import Document
from docx.text.paragraph import Paragraph

st.set_page_config(
    page_title="辦案文件離線去識別化助手",
    page_icon="🛡️",
    layout="wide",
)

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_XML = "http://www.w3.org/XML/1998/namespace"
INVISIBLE_CHARS_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2060\ufeff\u00ad]+")
_T2S_CACHE = {}

# 台灣與華人常見姓氏（僅作為「本地 AI (NER) 猜測人名」的第二道過濾，不限制明確標註『姓名』的欄位）
COMMON_SURNAMES = set(
    "陳林黃張李王吳劉蔡楊許鄭謝郭洪曾邱廖賴周徐蘇葉莊呂江何蕭羅高潘簡朱鍾游彭詹胡施沈余盧梁趙顏柯翁魏孫戴范方宋鄧杜傅侯曹薛丁卓阮馬董唐溫藍蔣石古紀姚連馮歐程湯田康姜汪白鄒尤巫鐘黎涂龔嚴韓袁金童陸夏柳凃邵"
    "錢孔秦孟尹史賀顧毛郝武萬段雷錢龍史陶賀顧毛郝龔邵萬錢嚴覃武戴莫孔向湯康易常喬賴龔文龐樊蘭殷施陶洪翟安顏倪嚴牛溫蘆季俞章魯葛伍韋申尤畢聶叢焦向柳邢路岳齊沿梅莫莊辛管祝左塗谷祁時舒耿牟卜路詹關苗凌費紀靳盛童歐甄項曲成游陽裴席衛查屈鮑位覃霍翁隋植甘景薄單包司柏寧柯阮桂閔歐陽解強柴華車冉房邊辜吉饒刁瞿戚丘古米池滕晉苑鄔臧暢宮來嵺苟全褚廉簡婁蓋符奚木穆黨燕郎邸冀談姬屠連郜晏欒郁商蒙計喻揭竇遲宇敖糜鄢冷秦虞萬支柯昝管盧莫經房裘繆干解應宗丁宣賁鄧郁單杭洪包諸左石崔吉鈕龔程嵇邢滑裴陸榮翁荀羊於惠甄曲家封芮羿儲靳汲邴糜松井段富巫烏焦巴弓牧隗山谷車侯宓蓬全郗班仰秋仲伊宮寧仇欒暴甘鈄厲戎祖武符劉景詹束龍葉幸司韶郜黎薊薄印宿白懷蒲邰從鄂索咸籍賴卓藺屠蒙池喬陰鬱胥能蒼雙聞莘黨翟譚貢勞逄姬申扶堵冉宰酈雍郤璩桑桂濮牛壽通邊扈燕冀郟浦尚農溫別莊晏柴瞿閻充慕連茹習宦艾魚容向古易慎戈廖庾終暨居衡步都耿滿弘匡國文寇廣祿闕東歐殳沃利蔚越夔隆師鞏厙聶晁勾敖融冷訾辛闞那簡饒空曾毋沙乜養鞠須豐巢關蒯相查後荊紅游竺權逯蓋益桓公"
)

# 虛擬測試範例（刻意加入「虛擬貨幣」與無標題人名，方便實測過濾效果）
SAMPLE_TEXT = """【虛擬筆錄測試範例】
中華民國115年12月20日 14:30
報案人王小明（身分證字號：A123456789，出生年月日：88年8月31日，手機：0912-345-678）至本單位報案。
地    址：新北市中和區中山路一段99號
王小明稱昨日在超商門口遇到陳建宏，對方以投資虛擬貨幣為由，要求將款項匯入帳號 822-123456789012。
現場目擊證人李大華與林雅婷皆表示有看到黑色轎車（車牌 ABC-1234）駛離，另查楊二嫌涉有重嫌。
備註：王小明住在陽光國小正對面的紅色公寓，擔心後續被報復。"""

NAME_LABELS = {
    "姓名", "真實姓名", "當事人姓名", "報案人", "被害人",
    "證人", "嫌疑人", "犯嫌", "關係人", "具結人", "申請人", "聯絡人",
}
BIRTH_LABELS = {"出生年月日", "出生日期", "生日", "出生年次"}
ADDR_LABELS = {"地址", "住址", "戶籍地址", "戶籍地", "通訊地址", "現居地址", "聯絡地址", "居住地址"}
PHONE_LABELS = {"電話", "聯絡電話", "手機", "行動電話", "市話"}
ID_LABELS = {"身分證字號", "身分證號", "統一編號", "居留證字號", "證號"}
ORG_LABELS = {"服務機關", "服務部門及職稱", "服務部門", "任職單位", "服務單位"}

ALL_KNOWN_LABELS = (
    NAME_LABELS | BIRTH_LABELS | ADDR_LABELS | PHONE_LABELS | ID_LABELS | ORG_LABELS
    | {"性別", "系所別", "服務年資", "職稱", "學歷", "電子郵件", "Email", "備註", "案由", "日期", "進修人員", "機關首長", "出生", "年月日"}
)
INVALID_NAME_VALUES = {
    "男", "女", "無", "詳見附件", "詳如附件", "簽章", "蓋章", "簽名", "空白",
    "中華民國", "台灣", "臺灣", "本單位", "對方", "本人", "當事人", "報案人", "被害人", "證人", "嫌疑人", "警員",
}
NON_PERSON_SUFFIXES = (
    "市", "縣", "區", "鄉", "鎮", "村", "里", "鄰", "路", "街", "段", "巷", "弄", "號", "樓",
    "局", "隊", "所", "院", "部", "會", "署", "廳", "處", "課", "科", "組", "室", "班", "系",
    "大學", "學院", "國小", "國中", "高中", "醫院", "公司", "銀行", "超商", "商店", "公寓", "大樓", "中心", "機關", "部門",
    "幣", "元", "圓", "金", "款", "案", "罪", "法", "條", "書", "表", "單", "函", "件", "碼", "帳", "卡", "網", "站", "檔", "訊", "證", "物", "品", "機", "車",
)
NON_PERSON_SUBSTRINGS = (
    "虛擬", "貨幣", "詐欺", "詐騙", "洗錢", "投資", "匯款", "轉帳", "帳戶", "帳號", "金融", "銀行",
    "面交", "車手", "人頭", "筆錄", "報案", "偵查", "警局", "分局", "檢察", "法院", "地檢", "警察",
    "同意書", "資料", "系統", "平台", "軟體", "程式", "網站", "手機", "電話", "號碼", "時間", "日期",
    "案件", "紀錄", "證據", "照片", "截圖", "對話", "訊息", "文件", "報告", "說明", "備註", "款項", "金額",
)
TRAILING_TITLES = ("先生", "小姐", "女士", "太太", "老師", "醫師", "醫生", "警員", "偵查佐", "隊長", "分局長", "局長", "同學")
LABEL_OPTIONS = ["人名", "生日", "地址", "身分證", "手機", "市話", "電話", "Email", "帳號", "車牌", "單位", "日期", "敏感詞"]
DATE_CORE_PATTERN = r"(?:中華民國|民國)?[\s ]*\d{2,4}[\s ]*(?:年|[./-])[\s ]*\d{1,2}[\s ]*(?:月|[./-])[\s ]*\d{1,2}[\s ]*日?"
TAG_PATTERN = re.compile(r"^\[[^\[\]]+_\d+\]$")
SUSPECT_SHORTHAND_RE = re.compile(r"^[\u4e00-\u9fff][一二三四五六七八九十甲乙丙丁\d]?嫌$")

# 初始化暫存狀態
for key, default_val in {
    "raw_text_input": "",
    "custom_names_input": "",
    "custom_others_input": "",
    "source_type": None,
    "source_docx_bytes": None,
    "source_docx_name": "",
    "source_raw_text": "",
    "scan_candidates": [],
    "scan_id": 0,
    "last_mapping": {},
}.items():
    if key not in st.session_state:
        st.session_state[key] = default_val


@st.cache_resource(show_spinner="正在載入本地離線中文 AI 模型...")
def load_local_ner():
    try:
        import spacy
    except ImportError:
        return None, None, "尚未安裝 spacy，請先執行：pip install spacy opencc-python-reimplemented"

    try:
        nlp = spacy.load("zh_core_web_sm", disable=["tagger", "parser", "senter", "attribute_ruler"])
    except OSError:
        return None, None, "尚未下載中文模型，請先執行：python -m spacy download zh_core_web_sm"

    cc = None
    try:
        from opencc import OpenCC
        cc = OpenCC("t2s")
    except Exception:
        cc = None

    return nlp, cc, None


def to_simplified_same_len(text, cc):
    if cc is None:
        return text
    out = []
    for ch in text:
        mapped = _T2S_CACHE.get(ch)
        if mapped is None:
            conv = cc.convert(ch)
            mapped = conv[0] if conv else ch
            _T2S_CACHE[ch] = mapped
        out.append(mapped)
    return "".join(out)


def load_sample():
    st.session_state["raw_text_input"] = SAMPLE_TEXT
    st.session_state["custom_names_input"] = ""
    st.session_state["custom_others_input"] = ""


def parse_keywords(raw_str):
    if not raw_str.strip():
        return []
    parts = re.split(r"[,，、;\n]+", raw_str)
    return sorted({p.strip() for p in parts if p.strip()}, key=len, reverse=True)


def clean_invisible(text):
    return INVISIBLE_CHARS_RE.sub("", text or "")


def normalize_label(text):
    cleaned = clean_invisible(text)
    cleaned = re.sub(r"[（(][^（）()]*[）)]", "", cleaned)
    return re.sub(r"[\s ：:]+", "", cleaned)


def _match_label_token(norm_token, options, allow_bare_ymd=False):
    if options["smart_name"] and norm_token in NAME_LABELS:
        return "人名"
    if options["birthday"] and norm_token in BIRTH_LABELS:
        return "生日"
    if options["birthday"] and allow_bare_ymd and norm_token == "年月日":
        return "生日"
    if options["address"] and norm_token in ADDR_LABELS:
        return "地址"
    if options["phone"] and norm_token in PHONE_LABELS:
        return "電話"
    if options["id_card"] and norm_token in ID_LABELS:
        return "身分證"
    if options["org"] and norm_token in ORG_LABELS:
        return "單位"
    return None


def classify_cell_label(cell_text, options):
    full_norm = normalize_label(cell_text)
    if full_norm:
        lbl = _match_label_token(full_norm, options, allow_bare_ymd=True)
        if lbl:
            return lbl

    lines = [normalize_label(ln) for ln in re.split(r"[\r\n]+", cell_text or "")]
    for line_norm in reversed([ln for ln in lines if ln]):
        lbl = _match_label_token(line_norm, options, allow_bare_ymd=False)
        if lbl:
            return lbl

    if options["smart_name"] and any(full_norm.endswith(nl) for nl in ("姓名", "真實姓名")):
        return "人名"
    if options["birthday"] and any(full_norm.endswith(bl) for bl in ("出生年月日", "出生日期", "生日")):
        return "生日"
    if options["address"] and any(al in full_norm for al in ("戶籍地址", "通訊地址", "現居地址", "聯絡地址", "居住地址")):
        return "地址"
    return None


class TagManager:
    def __init__(self):
        self.value_to_tag = {}
        self.tag_to_value = {}
        self.label_counts = {}
        self.total_replacements = 0

    def get_tag(self, raw_val, label):
        self.total_replacements += 1
        if raw_val in self.value_to_tag:
            return self.value_to_tag[raw_val]
        self.label_counts[label] = self.label_counts.get(label, 0) + 1
        tag = f"[{label}_{self.label_counts[label]}]"
        self.value_to_tag[raw_val] = tag
        self.tag_to_value[tag] = raw_val
        return tag


def get_paragraph_segments(paragraph):
    segments = []
    t_tag = f"{{{NS_W}}}t"
    br_tag = f"{{{NS_W}}}br"
    cr_tag = f"{{{NS_W}}}cr"
    tab_tag = f"{{{NS_W}}}tab"
    del_tag = f"{{{NS_W}}}del"
    txbx_tag = f"{{{NS_W}}}txbxContent"

    def _walk(node):
        for child in node:
            tag = child.tag
            if tag in (del_tag, txbx_tag):
                continue
            if tag == t_tag:
                segments.append(("t", child, child.text or ""))
            elif tag in (br_tag, cr_tag):
                segments.append(("sep", None, "\n"))
            elif tag == tab_tag:
                segments.append(("sep", None, "\t"))
            else:
                _walk(child)

    _walk(paragraph._element)
    return segments


def get_paragraph_text(paragraph):
    return "".join(seg[2] for seg in get_paragraph_segments(paragraph))


def apply_spans_to_segments(segments, spans_with_tags):
    if not segments or not spans_with_tags:
        return

    bounds = []
    pos = 0
    for _, _, txt in segments:
        length = len(txt)
        bounds.append((pos, pos + length))
        pos += length

    for start, end, repl in reversed(spans_with_tags):
        t_indices = [
            i for i, (s, e) in enumerate(bounds)
            if s < end and e > start and segments[i][0] == "t"
        ]
        if not t_indices:
            continue

        first_t = t_indices[0]
        for idx in reversed(t_indices):
            seg_start, _ = bounds[idx]
            _, t_el, _ = segments[idx]
            cur_text = t_el.text or ""
            local_start = max(0, start - seg_start)
            local_end = min(len(cur_text), end - seg_start)
            if idx == first_t:
                new_text = cur_text[:local_start] + repl + cur_text[local_end:]
            else:
                new_text = cur_text[:local_start] + cur_text[local_end:]
            t_el.text = new_text
            if new_text and (new_text[0].isspace() or new_text[-1].isspace()):
                t_el.set(f"{{{NS_XML}}}space", "preserve")


def get_container_paragraphs_all(container_el, parent_obj):
    p_tag = f"{{{NS_W}}}p"
    tbl_tag = f"{{{NS_W}}}tbl"
    txbx_tag = f"{{{NS_W}}}txbxContent"
    found = []

    def _walk(node):
        for child in node:
            if child.tag in (tbl_tag, txbx_tag):
                continue
            if child.tag == p_tag:
                found.append(Paragraph(child, parent_obj))
            else:
                _walk(child)

    _walk(container_el)
    return found


def get_cell_text_all(cell):
    return "\n".join(get_paragraph_text(p) for p in get_container_paragraphs_all(cell._tc, cell))


def iter_all_tables(doc):
    seen_tbl = set()

    def _walk(table):
        if table._tbl in seen_tbl:
            return
        seen_tbl.add(table._tbl)
        yield table
        seen_tcs = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                for nt in cell.tables:
                    yield from _walk(nt)

    for idx, section in enumerate(doc.sections):
        for hf in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            if hf is None or (idx > 0 and hf.is_linked_to_previous):
                continue
            for t in hf.tables:
                yield from _walk(t)

    for t in doc.tables:
        yield from _walk(t)


def iter_all_paragraphs(doc):
    seen_p = set()

    def _yield_p(p):
        if p._element not in seen_p:
            seen_p.add(p._element)
            yield p

    def _walk_table(table):
        seen_tcs = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                for p in get_container_paragraphs_all(cell._tc, cell):
                    yield from _yield_p(p)
                for nt in cell.tables:
                    yield from _walk_table(nt)

    for idx, section in enumerate(doc.sections):
        for hf in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            if hf is None or (idx > 0 and hf.is_linked_to_previous):
                continue
            for p in get_container_paragraphs_all(hf._element, hf):
                yield from _yield_p(p)
            for t in hf.tables:
                yield from _walk_table(t)

    for p in get_container_paragraphs_all(doc.element.body, doc):
        yield from _yield_p(p)
    for t in doc.tables:
        yield from _walk_table(t)

    for txbx in doc.element.body.iter(f"{{{NS_W}}}txbxContent"):
        for p_el in txbx.iter(f"{{{NS_W}}}p"):
            if p_el not in seen_p:
                seen_p.add(p_el)
                yield Paragraph(p_el, doc)


def build_inline_rules(options):
    rules = []

    if options["email"]:
        rules.append(("Email", r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", 0, 1))
    if options["id_card"]:
        rules.append(("身分證", r"(?<![A-Za-z0-9])[A-Za-z][1289]\d{8}(?![A-Za-z0-9])", 0, 1))
    if options["phone"]:
        rules.append(("手機", r"(?<!\d)09\d{2}[-\s]?\d{3}[-\s]?\d{3}(?!\d)", 0, 1))
        rules.append(("市話", r"(?<!\d)(?:\(0\d{1,2}\)\s?\d{6,8}|\(0\d{1,2}\)\s?\d{3,4}[-\s]\d{4}|0\d{1,2}-\d{3,4}[-\s]?\d{3,4})(?!\d)", 0, 1))
    if options["bank"]:
        rules.append(("帳號", r"(?<!\d)(?:\d{3,4}-\d{6,14}|\d{3}-\d{3,5}-\d{3,6}|\d{10,16})(?!\d)", 0, 1))
    if options["plate"]:
        rules.append(("車牌", r"(?<![A-Za-z0-9])(?:[A-Z]{2,3}-\d{4}|\d{4}-[A-Z0-9]{2})(?![A-Za-z0-9])", 0, 1))

    if options["birthday"]:
        rules.append((
            "生日",
            rf"(?:出生[\s ]*年?月?日?|生日|出生日期|年月日)[\s ]*[：:\|｜][\s ]*({DATE_CORE_PATTERN})",
            1,
            1,
        ))
        rules.append((
            "生日",
            rf"(?:出生[\s ]*年月日|出生日期|生日)[\s ]+({DATE_CORE_PATTERN})",
            1,
            1,
        ))

    if options["smart_name"]:
        rules.append((
            "人名",
            r"(?:真實姓名|當事人姓名|姓[\s ]*名|報案人|被害人|證人|嫌疑人|犯嫌|關係人|具結人|申請人|聯絡人)[\s ]*[：:\|｜][\s ]*([\u4e00-\u9fff·•]{2,4})",
            1,
            1,
        ))

    if options["address"]:
        rules.append((
            "地址",
            r"(?:戶籍地址|通訊地址|現居地址|聯絡地址|居住地址|地[\s ]*址|住[\s ]*址|戶籍地|現居地)[\s ]*[：:\|｜][\s ]*([^\n\r；;]+?)(?=[  ]{2,}|[；;\n\r]|$)",
            1,
            1,
        ))

    if options["org"]:
        rules.append((
            "單位",
            r"(?:服務機關|服務部門及職稱|服務部門|任職單位|服務單位)[\s ]*[：:\|｜][\s ]*([^\n\r；;]+?)(?=[  ]{2,}|[；;\n\r]|$)",
            1,
            1,
        ))

    if options["all_dates"]:
        rules.append((
            "日期",
            r"(?:中華民國|民國)?[\s ]*\d{2,4}[\s ]*年[\s ]*(?:0?[1-9]|1[0-2])[\s ]*月[\s ]*(?:0?[1-9]|[12]\d|3[01])[\s ]*日",
            0,
            2,
        ))
        rules.append((
            "日期",
            r"(?:19|20)\d{2}[./-](?:0?[1-9]|1[0-2])[./-](?:0?[1-9]|[12]\d|3[01])",
            0,
            2,
        ))

    return rules


def _is_label_only_cell(cell_text):
    full_norm = normalize_label(cell_text)
    if full_norm in ALL_KNOWN_LABELS:
        return True
    lines = [normalize_label(ln) for ln in re.split(r"[\r\n]+", cell_text or "")]
    non_empty = [ln for ln in lines if ln]
    return bool(non_empty) and all(ln in ALL_KNOWN_LABELS for ln in non_empty)


def discover_from_tables(doc, options, found_map):
    for table in iter_all_tables(doc):
        for row in table.rows:
            seen_tcs = set()
            uniq_cells = []
            for cell in row.cells:
                if cell._tc not in seen_tcs:
                    seen_tcs.add(cell._tc)
                    uniq_cells.append(cell)

            for i in range(len(uniq_cells) - 1):
                key_raw = get_cell_text_all(uniq_cells[i])
                label = classify_cell_label(key_raw, options)
                if not label:
                    continue

                next_cell = None
                next_raw = ""
                for j in range(i + 1, len(uniq_cells)):
                    cand_raw = get_cell_text_all(uniq_cells[j])
                    if normalize_label(cand_raw):
                        next_cell = uniq_cells[j]
                        next_raw = cand_raw
                        break

                if next_cell is None or _is_label_only_cell(next_raw):
                    continue

                if label == "生日" and normalize_label(key_raw) == "年月日":
                    if not re.match(rf"^{DATE_CORE_PATTERN}$", clean_invisible(next_raw).strip()):
                        continue

                for p in get_container_paragraphs_all(next_cell._tc, next_cell):
                    val = get_paragraph_text(p).strip()
                    val_clean = clean_invisible(val).strip()
                    if not val_clean or TAG_PATTERN.match(val_clean):
                        continue
                    if label == "人名" and (len(val_clean) < 2 or len(val_clean) > 15 or val_clean in INVALID_NAME_VALUES):
                        continue
                    if label == "單位" and len(val_clean) < 2:
                        continue
                    found_map.setdefault(val, (label, "表格欄位規則"))


def discover_from_rules(text, rules, found_map):
    """用固定規則掃描所有符合項目（身分證、手機、地址、生日、行內姓名等）"""
    candidates = []
    for label, pattern, group_idx, prio in rules:
        for m in re.finditer(pattern, text):
            s, e = m.span(group_idx)
            raw_slice = text[s:e]
            val = raw_slice.strip()
            val_clean = clean_invisible(val).strip()
            if not val_clean or TAG_PATTERN.match(val_clean):
                continue
            if label == "人名" and (len(val_clean) < 2 or len(val_clean) > 15 or val_clean in INVALID_NAME_VALUES):
                continue
            lead_ws = len(raw_slice) - len(raw_slice.lstrip())
            s += lead_ws
            e = s + len(val)
            candidates.append((s, e, val, label, prio))

    candidates.sort(key=lambda x: (x[4], x[0], -(x[1] - x[0])))
    chosen = []
    for s, e, val, label, _ in candidates:
        if any(not (e <= cs or s >= ce) for cs, ce, _, _ in chosen):
            continue
        chosen.append((s, e, val, label))
        found_map.setdefault(val, (label, "Python 固定規則"))


def discover_from_ner(text, nlp, cc, options, found_map):
    """使用本地離線 spaCy 中文模型偵測無標題人名，並加上「姓氏開頭＋領域黑名單」雙重過濾"""
    if nlp is None or not text or not text.strip():
        return

    for line in text.splitlines():
        if not line.strip():
            continue
        simp_line = to_simplified_same_len(line, cc)
        doc = nlp(simp_line)
        for ent in doc.ents:
            if ent.label_ != "PERSON":
                continue
            orig_val = line[ent.start_char : ent.end_char].strip()
            for suffix in TRAILING_TITLES:
                if orig_val.endswith(suffix) and len(orig_val) - len(suffix) >= 2:
                    orig_val = orig_val[: -len(suffix)]
                    break

            val_clean = clean_invisible(orig_val).strip()
            if not val_clean or TAG_PATTERN.match(val_clean):
                continue
            if len(val_clean) < 2 or len(val_clean) > 6:
                continue
            if re.search(r"[\d\s，。、；：！？（）()\[\]「」『』/|\\]", val_clean):
                continue
            if val_clean in ALL_KNOWN_LABELS or val_clean in INVALID_NAME_VALUES:
                continue
            if any(val_clean.endswith(suf) for suf in NON_PERSON_SUFFIXES):
                continue
            if any(sub in val_clean for sub in NON_PERSON_SUBSTRINGS):
                continue

            # 處理「楊二嫌 / 王嫌」這類警政犯嫌簡稱
            if SUSPECT_SHORTHAND_RE.match(val_clean):
                if options["mask_suspect_shorthand"]:
                    found_map.setdefault(orig_val, ("人名", "本地 AI (犯嫌簡稱)"))
                continue
            if val_clean.endswith("嫌"):
                continue

            # 嚴格模式：本地 AI 猜出來的人名必須是常見中文姓氏開頭（大幅消除「擬貨幣」這類誤判）
            if options["ner_strict_surname"]:
                if re.fullmatch(r"[\u4e00-\u9fff]+", val_clean):
                    if len(val_clean) > 4 or val_clean[0] not in COMMON_SURNAMES:
                        continue

            found_map.setdefault(orig_val, ("人名", "本地 AI (NER)"))


def scan_document(source_type, docx_bytes, raw_text, custom_names, custom_others, options, nlp, cc):
    """步驟 1：掃描整份文件，產出待人類勾選審核的候選清單"""
    found_map = {}

    for kw in custom_names:
        found_map[kw] = ("人名", "人工補充")
    for kw in custom_others:
        found_map.setdefault(kw, ("敏感詞", "人工補充"))

    rules = build_inline_rules(options)

    if source_type == "docx" and docx_bytes is not None:
        doc = Document(io.BytesIO(docx_bytes))
        discover_from_tables(doc, options, found_map)
        for p in iter_all_paragraphs(doc):
            full_text = get_paragraph_text(p)
            if full_text.strip():
                discover_from_rules(full_text, rules, found_map)
                if options["ner_name"]:
                    discover_from_ner(full_text, nlp, cc, options, found_map)
    else:
        discover_from_rules(raw_text, rules, found_map)
        if options["ner_name"]:
            discover_from_ner(raw_text, nlp, cc, options, found_map)

    return [
        {"遮蔽": True, "原始內容": val, "類型": lbl, "偵測來源": src}
        for val, (lbl, src) in found_map.items()
    ]


def extract_text_from_docx_obj(doc):
    chunks = []
    for p in iter_all_paragraphs(doc):
        txt = get_paragraph_text(p)
        if txt.strip():
            chunks.append(txt)
    return "\n".join(chunks)


def extract_text_from_docx(file_bytes):
    return extract_text_from_docx_obj(Document(io.BytesIO(file_bytes)))


def extract_text_from_pdf(file_bytes):
    pdf = pymupdf.open(stream=file_bytes, filetype="pdf")
    pages = []
    for idx, page in enumerate(pdf, start=1):
        text = page.get_text("text").strip()
        if text:
            pages.append(f"--- 第 {idx} 頁 ---\n{text}")
    pdf.close()
    return "\n\n".join(pages)


def build_approved_dict(edited_rows):
    """從人工審核後的勾選表，取出所有已打勾的有效項目"""
    approved = {}
    for row in edited_rows:
        if not row.get("遮蔽"):
            continue
        val = (row.get("原始內容") or "").strip()
        if not val or TAG_PATTERN.match(val):
            continue
        lbl = (row.get("類型") or "敏感詞").strip() or "敏感詞"
        approved[val] = lbl
    return approved


def apply_approved_masking(source_type, docx_bytes, raw_text, approved_dict):
    """步驟 3：僅針對「人類確認打勾的項目」執行精確替換，保證 100% 符合勾選結果"""
    tag_mgr = TagManager()
    if not approved_dict:
        if source_type == "docx" and docx_bytes is not None:
            return docx_bytes, extract_text_from_docx(docx_bytes), {}, 0
        return None, raw_text, {}, 0

    sorted_vals = sorted(approved_dict.keys(), key=len, reverse=True)
    pattern = re.compile("|".join(re.escape(v) for v in sorted_vals))

    if source_type == "docx" and docx_bytes is not None:
        doc = Document(io.BytesIO(docx_bytes))
        for p in iter_all_paragraphs(doc):
            segments = get_paragraph_segments(p)
            if not segments:
                continue
            full_text = "".join(seg[2] for seg in segments)
            if not full_text.strip():
                continue
            spans_with_tags = []
            for m in pattern.finditer(full_text):
                val = m.group(0)
                tag = tag_mgr.get_tag(val, approved_dict[val])
                spans_with_tags.append((m.start(), m.end(), tag))
            if spans_with_tags:
                apply_spans_to_segments(segments, spans_with_tags)

        out_buf = io.BytesIO()
        doc.save(out_buf)
        masked_bytes = out_buf.getvalue()
        preview_txt = extract_text_from_docx_obj(doc)
        return masked_bytes, preview_txt, tag_mgr.tag_to_value, tag_mgr.total_replacements

    # 純文字或 PDF 抽出文字
    parts = []
    cursor = 0
    for m in pattern.finditer(raw_text):
        parts.append(raw_text[cursor : m.start()])
        val = m.group(0)
        parts.append(tag_mgr.get_tag(val, approved_dict[val]))
        cursor = m.end()
    parts.append(raw_text[cursor:])
    return None, "".join(parts), tag_mgr.tag_to_value, tag_mgr.total_replacements


def restore_text(masked_summary, tag_to_value):
    restored = masked_summary
    for tag in sorted(tag_to_value.keys(), key=len, reverse=True):
        restored = restored.replace(tag, tag_to_value[tag])
    return restored


# ================= 網頁介面 =================
st.title("🛡️ 辦案文件離線去識別化助手")
st.caption("SDG 16 專題原型 ｜ Python 固定規則 ＋ 本地離線 AI (NER) ＋ 人類一鍵勾選覆核，確保零誤遮、零外洩。")

st.warning(
    "⚠️ **隱私提醒**：若您正在瀏覽線上公開展示版，請**切勿上傳或貼上真實個資**，僅使用虛擬測試資料。"
    "表單中的簽章圖檔或 Word 檔案屬性（作者欄位）不會被文字規則遮蔽，正式使用前請務必人工確認。"
)

nlp_model, opencc_conv, ner_error = load_local_ner()

with st.sidebar:
    st.header("1️⃣ 本地 AI 語意偵測（免標題抓人名）")
    if ner_error:
        st.error(ner_error)
        opt_ner_name = st.checkbox("本地 AI 自動偵測無標題人名 (NER)", value=False, disabled=True)
    else:
        st.success("✅ 本地離線 AI 模型（spaCy 中文 NER）已就緒")
        opt_ner_name = st.checkbox("本地 AI 自動偵測無標題人名 (NER)", value=True)

    opt_ner_strict = st.checkbox(
        "啟用姓氏開頭過濾（大幅減少如「擬貨幣」的誤判）",
        value=True,
        disabled=not opt_ner_name,
    )
    opt_suspect_shorthand = st.checkbox(
        "同時遮蔽「楊二嫌／王嫌」等帶姓氏的犯嫌簡稱",
        value=False,
        disabled=not opt_ner_name,
    )

    st.divider()
    st.header("2️⃣ Python 固定規則")
    opt_smart_name = st.checkbox("表格／行內欄位：姓名", value=True)
    opt_birthday = st.checkbox("表格／行內欄位：出生年月日／生日", value=True)
    opt_address = st.checkbox("表格／行內欄位：地址／住址", value=True)
    opt_id = st.checkbox("身分證／居留證字號", value=True)
    opt_phone = st.checkbox("手機與市話號碼", value=True)
    opt_email = st.checkbox("電子郵件（Email）", value=True)
    opt_bank = st.checkbox("銀行帳號／長數字", value=True)
    opt_plate = st.checkbox("汽機車牌號碼", value=True)
    opt_org = st.checkbox("服務機關／部門欄位（選用）", value=False)
    opt_all_dates = st.checkbox("所有完整日期（如表單發文日，選用）", value=False)

    st.divider()
    st.header("3️⃣ 預先補充敏感詞（選填）")
    st.caption("也可在右側「人工勾選審核表」最底下直接新增")
    custom_names_raw = st.text_area(
        "額外人名／綽號（逗號或換行分隔）",
        key="custom_names_input",
        height=70,
        placeholder="例如：阿強, 小美",
    )
    custom_others_raw = st.text_area(
        "其他敏感詞（逗號或換行分隔）",
        key="custom_others_input",
        height=70,
        placeholder="例如：陽光國小正對面的紅色公寓",
    )

col_left, col_right = st.columns(2)

with col_left:
    st.subheader("步驟 A：輸入原始文件並掃描")
    source_mode = st.radio(
        "資料來源",
        ["直接貼上文字", "上傳 Word (.docx) 或 PDF"],
        horizontal=True,
    )

    raw_text = ""
    uploaded_docx_bytes = None
    uploaded_docx_name = ""

    if source_mode == "直接貼上文字":
        st.button("載入虛擬筆錄範例（含「虛擬貨幣」與「楊二嫌」測試）", on_click=load_sample)
        raw_text = st.text_area(
            "請貼上案情文字或筆錄內容：",
            key="raw_text_input",
            height=280,
            placeholder="貼上需要去識別化的文字...",
        )
    else:
        uploaded_file = st.file_uploader(
            "上傳 .docx 或文字型 .pdf 檔案",
            type=["docx", "pdf"],
        )
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            try:
                if uploaded_file.name.lower().endswith(".docx"):
                    uploaded_docx_bytes = file_bytes
                    uploaded_docx_name = uploaded_file.name
                    raw_text = extract_text_from_docx(file_bytes)
                else:
                    raw_text = extract_text_from_pdf(file_bytes)

                if not raw_text.strip():
                    st.error("讀取不到文字內容！若這是「掃描圖片型 PDF」，目前版本僅支援可反白選字的電子檔 PDF。")
                else:
                    st.success(f"成功讀取檔案：{uploaded_file.name}（共 {len(raw_text)} 字）")
                    st.text_area("讀出的原始文字預覽：", value=raw_text, height=220, disabled=True)
            except Exception as exc:
                st.error(f"檔案讀取失敗：{exc}")

    if st.button("🔍 執行掃描與去識別化", type="primary"):
        if not raw_text.strip() and uploaded_docx_bytes is None:
            st.warning("請先輸入文字或上傳有文字內容的檔案。")
        else:
            options = {
                "ner_name": opt_ner_name,
                "ner_strict_surname": opt_ner_strict,
                "mask_suspect_shorthand": opt_suspect_shorthand,
                "smart_name": opt_smart_name,
                "birthday": opt_birthday,
                "address": opt_address,
                "id_card": opt_id,
                "phone": opt_phone,
                "email": opt_email,
                "bank": opt_bank,
                "plate": opt_plate,
                "org": opt_org,
                "all_dates": opt_all_dates,
            }
            names_list = parse_keywords(custom_names_raw)
            others_list = parse_keywords(custom_others_raw)
            s_type = "docx" if uploaded_docx_bytes is not None else "text"

            candidates = scan_document(
                s_type,
                uploaded_docx_bytes,
                raw_text,
                names_list,
                others_list,
                options,
                nlp_model,
                opencc_conv,
            )
            st.session_state["source_type"] = s_type
            st.session_state["source_docx_bytes"] = uploaded_docx_bytes
            st.session_state["source_docx_name"] = uploaded_docx_name
            st.session_state["source_raw_text"] = raw_text
            st.session_state["scan_candidates"] = candidates
            st.session_state["scan_id"] += 1

with col_right:
    st.subheader("步驟 B：人類一鍵覆核並輸出")

    if st.session_state["source_type"] is not None:
        st.caption(
            "👇 **人機協作審核表**：若發現 AI 誤抓，直接**取消勾選**即可恢復原文；"
            "若有漏抓的綽號或特徵，點表格最底下的 **`+`** 可直接新增，下方結果與 Word 檔會即時更新："
        )
        edited_rows = st.data_editor(
            st.session_state["scan_candidates"],
            key=f"review_editor_{st.session_state['scan_id']}",
            num_rows="dynamic",
            hide_index=True,
            column_config={
                "遮蔽": st.column_config.CheckboxColumn("遮蔽", default=True, width="small"),
                "原始內容": st.column_config.TextColumn("原始內容（點兩下可修改）"),
                "類型": st.column_config.SelectboxColumn("類型", options=LABEL_OPTIONS, default="人名", width="small"),
                "偵測來源": st.column_config.TextColumn("偵測來源", disabled=True, default="人工新增"),
            },
        )

        approved_dict = build_approved_dict(edited_rows)
        masked_docx_bytes, masked_text, mapping, total_count = apply_approved_masking(
            st.session_state["source_type"],
            st.session_state["source_docx_bytes"],
            st.session_state["source_raw_text"],
            approved_dict,
        )
        st.session_state["last_mapping"] = mapping

        st.success(f"目前套用 **{len(mapping)}** 筆不重複項目，共遮蔽 **{total_count}** 處。")

        if masked_docx_bytes is not None:
            stem, _ = os.path.splitext(st.session_state["source_docx_name"])
            st.download_button(
                "⬇️ 下載去識別化 Word (.docx)（保留原格式）",
                data=masked_docx_bytes,
                file_name=f"{stem}_去識別化.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )

        st.code(masked_text, language=None)

        dl_col1, dl_col2 = st.columns(2)
        with dl_col1:
            st.download_button(
                "⬇️ 下載純文字 (.txt)",
                data=masked_text,
                file_name="去識別化結果.txt",
                mime="text/plain",
            )
        with dl_col2:
            st.download_button(
                "⬇️ 下載本地對照表 (.json)",
                data=json.dumps(mapping, ensure_ascii=False, indent=2),
                file_name="代號對照表_請妥善保管.json",
                mime="application/json",
            )

        with st.expander("查看本次產出的代號對照表（僅供本機還原使用，請勿丟給 AI）", expanded=False):
            if mapping:
                st.dataframe([{"代號": k, "原始內容": v} for k, v in mapping.items()], hide_index=True)
            else:
                st.info("目前未勾選任何遮蔽項目。")
    else:
        st.info("在左側輸入資料並按下「執行掃描與去識別化」，審核表與結果會顯示在這裡。")

st.divider()
st.subheader("步驟 C：將 AI 產出的摘要一鍵還原")
st.caption("把去識別化文字交給 AI 整理摘要後，將帶有 `[人名_1]`、`[生日_1]`、`[地址_1]` 等代號的結果貼到下方，即可套用本地對照表還原。")

ai_summary = st.text_area(
    "貼上 AI 產生的摘要：",
    height=130,
    placeholder="例如：[人名_1]（[生日_1]生）於當日至本單位報案，遭[人名_2]要求匯款至[帳號_1]...",
)
if st.button("🔓 還原真實資料"):
    if not st.session_state["last_mapping"]:
        st.warning("目前沒有可用的代號對照表，請先在上方執行去識別化。")
    elif not ai_summary.strip():
        st.warning("請先貼上要還原的 AI 摘要內容。")
    else:
        restored = restore_text(ai_summary, st.session_state["last_mapping"])
        st.success("已依據目前對照表完成還原（正式歸檔前仍請人工核對內容是否正確）：")
        st.code(restored, language=None)