import json
import os
import re
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
import zlib
from datetime import datetime
from io import BytesIO

import docx
import openai
import pandas as pd
import plotly.express as px
import streamlit as st
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]")

def clean_excel_df(df):
    if df is None or getattr(df, "empty", True):
        return df
    cleaned = df.copy()
    for col in cleaned.select_dtypes(include=["object", "string"]).columns:
        cleaned[col] = cleaned[col].map(
            lambda v: _ILLEGAL_XML_RE.sub("", v) if isinstance(v, str) else v
        )
    return cleaned
# ---------------------------------------------------------
# 1. 기본 설정 및 체크포인트 유틸리티
# ---------------------------------------------------------
st.set_page_config(
    page_title="귀납적 내용분석 대시보드 (Elo & Kyngäs, 2008)",
    layout="wide",
    initial_sidebar_state="expanded",
)
# ---------------------------------------------------------
# 0. 접속 비밀번호 락 (나만 열어보게 차단)
# ---------------------------------------------------------
ACCESS_PASSCODE = "ds92665875!"  # 원하는 비밀번호로 변경하세요.

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("🔒 비공개 분석 대시보드 잠금")
    st.info("연구 데이터 보호를 위해 접속 비밀번호를 입력해 주세요.")
    pw_input = st.text_input("접속 비밀번호", type="password")
    if st.button("잠금 해제", type="primary"):
        if pw_input == ACCESS_PASSCODE:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("비밀번호가 일치하지 않습니다.")
    st.stop()
STATE_FILE = "inductive_analysis_checkpoint.json"

SPEAKER_PATTERN = re.compile(
    r"^\s*([가-힣A-Za-z0-9_\- ]{1,20}?)\s*[:：]\s*(.+)$"
)


def get_default_state():
    return {
        "project_title": "새 귀납적 내용분석 프로젝트",
        "ui_lang": "ko_only",  # "ko_only" (한국어 전용) | "ko_en" (한국어+영문 병기)
        "raw_filenames": [],
        "analysis_unit": "문장 단위",
        "speaker_prefix_enabled": True,
        "use_filename_as_default_speaker": True,
        "units": [],
        "immersion_memo": "",
        "total_passes": 300,
        "current_pass": 0,
        "window_size": 12,
        "checkpoint_interval": 10,
        "codes": [],
        "pass_history": [],
        "categorization": None,
        "report_draft_md": "",
        "last_saved": None,
    }


def save_checkpoint(state):
    state["last_saved"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def load_checkpoint():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return None


if "state" not in st.session_state:
    saved = load_checkpoint()
    st.session_state.state = saved if saved else get_default_state()

state = st.session_state.state
if "ui_lang" not in state:
    state["ui_lang"] = "ko_only"


def L(ko_text, ko_en_text):
    """선택된 언어 모드에 따라 순수 한국어 또는 한·영 병기 텍스트 반환"""
    return ko_text if state.get("ui_lang", "ko_only") == "ko_only" else ko_en_text


# ---------------------------------------------------------
# 2. 파일 읽기 및 화자 구분·분석 단위 분할 (1단계: 준비)
# ---------------------------------------------------------
def extract_text_from_hwpx(file_bytes_io):
    texts = []
    with zipfile.ZipFile(file_bytes_io, "r") as zf:
        section_files = sorted(
            [
                name
                for name in zf.namelist()
                if name.startswith("Contents/section") and name.endswith(".xml")
            ]
        )
        for sec_file in section_files:
            xml_content = zf.read(sec_file)
            root = ET.fromstring(xml_content)
            for elem in root.iter():
                if elem.tag.endswith("}t") or elem.tag == "t":
                    if elem.text and elem.text.strip():
                        texts.append(elem.text.strip())
    return "\n".join(texts)


def extract_text_from_hwp(file_bytes_io):
    try:
        import olefile

        data = file_bytes_io.read()
        ole = olefile.OleFileIO(BytesIO(data))
        extracted = []

        for entry in ole.listdir(streams=True, storages=False):
            path = "/".join(entry)
            if path.startswith("BodyText/Section"):
                raw_stream = ole.openstream(entry).read()
                try:
                    decompressed = zlib.decompress(raw_stream, -15)
                except zlib.error:
                    decompressed = raw_stream

                text_chunk = decompressed.decode("utf-16le", errors="ignore")
                cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]+", " ", text_chunk)
                cleaned = re.sub(r"\s+", " ", cleaned).strip()
                if cleaned:
                    extracted.append(cleaned)

        ole.close()
        result = "\n".join(extracted).strip()
        if len(result) < 10:
            raise ValueError("HWP 본문 텍스트가 부족합니다.")
        return result
    except Exception as e:
        raise RuntimeError(
            "구형 한글(.hwp) 파일 직접 읽기에 실패했습니다. 한글 프로그램에서 [.hwpx] 또는 [.docx]로 저장 후 다시 올려주세요."
        ) from e


def extract_text_from_file(uploaded_file):
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.read()
    bio = BytesIO(raw_bytes)

    if name.endswith(".txt") or name.endswith(".md"):
        return raw_bytes.decode("utf-8", errors="ignore")
    elif name.endswith(".csv"):
        df = pd.read_csv(bio)
        return "\n".join(df.astype(str).agg(" | ".join, axis=1).tolist())
    elif name.endswith(".xlsx"):
        df = pd.read_excel(bio)
        return "\n".join(df.astype(str).agg(" | ".join, axis=1).tolist())
    elif name.endswith(".docx"):
        doc = docx.Document(bio)
        return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    elif name.endswith(".hwpx"):
        return extract_text_from_hwpx(bio)
    elif name.endswith(".hwp"):
        return extract_text_from_hwp(bio)
    return ""


def split_into_units_multi(
    file_entries,
    unit_type="문장 단위",
    detect_speaker=True,
    use_filename_as_default_speaker=True,
):
    units = []
    idx = 1

    for fname, raw_text in file_entries:
        text = (raw_text or "").strip()
        if not text:
            continue

        base_name = os.path.splitext(fname)[0].strip()
        current_speaker = base_name if use_filename_as_default_speaker else "미상"
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

        for line in lines:
            body = line
            if detect_speaker:
                m = SPEAKER_PATTERN.match(line)
                if m:
                    current_speaker = m.group(1).strip()
                    body = m.group(2).strip()

            if not body:
                continue

            if unit_type == "문단 단위":
                chunks = [body]
            else:
                chunks = [
                    s.strip()
                    for s in re.split(r"(?<=[.!?。])\s+", body)
                    if len(s.strip()) > 2
                ]
                if not chunks:
                    chunks = [body]

            for ch in chunks:
                units.append(
                    {
                        "id": f"U-{idx:04d}",
                        "source_file": fname,
                        "speaker": current_speaker,
                        "text": ch,
                    }
                )
                idx += 1

    return units


# ---------------------------------------------------------
# 3. API 재시도 및 LLM 호출 엔진 (2단계: 조직화)
# ---------------------------------------------------------
def get_llm_client(api_key, base_url):
    return openai.OpenAI(
        api_key=api_key,
        base_url=base_url.strip() if base_url and base_url.strip() else None,
    )


def call_llm_json_with_retry(
    client, model_name, system_prompt, user_prompt, temperature=0.3, max_retries=4
):
    last_error = None
    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=temperature,
                response_format={"type": "json_object"},
            )
            content = response.choices[0].message.content
            if not content:
                raise ValueError("모델 응답이 비어 있습니다.")
            return json.loads(content)
        except Exception as e:
            last_error = e
            if attempt < max_retries - 1:
                time.sleep(2 ** (attempt + 1))
            else:
                break
    raise RuntimeError(f"재시도 {max_retries}회 후에도 실패했습니다: {last_error}")


def call_llm_text_with_retry(
    client, model_name, system_prompt, user_prompt, temperature=0.2, max_retries=4
):
    last_error = None
    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=temperature,
            )
            content = response.choices[0].message.content
            if not content:
                raise ValueError("초안 응답이 비어 있습니다.")
            return content.strip()
        except Exception as e:
            last_error = e
            if attempt < max_retries - 1:
                time.sleep(2 ** (attempt + 1))
            else:
                break
    raise RuntimeError(f"초안 생성 재시도 {max_retries}회 후 실패했습니다: {last_error}")


def get_pass_phase(pass_num, total_passes):
    ratio = pass_num / max(total_passes, 1)
    if ratio <= 0.34:
        return "1단계(개방 코딩: 핵심 의미 발굴)"
    elif ratio <= 0.67:
        return "2단계(누락 탐색: 미포착 맥락·예외 사례 발굴)"
    else:
        return "3단계(정교화·검증: 경계 사례 확인 및 포화 점검)"


def run_single_scan_pass(
    client, model_name, pass_num, total_passes, units, existing_codes, window_size
):
    phase = get_pass_phase(pass_num, total_passes)
    total_u = len(units)
    if total_u <= window_size:
        sampled_units = units
    else:
        stride = max(1, window_size // 2)
        start_idx = ((pass_num - 1) * stride) % max(1, total_u - window_size + 1)
        sampled_units = units[start_idx : start_idx + window_size]

    excerpt = "\n".join(
        [
            f"[{u['id']} | 파일:{u.get('source_file', '')} | 화자:{u.get('speaker', '미상')}] {u['text']}"
            for u in sampled_units
        ]
    )
    existing_code_names = [c["code"] for c in existing_codes[-60:]]

    system_prompt = """당신은 스포츠사회학 및 스포츠심리학 박사 학위를 보유한 질적 연구자이자 Elo와 Kyngäs(2008)의 귀납적 내용분석 전문가입니다.

[개방 코딩 학술 기준]
1. 모든 코드명은 자연스럽고 정교한 한국어 학술 용어(예: 정체성 협상, 구조적 제약, 역할 갈등, 내재적 동기, 자기효능감, 정서 조절, 대처 전략, 문화적 규범 등)를 사용해 간결한 명사구로 도출하십시오. 불필요한 영어 단어는 섞지 마십시오.
2. 대상이나 현상을 일방적으로 옹호하거나 긍정적으로 미화하지 말고, 갈등·한계·긴장·양면성을 포함한 객관적이고 중립적인 분석 관점을 유지하십시오.
3. 중복되거나 모호한 수식어는 배제하고, 원자료 진술에 직접 근거한 핵심 의미만 추출하십시오.
4. 반드시 유효한 JSON 형식으로만 응답하십시오."""

    user_prompt = f"""
현재 검토 회차: {pass_num} / {total_passes}
현재 분석 초점: {phase}

[기존 코드 일부]
{json.dumps(existing_code_names, ensure_ascii=False)}

[검토 대상 원자료 구간]
{excerpt}

지시사항:
1. 현재 분석 초점과 스포츠사회학·스포츠심리학 관점에 맞춰 의미 있는 초기 코드(한국어 명사구)를 1~4개 추출하세요.
2. 기존 코드와 의미가 실질적으로 동일한 항목은 중복 생성하지 말고, 미포착된 의미나 더 정확한 한국어 학술 개념화를 우선하세요.
3. 새로운 의미가 없다면 빈 배열([])을 반환하세요.

출력 JSON 스키마:
{{
  "extracted_codes": [
    {{
      "code": "중립적·학술적 한국어 핵심 코드명 (명사구)",
      "quote": "근거가 된 원문 구절",
      "unit_id": "U-0001",
      "speaker": "화자명"
    }}
  ]
}}
"""
    parsed = call_llm_json_with_retry(
        client=client,
        model_name=model_name,
        system_prompt=system_prompt,
        user_prompt=user_prompt,
        temperature=0.35,
    )
    return phase, parsed.get("extracted_codes", [])


# ---------------------------------------------------------
# 4. 고유 ID 부여 + 대량 코드 분할 범주화
# ---------------------------------------------------------
def attach_unique_ids(cat_data):
    if not isinstance(cat_data, dict):
        return {"overall_theme": "", "main_categories": []}

    for m in cat_data.get("main_categories", []):
        if not m.get("m_id"):
            m["m_id"] = f"m_{uuid.uuid4().hex[:8]}"
        for g in m.get("generic_categories", []):
            if not g.get("g_id"):
                g["g_id"] = f"g_{uuid.uuid4().hex[:8]}"
            for s in g.get("sub_categories", []):
                if not s.get("s_id"):
                    s["s_id"] = f"s_{uuid.uuid4().hex[:8]}"
                s["codes"] = list(
                    dict.fromkeys(
                        [str(c).strip() for c in s.get("codes", []) if str(c).strip()]
                    )
                )
    return cat_data


def categorize_code_chunk(client, model_name, code_chunk, chunk_idx, total_chunks):
    system_prompt = """당신은 스포츠사회학 및 스포츠심리학 박사 수준의 질적 연구 방법론 전문가입니다.
Elo와 Kyngäs(2008)의 귀납적 내용분석 절차에 따라 개방 코드를 유사의미로 묶고,
하위 범주 -> 일반 범주 -> 주범주로 추상화하십시오.

[범주화 및 개념 추천 기준]
1. 모든 범주명과 핵심 개념(core_concept), 선정 근거(rationale)는 한국어 학술 용어로 명확하고 간결하게 작성하십시오. 불필요한 영어 괄호 표기는 넣지 마십시오.
2. 현상을 긍정적으로만 해석하거나 당위적으로 옹호하지 말고, 중립적·비판적·객관적 관점에서 구조적·심리적 맥락을 균형 있게 기술하십시오.
3. 중복 설명을 피하고 핵심 개념만 가독성 있게 제시하며, 반드시 JSON 형식으로만 응답하십시오."""

    user_prompt = f"""
분할 묶음 정보: {chunk_idx} / {total_chunks}
입력 코드 목록:
{json.dumps(code_chunk, ensure_ascii=False)}

지시사항:
1. 의미가 유사한 초기 코드들을 묶어 하위 범주(sub_categories)를 구성하세요.
2. 하위 범주를 추상화해 일반 범주(generic_categories)와 주범주(main_categories)를 도출하세요.
3. 각 주범주와 일반 범주마다 핵심 개념 정의(core_concept)와 귀납적 묶음 근거(rationale)를 중립적·학술적 한국어로 작성하세요.
4. 입력된 코드가 누락 없이 범주에 포함되도록 배치하세요.

JSON 스키마:
{{
  "overall_theme": "전체 자료를 관통하는 중립적·학술적 한국어 핵심 주제",
  "main_categories": [
    {{
      "main_category": "한국어 주범주명",
      "core_concept": "주범주의 핵심 개념 요약 (중립적·학술적 한국어 서술)",
      "rationale": "범주 통합 및 추상화 근거",
      "generic_categories": [
        {{
          "generic_category": "한국어 일반 범주명",
          "core_concept": "일반 범주의 핵심 의미",
          "sub_categories": [
            {{
              "sub_category": "한국어 하위 범주명",
              "codes": ["코드명1", "코드명2"]
            }}
          ]
        }}
      ]
    }}
  ]
}}
"""
    res = call_llm_json_with_retry(
        client=client,
        model_name=model_name,
        system_prompt=system_prompt,
        user_prompt=user_prompt,
        temperature=0.2,
    )
    return attach_unique_ids(res)


def run_categorization_abstraction(client, model_name, codes, chunk_size=60):
    code_summary = [
        {
            "code": c["code"],
            "quote": c.get("quote", ""),
            "unit_id": c.get("unit_id", ""),
            "source_file": c.get("source_file", ""),
            "speaker": c.get("speaker", "미상"),
            "frequency": c.get("count", 1),
        }
        for c in codes
    ]

    if len(code_summary) <= chunk_size:
        single_res = categorize_code_chunk(client, model_name, code_summary, 1, 1)
        return attach_unique_ids(single_res)

    chunks = [
        code_summary[i : i + chunk_size] for i in range(0, len(code_summary), chunk_size)
    ]
    merged_mains = []
    themes = []

    for idx, ch in enumerate(chunks, start=1):
        part = categorize_code_chunk(client, model_name, ch, idx, len(chunks))
        if part.get("overall_theme"):
            themes.append(part["overall_theme"])
        merged_mains.extend(part.get("main_categories", []))

    combined_result = {
        "overall_theme": " / ".join(themes[:3]),
        "main_categories": merged_mains,
    }
    return attach_unique_ids(combined_result)


# ---------------------------------------------------------
# 5. ID 기반 범주 조작 + 정합성 검증 + 논문 초안 생성
# ---------------------------------------------------------
def parse_codes_input(raw_text):
    parts = re.split(r"[,\n]+", raw_text)
    cleaned = []
    for p in parts:
        item = p.strip().strip("`")
        if item and item not in cleaned:
            cleaned.append(item)
    return cleaned


def collect_all_sub_refs(cat_obj):
    refs = []
    for m_idx, m in enumerate(cat_obj.get("main_categories", [])):
        for g_idx, g in enumerate(m.get("generic_categories", [])):
            for s_idx, s in enumerate(g.get("sub_categories", [])):
                label = (
                    f"[{m.get('main_category', '')} > {g.get('generic_category', '')}] "
                    f"{s.get('sub_category', '')}"
                )
                refs.append(
                    {
                        "m_id": m["m_id"],
                        "g_id": g["g_id"],
                        "s_id": s["s_id"],
                        "m_idx": m_idx,
                        "g_idx": g_idx,
                        "s_idx": s_idx,
                        "label": label,
                        "sub_dict": s,
                    }
                )
    return refs


def check_consistency(codes_list, cat_obj):
    sheet_codes = {
        str(c.get("code", "")).strip()
        for c in codes_list
        if str(c.get("code", "")).strip()
    }
    categorized_codes = []
    if cat_obj:
        for m in cat_obj.get("main_categories", []):
            for g in m.get("generic_categories", []):
                for s in g.get("sub_categories", []):
                    for c in s.get("codes", []):
                        categorized_codes.append(str(c).strip())

    cat_set = set(categorized_codes)
    return {
        "sheet_total": len(sheet_codes),
        "categorized_total": len(cat_set),
        "unassigned": sorted(list(sheet_codes - cat_set)),
        "not_in_sheet": sorted(list(cat_set - sheet_codes)),
    }


def collect_category_evidences(cat_obj, codes_list):
    code_lookup = {}
    for c in codes_list:
        cname = str(c.get("code", "")).strip()
        if cname and cname not in code_lookup:
            code_lookup[cname] = c

    structured_cats = []
    for m in cat_obj.get("main_categories", []):
        m_item = {
            "main_category": m.get("main_category", ""),
            "core_concept": m.get("core_concept", ""),
            "rationale": m.get("rationale", ""),
            "generic_categories": [],
        }
        for g in m.get("generic_categories", []):
            g_item = {
                "generic_category": g.get("generic_category", ""),
                "core_concept": g.get("core_concept", ""),
                "sub_categories": [],
            }
            for s in g.get("sub_categories", []):
                evidences = []
                for code_name in s.get("codes", []):
                    matched = code_lookup.get(code_name)
                    if matched:
                        evidences.append(
                            {
                                "code": code_name,
                                "quote": matched.get("quote", ""),
                                "unit_id": matched.get("unit_id", ""),
                                "source_file": matched.get("source_file", ""),
                                "speaker": matched.get("speaker", "미상"),
                                "count": matched.get("count", 1),
                            }
                        )
                    else:
                        evidences.append(
                            {
                                "code": code_name,
                                "quote": "",
                                "unit_id": "",
                                "source_file": "",
                                "speaker": "미상",
                                "count": 1,
                            }
                        )
                g_item["sub_categories"].append(
                    {
                        "sub_category": s.get("sub_category", ""),
                        "evidences": evidences,
                    }
                )
            m_item["generic_categories"].append(g_item)
        structured_cats.append(m_item)
    return structured_cats


def generate_report_draft_md(
    client,
    model_name,
    project_title,
    cat_obj,
    codes_list,
    style_mode="스포츠사회학/심리학 학술논문 스타일 (박사 수준 · APA 7판)",
    verified_references="",
):
    structured = collect_category_evidences(cat_obj, codes_list)

    system_prompt = """당신은 스포츠사회학 및 스포츠심리학 박사 학위를 보유한 질적 연구 방법론 전문가이자 국내 학술지 심사위원입니다.
Elo와 Kyngäs(2008)의 귀납적 내용분석 결과 기술문을 유려하고 정확한 한국어 학술 논문 문체로 작성하십시오.

[문체 및 학술적 엄밀성 원칙]
1. 어조 및 수준: 스포츠사회학·스포츠심리학 박사 수준의 정교한 한국어 학술 용어를 사용하고, 대상이나 현상에 대한 무조건적 옹호·미화·단정을 배제하며 중립적이고 객관적인 학술 문체로 서술하십시오.
2. 간결성과 가독성: 불필요한 미사여구, 동어반복, 중복 문장을 삭제하고 핵심 내용만 가독성 있게 서술하십시오. 한국어 용어 뒤에 불필요한 영문 괄호를 남발하지 마십시오.

[데이터 인용 및 문헌 인용 원칙]
3. 원자료 근거 제시: 각 범주 서술 시 제공된 원자료 인용구를 원문 그대로 제시하고 직후에 (화자, 출처 ID)를 표기하십시오. 외국어 인용구인 경우에만 원문과 함께 [국문 번역: ...]을 병기하십시오.
4. 문헌 인용(APA 7판) 및 실존 원본 준수:
   - 본문 내 인용(저자, 연도)과 말미 '참고문헌'을 APA 7판 형식으로 제시하십시오.
   - 반드시 실제 출판되어 원본이 존재하는 국내·국외 연구만 인용하고, 국외 문헌의 핵심 개념·직접 인용구를 다룰 때는 원어와 국문 번역을 함께 제시하십시오.
   - 제공된 [검증된 참고문헌 목록]을 최우선으로 활용하고, 확실하지 않은 문헌은 지어내지 말고 [실존 문헌 서지 확인 필요]로 표기하십시오."""

    ref_section = (
        verified_references.strip()
        if verified_references and verified_references.strip()
        else "별도 입력된 문헌 목록 없음 (100% 실존이 확실한 핵심 이론 원전만 엄격히 제한하여 인용할 것)"
    )

    user_prompt = f"""
프로젝트명: {project_title}
작성 스타일: {style_mode}
전체 관통 핵심 주제: {cat_obj.get("overall_theme", "")}

[검증된 국내·국외 참고문헌 목록]
{ref_section}

[범주화 및 원문 근거 데이터]
{json.dumps(structured, ensure_ascii=False)}

작성 구성:
1. **분석 결과 개관**: 전체 추상화 구조와 핵심 경향을 중립적·객관적으로 요약.
2. **주범주별 심층 기술**: 주범주 핵심 개념, 하위 범주별 원자료 인용구(원문/번역/화자/ID) 및 중립적·이론적 해석.
3. **범주화 추상화 요약 표**: 주범주, 일반 범주, 하위 범주, 핵심 코드를 정리한 표.
4. **참고문헌 (APA 7판)**: 본문 인용 문헌 목록.
"""

    return call_llm_text_with_retry(
        client=client,
        model_name=model_name,
        system_prompt=system_prompt,
        user_prompt=user_prompt,
        temperature=0.2,
    )


def markdown_to_docx_bytes(md_text, title="귀납적 내용분석 결과 초안"):
    doc = docx.Document()
    doc.add_heading(title, level=0)

    for raw_line in md_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=3)
        elif line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=2)
        elif line.startswith("# "):
            doc.add_heading(line[2:].strip(), level=1)
        elif line.startswith(("- ", "* ")):
            doc.add_paragraph(line[2:].strip(), style="List Bullet")
        elif line.startswith("> "):
            p = doc.add_paragraph(line[2:].strip())
            p.paragraph_format.left_indent = docx.shared.Inches(0.3)
        else:
            clean_line = re.sub(r"\*\*(.*?)\*\*", r"\1", line)
            doc.add_paragraph(clean_line)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------
# 6. 사이드바: 언어 모드 · API 설정 · 체크포인트 관리
# ---------------------------------------------------------
with st.sidebar:
    st.header("🌐 화면 언어 설정")
    lang_choice = st.radio(
        "인터페이스 언어 표시",
        options=["ko_only", "ko_en"],
        format_func=lambda v: "한국어 전용 (기본)" if v == "ko_only" else "한국어 + 영문 용어 병기",
        index=0 if state.get("ui_lang", "ko_only") == "ko_only" else 1,
    )
    if lang_choice != state.get("ui_lang"):
        state["ui_lang"] = lang_choice
        save_checkpoint(state)
        st.rerun()

    st.divider()
    st.header("⚙️ 분석 엔진 설정")
    api_key = st.text_input(
        L("API 인증 키", "API 인증 키 (API Key)"),
        type="password",
        placeholder="sk-...",
    )
    base_url = st.text_input(
        L("서버 주소 (선택사항)", "서버 주소 / Base URL (선택사항)"),
        value="",
        placeholder="예: http://localhost:11434/v1",
    )
    model_name = st.text_input("사용 모델명", value="gpt-4o-mini")

    st.divider()
    st.subheader("💾 프로젝트 및 자동 저장 관리")
    state["project_title"] = st.text_input("프로젝트명", value=state["project_title"])

    if state.get("last_saved"):
        st.caption(f"마지막 저장 시각: {state['last_saved']}")

    sb1, sb2 = st.columns(2)
    with sb1:
        if st.button("수동 저장", use_container_width=True):
            save_checkpoint(state)
            st.success("저장 완료")
    with sb2:
        if st.button("전체 초기화", use_container_width=True):
            if os.path.exists(STATE_FILE):
                os.remove(STATE_FILE)
            st.session_state.state = get_default_state()
            st.rerun()

    st.divider()
    st.metric("분석 단위 수", f"{len(state['units'])} 개")
    st.metric("반복 스캔 진행률", f"{state['current_pass']} / {state['total_passes']} 회")
    st.metric("누적 고유 코드 수", f"{len(state['codes'])} 개")


# ---------------------------------------------------------
# 7. 메인 화면: Elo & Kyngäs (2008) 3단계 워크스페이스
# ---------------------------------------------------------
st.title(f"📊 {state['project_title']}")
st.caption(
    "방법론 근거: Elo, S., & Kyngäs, H. (2008). The qualitative content analysis process. "
    "Journal of Advanced Nursing, 62(1), 107-115."
)

tab1, tab2, tab3 = st.tabs(
    [
        L("1️⃣ 준비 단계", "1️⃣ 준비 단계 (Preparation)"),
        L("2️⃣ 조직화 단계 · 반복 스캔 및 범주화", "2️⃣ 조직화 단계 (Organizing · 반복 스캔 및 범주화)"),
        L("3️⃣ 보고 단계 · 비교·문맥·초안·내보내기", "3️⃣ 보고 단계 (Reporting · 비교·문맥·초안·내보내기)"),
    ]
)

# =========================================================
# TAB 1: 준비 단계 (다중 파일 업로드 + 화자 구분 + 단위 분할)
# =========================================================
with tab1:
    st.subheader("1단계: 다중 전사 파일 통합 불러오기, 화자 구분 및 분석 단위 분할")
    c1_left, c1_right = st.columns([1.35, 1])

    with c1_left:
        uploaded_files = st.file_uploader(
            "전사/원자료 파일 여러 개 동시 선택 (워드, 한글, 텍스트, 엑셀 지원)",
            type=["docx", "hwpx", "hwp", "txt", "md", "csv", "xlsx"],
            accept_multiple_files=True,
        )

        opt1, opt2, opt3 = st.columns(3)
        with opt1:
            unit_choice = st.radio(
                "분석 단위 선택",
                ["문장 단위", "문단 단위"],
                index=0 if state["analysis_unit"] == "문장 단위" else 1,
                horizontal=True,
            )
        with opt2:
            speaker_opt = st.checkbox(
                "본문 내 화자 라벨 인식 (예: 참여자1:)",
                value=state.get("speaker_prefix_enabled", True),
            )
        with opt3:
            file_spk_opt = st.checkbox(
                "화자 라벨 없을 시 파일명을 참여자명으로 사용",
                value=state.get("use_filename_as_default_speaker", True),
            )

        if uploaded_files:
            if st.button(
                f"📂 선택한 {len(uploaded_files)}개 파일 통합 불러오기 및 단위 분할",
                type="primary",
            ):
                file_entries = []
                failed_files = []
                for uf in uploaded_files:
                    try:
                        txt = extract_text_from_file(uf)
                        file_entries.append((uf.name, txt))
                    except Exception as e:
                        failed_files.append(f"{uf.name} ({e})")

                if file_entries:
                    units = split_into_units_multi(
                        file_entries=file_entries,
                        unit_type=unit_choice,
                        detect_speaker=speaker_opt,
                        use_filename_as_default_speaker=file_spk_opt,
                    )
                    state["raw_filenames"] = [f[0] for f in file_entries]
                    state["analysis_unit"] = unit_choice
                    state["speaker_prefix_enabled"] = speaker_opt
                    state["use_filename_as_default_speaker"] = file_spk_opt
                    state["units"] = units
                    state["current_pass"] = 0
                    state["codes"] = []
                    state["pass_history"] = []
                    state["categorization"] = None
                    state["report_draft_md"] = ""
                    save_checkpoint(state)
                    st.success(
                        f"총 {len(file_entries)}개 파일에서 {len(units)}개의 통합 분석 단위를 생성했습니다."
                    )

                for err_msg in failed_files:
                    st.error(f"파일 읽기 실패: {err_msg}")

                if file_entries:
                    st.rerun()

        if state["units"]:
            loaded_list = state.get("raw_filenames", [])
            st.markdown(
                f"**통합 로드된 파일 ({len(loaded_list)}개):** "
                + (", ".join([f"`{fn}`" for fn in loaded_list]) if loaded_list else "없음")
            )

            unique_speakers = sorted(
                list({u.get("speaker", "미상") for u in state["units"]})
            )
            with st.expander(
                f"🏷️ 인식된 참여자(화자) 목록 ({len(unique_speakers)}명) · 이름 일괄 수정",
                expanded=False,
            ):
                sc_left, sc_right, sc_btn = st.columns([1.2, 1.2, 0.8])
                with sc_left:
                    old_spk = st.selectbox(
                        "변경할 기존 화자명", options=unique_speakers, key="rename_spk_old"
                    )
                with sc_right:
                    new_spk = st.text_input(
                        "통일할 새 화자명", value=old_spk, key="rename_spk_new"
                    )
                with sc_btn:
                    st.write("")
                    st.write("")
                    if st.button("화자명 변경", use_container_width=True):
                        if new_spk.strip():
                            for u in state["units"]:
                                if u.get("speaker") == old_spk:
                                    u["speaker"] = new_spk.strip()
                            for c in state["codes"]:
                                if c.get("speaker") == old_spk:
                                    c["speaker"] = new_spk.strip()
                            save_checkpoint(state)
                            st.success(f"'{old_spk}' → '{new_spk.strip()}'로 통일되었습니다.")
                            st.rerun()

            filter_file = st.selectbox(
                "파일별 원문 미리보기 필터",
                options=["전체 파일 보기"] + loaded_list,
                key="tab1_file_filter",
            )
            preview_units = (
                state["units"]
                if filter_file == "전체 파일 보기"
                else [u for u in state["units"] if u.get("source_file") == filter_file]
            )
            df_prev = pd.DataFrame(preview_units).rename(
                columns={
                    "id": "단위ID",
                    "source_file": "출처파일",
                    "speaker": "참여자(화자)",
                    "text": "원문내용",
                }
            )
            st.dataframe(df_prev, use_container_width=True, height=320)

    with c1_right:
        st.markdown(L("**연구자 몰입 메모**", "**연구자 몰입 메모 (Immersion Memo)**"))
        st.info(
            "여러 참여자의 전사본을 비교하며 읽을 때 공통점, 참여자 간 차이점, 맥락적 특이사항을 기록하세요."
        )
        memo_val = st.text_area(
            "원문을 읽으며 떠오른 초기 인상, 참여자별 특성 메모를 기록하세요.",
            value=state["immersion_memo"],
            height=340,
        )
        if st.button("몰입 메모 저장"):
            state["immersion_memo"] = memo_val
            save_checkpoint(state)
            st.success("메모가 저장되었습니다.")


# =========================================================
# TAB 2: 조직화 단계 (반복 스캔 + 코드 편집 + 범주화/병합 + 검증)
# =========================================================
with tab2:
    st.subheader("2단계: 반복 스캔 개방 코딩 → 유사의미 범주화 → 직접 편집·병합·검증")

    if not state["units"]:
        st.warning("먼저 [1️⃣ 준비 단계]에서 파일을 올리고 분석 단위를 만들어 주세요.")
    else:
        with st.container(border=True):
            st.markdown("#### 🔄 가. 단일/통합 파일 반복 스캔 (자동 재시도 보호 적용)")
            s1, s2, s3, s4 = st.columns(4)
            with s1:
                state["total_passes"] = st.number_input(
                    "총 반복 횟수",
                    min_value=1,
                    max_value=1000,
                    value=int(state["total_passes"]),
                    step=10,
                )
            with s2:
                state["window_size"] = st.number_input(
                    "1회 검토 단위 수",
                    min_value=3,
                    max_value=50,
                    value=int(state["window_size"]),
                )
            with s3:
                state["checkpoint_interval"] = st.number_input(
                    "자동 저장 주기 (회차)",
                    min_value=1,
                    max_value=100,
                    value=int(state["checkpoint_interval"]),
                )
            with s4:
                batch_limit = st.number_input(
                    "이번에 실행할 회차 수",
                    min_value=1,
                    max_value=300,
                    value=min(
                        50, max(1, int(state["total_passes"] - state["current_pass"]))
                    ),
                )

            b1, b2, _ = st.columns([1.2, 1.2, 2])
            with b1:
                run_clicked = st.button(
                    "▶️ 반복 스캔 시작 / 이어하기",
                    type="primary",
                    use_container_width=True,
                    disabled=(state["current_pass"] >= state["total_passes"]),
                )
            with b2:
                if st.button("🔁 스캔 기록만 초기화", use_container_width=True):
                    state["current_pass"] = 0
                    state["codes"] = []
                    state["pass_history"] = []
                    state["categorization"] = None
                    state["report_draft_md"] = ""
                    save_checkpoint(state)
                    st.rerun()

            prog = st.progress(
                min(1.0, state["current_pass"] / max(1, state["total_passes"])),
                text=f"진행: {state['current_pass']} / {state['total_passes']} 회",
            )
            log_box = st.empty()

            if run_clicked:
                if not api_key:
                    st.error("좌측 사이드바에 API 인증 키를 입력해 주세요.")
                else:
                    client = get_llm_client(api_key, base_url)
                    target = min(
                        state["total_passes"], state["current_pass"] + int(batch_limit)
                    )
                    unit_lookup = {u["id"]: u for u in state["units"]}

                    for p in range(state["current_pass"] + 1, target + 1):
                        try:
                            phase, new_items = run_single_scan_pass(
                                client=client,
                                model_name=model_name,
                                pass_num=p,
                                total_passes=state["total_passes"],
                                units=state["units"],
                                existing_codes=state["codes"],
                                window_size=state["window_size"],
                            )
                            added = 0
                            for item in new_items:
                                cname = str(item.get("code", "")).strip()
                                if not cname:
                                    continue
                                found = next(
                                    (c for c in state["codes"] if c["code"] == cname), None
                                )
                                if found:
                                    found["count"] = int(found.get("count", 1)) + 1
                                else:
                                    uid = str(item.get("unit_id", "")).strip()
                                    u_obj = unit_lookup.get(uid, {})
                                    spk = (
                                        str(item.get("speaker", "")).strip()
                                        or u_obj.get("speaker", "미상")
                                    )
                                    sfile = u_obj.get("source_file", "")
                                    state["codes"].append(
                                        {
                                            "code": cname,
                                            "quote": str(item.get("quote", "")).strip(),
                                            "unit_id": uid,
                                            "source_file": sfile,
                                            "speaker": spk or "미상",
                                            "pass_found": p,
                                            "count": 1,
                                        }
                                    )
                                    added += 1

                            state["current_pass"] = p
                            state["pass_history"].append(
                                {
                                    "pass": p,
                                    "phase": phase,
                                    "total_codes": len(state["codes"]),
                                    "new_added": added,
                                    "errors": 0,
                                }
                            )
                            prog.progress(
                                p / state["total_passes"],
                                text=f"진행 중: {p} / {state['total_passes']} 회 ({phase}) | 누적 코드: {len(state['codes'])}개",
                            )
                            log_box.info(
                                f"**[{p}회차 완료]** {phase} → 새 코드 **{added}개** 추가 (누적 {len(state['codes'])}개)"
                            )
                            if p % state["checkpoint_interval"] == 0 or p == target:
                                save_checkpoint(state)
                        except Exception as e:
                            state["pass_history"].append(
                                {
                                    "pass": p,
                                    "phase": get_pass_phase(p, state["total_passes"]),
                                    "total_codes": len(state["codes"]),
                                    "new_added": 0,
                                    "errors": 1,
                                }
                            )
                            save_checkpoint(state)
                            st.error(f"{p}회차 오류(저장 완료): {e}")
                            break

                    st.success(f"{state['current_pass']}회차까지 저장되었습니다.")

        st.markdown("#### 📋 나. 누적 개방 코드 표 (직접 수정·추가·삭제 가능)")
        if state["codes"]:
            col_ko_map = {
                "code": "초기코드명",
                "quote": "근거인용구",
                "unit_id": "단위ID",
                "source_file": "출처파일",
                "speaker": "참여자(화자)",
                "pass_found": "발견회차",
                "count": "출현빈도",
            }
            col_en_map = {v: k for k, v in col_ko_map.items()}

            df_codes_ko = pd.DataFrame(state["codes"]).rename(columns=col_ko_map)
            edited_codes_df = st.data_editor(
                df_codes_ko,
                use_container_width=True,
                num_rows="dynamic",
                height=240,
            )
            if st.button("코드 표 변경사항 저장"):
                restored_df = edited_codes_df.rename(columns=col_en_map)
                state["codes"] = restored_df.to_dict(orient="records")
                save_checkpoint(state)
                st.success("코드 표가 저장되었습니다.")
        else:
            st.info("아직 추출된 코드가 없습니다. 위에서 반복 스캔을 실행해 주세요.")

        st.divider()
        st.markdown("#### 🗂️ 다. 유사의미 범주화 추천 · 직접 편집·병합 · 정합성 검증")

        if state["codes"]:
            cc1, cc2 = st.columns([1.2, 2])
            with cc1:
                chunk_size_val = st.number_input(
                    "분할 범주화 묶음 크기 (코드 수)",
                    min_value=15,
                    max_value=200,
                    value=60,
                    step=10,
                )
            with cc2:
                st.write("")
                st.write("")
                if st.button(
                    "✨ 유사의미 분류 및 범주화·핵심 개념 추천 실행", type="primary"
                ):
                    if not api_key:
                        st.error("좌측 사이드바에 API 인증 키를 입력해 주세요.")
                    else:
                        with st.spinner(
                            "코드를 나누어 분류하고 범주와 핵심 개념을 추천하는 중..."
                        ):
                            try:
                                client = get_llm_client(api_key, base_url)
                                cat_res = run_categorization_abstraction(
                                    client,
                                    model_name,
                                    state["codes"],
                                    chunk_size=int(chunk_size_val),
                                )
                                state["categorization"] = attach_unique_ids(cat_res)
                                save_checkpoint(state)
                                st.success("범주화 추천 완료!")
                                st.rerun()
                            except Exception as e:
                                st.error(f"범주화 오류: {e}")

        if state.get("categorization"):
            cat = attach_unique_ids(state["categorization"])
            state["categorization"] = cat
            main_list = cat.get("main_categories", [])

            chk = check_consistency(state["codes"], cat)
            v1, v2, v3 = st.columns(3)
            v1.metric("코드 표 고유 코드", f"{chk['sheet_total']} 개")
            v2.metric("범주에 포함된 코드", f"{chk['categorized_total']} 개")
            v3.metric("미분류 코드 수", f"{len(chk['unassigned'])} 개")

            if chk["unassigned"]:
                st.warning(
                    f"⚠️ 아직 어느 범주에도 들어가지 않은 코드: `{', '.join(chk['unassigned'])}`"
                )
            if chk["not_in_sheet"]:
                st.info(
                    f"ℹ️ 코드 표에는 없지만 범주에 적힌 코드: `{', '.join(chk['not_in_sheet'])}`"
                )

            new_theme = st.text_input(
                "전체 관통 핵심 주제", value=cat.get("overall_theme", "")
            )
            if new_theme != cat.get("overall_theme", ""):
                cat["overall_theme"] = new_theme

            with st.expander(
                "🔀 범주 병합 및 소속 코드 이동 (고유 식별자 기준 안전 처리)", expanded=False
            ):
                st.markdown("**1. 주범주 병합**")
                if len(main_list) >= 2:
                    m_id_to_label = {
                        m["m_id"]: f"{i+1}. {m.get('main_category', '')}"
                        for i, m in enumerate(main_list)
                    }
                    sel_m_ids = st.multiselect(
                        "병합할 주범주 2개 이상 선택",
                        options=list(m_id_to_label.keys()),
                        format_func=lambda mid: m_id_to_label[mid],
                        key="sel_merge_m_ids",
                    )
                    default_m_title = " / ".join(
                        [
                            next(
                                (
                                    m.get("main_category", "")
                                    for m in main_list
                                    if m["m_id"] == mid
                                ),
                                "",
                            )
                            for mid in sel_m_ids
                        ]
                    )
                    merged_m_title = st.text_input(
                        "병합 후 주범주명", value=default_m_title, key="m_merge_title"
                    )
                    merged_m_concept = st.text_area(
                        "병합 후 핵심 개념",
                        value="",
                        height=65,
                        key="m_merge_concept",
                    )

                    if st.button("주범주 병합 실행", key="do_merge_m"):
                        if len(sel_m_ids) < 2:
                            st.warning("주범주를 2개 이상 선택해 주세요.")
                        elif not merged_m_title.strip():
                            st.warning("병합 후 주범주명을 입력해 주세요.")
                        else:
                            comb_generics = []
                            comb_rationales = []
                            for m in main_list:
                                if m["m_id"] in sel_m_ids:
                                    comb_generics.extend(m.get("generic_categories", []))
                                    if m.get("rationale"):
                                        comb_rationales.append(m["rationale"])

                            new_merged_m = attach_unique_ids(
                                {
                                    "m_id": f"m_{uuid.uuid4().hex[:8]}",
                                    "main_category": merged_m_title.strip(),
                                    "core_concept": merged_m_concept.strip(),
                                    "rationale": " | ".join(comb_rationales),
                                    "generic_categories": comb_generics,
                                }
                            )
                            updated_mains = []
                            inserted = False
                            for m in main_list:
                                if m["m_id"] not in sel_m_ids:
                                    updated_mains.append(m)
                                elif not inserted:
                                    updated_mains.append(new_merged_m)
                                    inserted = True
                            cat["main_categories"] = updated_mains
                            save_checkpoint(state)
                            st.success("주범주가 병합되었습니다.")
                            st.rerun()

                st.divider()

                sub_refs = collect_all_sub_refs(cat)
                s_id_to_ref = {r["s_id"]: r for r in sub_refs}
                s_ids = list(s_id_to_ref.keys())

                st.markdown("**2. 하위 범주 병합**")
                if len(s_ids) >= 2:
                    sc1, sc2, sc3 = st.columns([2, 2, 1])
                    with sc1:
                        src_sid = st.selectbox(
                            "합칠 하위 범주(원본)",
                            options=s_ids,
                            format_func=lambda sid: s_id_to_ref[sid]["label"],
                            key="src_sub_sid",
                        )
                    with sc2:
                        dst_sid = st.selectbox(
                            "합쳐질 하위 범주(대상)",
                            options=s_ids,
                            format_func=lambda sid: s_id_to_ref[sid]["label"],
                            key="dst_sub_sid",
                        )
                    with sc3:
                        st.write("")
                        st.write("")
                        if st.button(
                            "하위범주 병합", key="do_merge_s", use_container_width=True
                        ):
                            if src_sid == dst_sid:
                                st.warning("서로 다른 하위 범주를 선택해 주세요.")
                            else:
                                src_ref = s_id_to_ref[src_sid]
                                dst_ref = s_id_to_ref[dst_sid]
                                dst_codes = list(dst_ref["sub_dict"].get("codes", []))
                                for c in src_ref["sub_dict"].get("codes", []):
                                    if c not in dst_codes:
                                        dst_codes.append(c)
                                dst_ref["sub_dict"]["codes"] = dst_codes

                                parent_g = cat["main_categories"][src_ref["m_idx"]][
                                    "generic_categories"
                                ][src_ref["g_idx"]]
                                parent_g["sub_categories"] = [
                                    s
                                    for s in parent_g.get("sub_categories", [])
                                    if s["s_id"] != src_sid
                                ]
                                save_checkpoint(state)
                                st.success("하위 범주가 병합되었습니다.")
                                st.rerun()

                st.markdown("**3. 소속 코드 이동**")
                if len(s_ids) >= 2:
                    mc1, mc2, mc3 = st.columns([2, 2, 1])
                    with mc1:
                        from_sid = st.selectbox(
                            "출발 하위 범주",
                            options=s_ids,
                            format_func=lambda sid: s_id_to_ref[sid]["label"],
                            key="from_sub_sid",
                        )
                    from_sub_dict = s_id_to_ref[from_sid]["sub_dict"]
                    with mc2:
                        move_list = st.multiselect(
                            "이동할 코드 선택",
                            options=from_sub_dict.get("codes", []),
                            key="move_codes_sel",
                        )
                        to_sid = st.selectbox(
                            "도착 하위 범주",
                            options=s_ids,
                            format_func=lambda sid: s_id_to_ref[sid]["label"],
                            key="to_sub_sid",
                        )
                    with mc3:
                        st.write("")
                        st.write("")
                        st.write("")
                        if st.button(
                            "코드 이동", key="do_move_c", use_container_width=True
                        ):
                            if from_sid == to_sid:
                                st.warning("출발과 도착이 같습니다.")
                            elif not move_list:
                                st.warning("이동할 코드를 선택해 주세요.")
                            else:
                                to_sub_dict = s_id_to_ref[to_sid]["sub_dict"]
                                from_sub_dict["codes"] = [
                                    c
                                    for c in from_sub_dict.get("codes", [])
                                    if c not in move_list
                                ]
                                target_c = list(to_sub_dict.get("codes", []))
                                for c in move_list:
                                    if c not in target_c:
                                        target_c.append(c)
                                to_sub_dict["codes"] = target_c
                                save_checkpoint(state)
                                st.success("코드를 이동했습니다.")
                                st.rerun()

            st.markdown("**범주 이름·핵심 개념·소속 코드 직접 수정**")
            for m in main_list:
                mid = m["m_id"]
                with st.expander(
                    f"🏷️ 주범주: {m.get('main_category', '')}", expanded=True
                ):
                    with st.form(key=f"form_{mid}"):
                        st.text_input(
                            "주범주명", value=m.get("main_category", ""), key=f"t_{mid}"
                        )
                        st.text_area(
                            "주범주 핵심 개념",
                            value=m.get("core_concept", ""),
                            height=65,
                            key=f"c_{mid}",
                        )
                        st.text_input(
                            "선정 근거", value=m.get("rationale", ""), key=f"r_{mid}"
                        )

                        for g in m.get("generic_categories", []):
                            gid = g["g_id"]
                            st.markdown(f"**📂 일반 범주: {g.get('generic_category', '')}**")
                            gc1, gc2 = st.columns([1, 2])
                            with gc1:
                                st.text_input(
                                    "일반 범주명",
                                    value=g.get("generic_category", ""),
                                    key=f"gn_{gid}",
                                )
                            with gc2:
                                st.text_input(
                                    "일반 범주 핵심 의미",
                                    value=g.get("core_concept", ""),
                                    key=f"gc_{gid}",
                                )

                            for s in g.get("sub_categories", []):
                                sid = s["s_id"]
                                sc1, sc2 = st.columns([1, 2.2])
                                with sc1:
                                    st.text_input(
                                        "하위 범주명",
                                        value=s.get("sub_category", ""),
                                        key=f"sn_{sid}",
                                    )
                                with sc2:
                                    st.text_input(
                                        "소속 코드 (쉼표로 구분)",
                                        value=", ".join(s.get("codes", [])),
                                        key=f"sc_{sid}",
                                    )

                        if st.form_submit_button(
                            "💾 이 주범주 수정사항 저장", type="primary"
                        ):
                            m["main_category"] = (
                                st.session_state[f"t_{mid}"].strip()
                                or m.get("main_category", "")
                            )
                            m["core_concept"] = st.session_state[f"c_{mid}"].strip()
                            m["rationale"] = st.session_state[f"r_{mid}"].strip()

                            for g in m.get("generic_categories", []):
                                gid = g["g_id"]
                                g["generic_category"] = (
                                    st.session_state[f"gn_{gid}"].strip()
                                    or g.get("generic_category", "")
                                )
                                g["core_concept"] = st.session_state[f"gc_{gid}"].strip()
                                for s in g.get("sub_categories", []):
                                    sid = s["s_id"]
                                    s["sub_category"] = (
                                        st.session_state[f"sn_{sid}"].strip()
                                        or s.get("sub_category", "")
                                    )
                                    s["codes"] = parse_codes_input(
                                        st.session_state[f"sc_{sid}"]
                                    )

                            save_checkpoint(state)
                            st.success("수정사항이 저장되었습니다.")
                            st.rerun()


# =========================================================
# TAB 3: 보고 단계 (문맥 역추적 + 참여자 비교 + 시각화 + 초안 + 내보내기)
# =========================================================
with tab3:
    st.subheader("3단계: 원문 문맥 역추적, 참여자별 비교, 결과 초안 및 내보내기")

    st.markdown(L("#### 🔍 원문 인용구 및 앞·뒤 문맥 역추적", "#### 🔍 원문 인용구 및 앞·뒤 문맥 역추적 (Context Trace)"))
    if state["units"] and state["codes"]:
        unit_map = {u["id"]: idx for idx, u in enumerate(state["units"])}
        code_options = [
            f"{c['code']} [{c.get('unit_id', '')} | 파일:{c.get('source_file', '')} | 화자:{c.get('speaker', '미상')}]"
            for c in state["codes"]
        ]
        sel_code_idx = st.selectbox(
            "확인할 코드를 선택하세요 (해당 코드의 원문 앞·뒤 문맥을 보여줍니다)",
            options=list(range(len(code_options))),
            format_func=lambda i: code_options[i],
        )
        chosen_code = state["codes"][sel_code_idx]
        st.markdown(
            f"- **선택된 코드:** `{chosen_code['code']}` | "
            f"**기록된 인용구:** *\"{chosen_code.get('quote', '')}\"*"
        )

        uid = chosen_code.get("unit_id", "")
        if uid in unit_map:
            center_i = unit_map[uid]
            start_i = max(0, center_i - 2)
            end_i = min(len(state["units"]), center_i + 3)
            for ctx_i in range(start_i, end_i):
                u_item = state["units"][ctx_i]
                prefix = "👉 **[해당 단위]** " if ctx_i == center_i else "  "
                st.markdown(
                    f"{prefix}`{u_item['id']}` ({u_item.get('source_file', '')} · "
                    f"**{u_item.get('speaker', '미상')}**): {u_item['text']}"
                )
        else:
            st.caption("이 코드에는 연결된 원문 단위 번호가 아직 없습니다.")
    else:
        st.info("원문 단위와 추출된 코드가 있으면 여기에서 앞·뒤 문맥을 바로 확인할 수 있습니다.")

    st.divider()

    col_r1, col_r2 = st.columns(2)
    with col_r1:
        st.markdown("#### 📈 반복 스캔 포화도 추이")
        if state["pass_history"]:
            df_hist_ko = pd.DataFrame(state["pass_history"]).rename(
                columns={
                    "pass": "검토회차",
                    "phase": "분석단계",
                    "total_codes": "누적코드수",
                }
            )
            fig_sat = px.line(
                df_hist_ko,
                x="검토회차",
                y="누적코드수",
                color="분석단계",
                markers=True,
                title="회차별 누적 고유 코드 수 추이",
            )
            st.plotly_chart(fig_sat, use_container_width=True)
        else:
            st.caption("반복 스캔 기록이 아직 없습니다.")

    with col_r2:
        st.markdown("#### 📊 주범주별 포함 코드 수")
        if state.get("categorization"):
            rows = []
            for m in state["categorization"].get("main_categories", []):
                cnt = sum(
                    len(s.get("codes", []))
                    for g in m.get("generic_categories", [])
                    for s in g.get("sub_categories", [])
                )
                rows.append({"주범주": m.get("main_category", ""), "코드 수": cnt})
            if rows:
                fig_bar = px.bar(
                    pd.DataFrame(rows),
                    x="주범주",
                    y="코드 수",
                    text="코드 수",
                    title="주범주별 코드 분포",
                )
                st.plotly_chart(fig_bar, use_container_width=True)
        else:
            st.caption("범주화 결과가 아직 없습니다.")

    st.divider()
    st.markdown("#### 👥 참여자(화자)별 범주 분포 비교 분석")

    ct_count = None
    if state.get("categorization") and state["codes"]:
        unit_file_map = {u["id"]: u.get("source_file", "") for u in state["units"]}
        code_to_records = {}
        for c in state["codes"]:
            cname = str(c.get("code", "")).strip()
            uid = str(c.get("unit_id", "")).strip()
            spk = str(c.get("speaker", "미상")).strip() or "미상"
            sfile = str(c.get("source_file", "")).strip() or unit_file_map.get(uid, "")
            cnt = int(c.get("count", 1))
            code_to_records.setdefault(cname, []).append(
                {
                    "speaker": spk,
                    "source_file": sfile,
                    "unit_id": uid,
                    "quote": c.get("quote", ""),
                    "count": cnt,
                }
            )

        speaker_cat_rows = []
        for m in state["categorization"].get("main_categories", []):
            m_name = m.get("main_category", "")
            for g in m.get("generic_categories", []):
                g_name = g.get("generic_category", "")
                for s in g.get("sub_categories", []):
                    s_name = s.get("sub_category", "")
                    for cname in s.get("codes", []):
                        recs = code_to_records.get(
                            cname,
                            [
                                {
                                    "speaker": "미상",
                                    "source_file": "",
                                    "unit_id": "",
                                    "quote": "",
                                    "count": 1,
                                }
                            ],
                        )
                        for r in recs:
                            speaker_cat_rows.append(
                                {
                                    "참여자(화자)": r["speaker"],
                                    "출처파일": r["source_file"],
                                    "주범주": m_name,
                                    "일반범주": g_name,
                                    "하위범주": s_name,
                                    "초기코드": cname,
                                    "출현빈도": r["count"],
                                    "인용구": r["quote"],
                                    "단위ID": r["unit_id"],
                                }
                            )

        df_spk_cat = pd.DataFrame(speaker_cat_rows)

        if not df_spk_cat.empty:
            level_choice = st.radio(
                "비교할 범주 계층 선택",
                ["주범주", "일반범주", "하위범주"],
                horizontal=True,
                key="spk_compare_level",
            )

            ct_count = (
                pd.crosstab(
                    index=df_spk_cat["참여자(화자)"],
                    columns=df_spk_cat[level_choice],
                    values=df_spk_cat["출현빈도"],
                    aggfunc="sum",
                    margins=True,
                    margins_name="합계",
                )
                .fillna(0)
                .astype(int)
            )

            ct_pct = (
                pd.crosstab(
                    index=df_spk_cat["참여자(화자)"],
                    columns=df_spk_cat[level_choice],
                    values=df_spk_cat["출현빈도"],
                    aggfunc="sum",
                    normalize="index",
                ).fillna(0)
                * 100
            ).round(1)

            v_col1, v_col2 = st.columns(2)
            with v_col1:
                st.markdown(f"**📊 참여자별 {level_choice} 누적 막대그래프**")
                df_grouped = df_spk_cat.groupby(
                    ["참여자(화자)", level_choice], as_index=False
                )["출현빈도"].sum()
                fig_spk_bar = px.bar(
                    df_grouped,
                    x="참여자(화자)",
                    y="출현빈도",
                    color=level_choice,
                    barmode="stack",
                    text="출현빈도",
                    title=f"참여자별 {level_choice} 분포 (빈도 기준)",
                )
                st.plotly_chart(fig_spk_bar, use_container_width=True)

            with v_col2:
                st.markdown(f"**🔥 참여자별 {level_choice} 비중 분포표 (%)**")
                if not ct_pct.empty:
                    fig_heat = px.imshow(
                        ct_pct,
                        text_auto=True,
                        aspect="auto",
                        labels=dict(
                            x=level_choice, y="참여자(화자)", color="비중(%)"
                        ),
                        title=f"참여자 내 {level_choice} 상대 비중 (%)",
                    )
                    st.plotly_chart(fig_heat, use_container_width=True)

            st.markdown(f"**📋 참여자 × {level_choice} 교차표 (출현 빈도)**")
            st.dataframe(ct_count, use_container_width=True)

            all_spks = sorted(df_spk_cat["참여자(화자)"].unique().tolist())
            sel_spk_detail = st.selectbox(
                "특정 참여자의 범주별 상세 코드 및 인용구 조회",
                options=all_spks,
                key="detail_speaker_select",
            )
            df_detail_spk = df_spk_cat[df_spk_cat["참여자(화자)"] == sel_spk_detail][
                [
                    "출처파일",
                    "주범주",
                    "일반범주",
                    "하위범주",
                    "초기코드",
                    "출현빈도",
                    "단위ID",
                    "인용구",
                ]
            ]
            st.dataframe(df_detail_spk, use_container_width=True, height=240)
    else:
        st.info(
            "2단계에서 반복 스캔과 범주화를 완료하면 참여자(화자)별 범주 분포 비교표와 그래프가 나타납니다."
        )

    st.divider()
    st.markdown("#### 📝 스포츠사회학/심리학 학술논문 결과 기술 초안 생성")

    if not state.get("categorization"):
        st.info("2단계에서 범주화를 완료하고 저장하면 결과 기술 초안을 생성할 수 있습니다.")
    else:
        draft_style = st.selectbox(
            "문서 스타일 선택",
            [
                "스포츠사회학/심리학 학술논문 스타일 (박사 수준 · APA 7판)",
                "학술 연구보고서 스타일 (객관적 분석 중심)",
            ],
            key="draft_style_select",
        )

        verified_refs_input = st.text_area(
            "인용할 검증된 국내·국외 참고문헌 목록 (선택사항 · APA 또는 서지정보 붙여넣기)",
            placeholder=(
                "예시:\n"
                "Elo, S., & Kyngäs, H. (2008). The qualitative content analysis process. "
                "Journal of Advanced Nursing, 62(1), 107-115.\n"
                "Deci, E. L., & Ryan, R. M. (1985). Intrinsic motivation and self-determination "
                "in human behavior. Plenum."
            ),
            height=110,
            key="verified_refs_box",
        )

        if st.button(
            "✍️ 학술논문 결과 기술 초안 생성하기", type="primary", key="btn_gen_draft"
        ):
            if not api_key:
                st.error("좌측 사이드바에 API 인증 키를 입력해 주세요.")
            else:
                with st.spinner(
                    "스포츠사회학/심리학 박사 수준의 객관적 학술 문체로 초안을 작성하는 중..."
                ):
                    try:
                        client = get_llm_client(api_key, base_url)
                        draft_md = generate_report_draft_md(
                            client=client,
                            model_name=model_name,
                            project_title=state["project_title"],
                            cat_obj=state["categorization"],
                            codes_list=state["codes"],
                            style_mode=draft_style,
                            verified_references=verified_refs_input,
                        )
                        state["report_draft_md"] = draft_md
                        save_checkpoint(state)
                        st.success("학술논문 결과 기술 초안이 생성되었습니다!")
                    except Exception as e:
                        st.error(f"초안 생성 중 오류 발생: {e}")

        if state.get("report_draft_md"):
            edited_draft = st.text_area(
                "생성된 결과 초안 (직접 수정 가능)",
                value=state["report_draft_md"],
                height=360,
                key="report_draft_editor",
            )
            if edited_draft != state["report_draft_md"]:
                state["report_draft_md"] = edited_draft
                save_checkpoint(state)

            docx_bytes = markdown_to_docx_bytes(
                state["report_draft_md"],
                title=f"{state['project_title']} - 결과 기술 초안",
            )

            md_col, docx_col = st.columns(2)
            with md_col:
                st.download_button(
                    label="📄 마크다운 초안 다운로드 (.md)",
                    data=state["report_draft_md"].encode("utf-8"),
                    file_name=f"{state['project_title']}_결과초안.md",
                    mime="text/markdown",
                    use_container_width=True,
                )
            with docx_col:
                st.download_button(
                    label="📘 워드 문서 다운로드 (.docx)",
                    data=docx_bytes,
                    file_name=f"{state['project_title']}_결과초안.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )

    st.divider()
    st.markdown("#### 📥 분석 데이터 내보내기")
    out_xlsx = BytesIO()
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        if state["units"]:
         df_units = pd.DataFrame(state["units"]).rename(
                columns={
                    "id": "단위ID",
                    "source_file": "출처파일",
                    "speaker": "참여자(화자)",
                    "text": "원문내용",
                }
            )
         clean_excel_df(df_units).to_excel(writer, sheet_name="0_분석단위원문", index=False)



        if state["codes"]:
         df_codes = pd.DataFrame(state["codes"]).rename(
            columns={
                "code": "초기코드명",
                "quote": "근거인용구",
                "unit_id": "단위ID",
                "source_file": "출처파일",
                "speaker": "참여자(화자)",
                "pass_found": "발견회차",
                "count": "출현빈도",
            }
        )
        clean_excel_df(df_codes).to_excel(writer, sheet_name="1_개방코딩", index=False)
        if state["pass_history"]:
         df_pass = pd.DataFrame(state["pass_history"]).rename(
            columns={
                "pass": "검토회차",
                "phase": "분석단계",
                "total_codes": "누적코드수",
                "new_added": "신규추가수",
                "errors": "오류여부",
            }
        )
        clean_excel_df(df_pass).to_excel(writer, sheet_name="2_스캔로그", index=False)
        if state.get("categorization"):
            flat_rows = []
            for m in state["categorization"].get("main_categories", []):
                for g in m.get("generic_categories", []):
                    for s in g.get("sub_categories", []):
                        for c in s.get("codes", []):
                            flat_rows.append(
                                {
                                    "주범주": m.get("main_category", ""),
                                    "주범주_핵심개념": m.get("core_concept", ""),
                                    "일반범주": g.get("generic_category", ""),
                                    "하위범주": s.get("sub_category", ""),
                                    "초기코드": c,
                                }
                            )
            if flat_rows:
             df_cat = pd.DataFrame(flat_rows)
        clean_excel_df(df_cat).to_excel(
            writer, sheet_name="3_범주화결과", index=False
        )
ct_count = clean_excel_df(ct_count)
        ct_count.to_excel(writer, sheet_name="4_참여자별범주분포")
            ct_count.to_excel(writer, sheet_name="4_참여자별범주분포")

    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "📊 엑셀 결과 파일 다운로드 (.xlsx)",
            data=out_xlsx.getvalue(),
            file_name=f"{state['project_title']}_분석결과.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with d2:
        st.download_button(
            "🗂️ 프로젝트 백업 파일 다운로드 (.json)",
            data=json.dumps(state, ensure_ascii=False, indent=2),
            file_name=f"{state['project_title']}_backup.json",
            mime="application/json",
            use_container_width=True,
        )
