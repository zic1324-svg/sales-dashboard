import streamlit as st
import streamlit.components.v1 as components
import openpyxl
import json
import io
import re
import urllib.request
import urllib.error
from pathlib import Path
from datetime import datetime

# ─── 연간 목표매출 (VND) ───────────────────────────────────────────────────────
ANNUAL_TARGETS = {
    1:  {'젖병': 1754469504, '젖꼭지': 403546437, '바디워시': 481810370, '물티슈': 1410549521, '젖병세정제': 514027234, '청소솔': 836906151, '기저귀': 200000000},
    2:  {'젖병': 1270020456, '젖꼭지': 282661378, '바디워시': 348516244, '물티슈': 1201577622, '젖병세정제': 327117563, '청소솔': 619352366, '기저귀': 180000000},
    3:  {'젖병': 2076477719, '젖꼭지': 474242542, '바디워시': 639039590, '물티슈': 2378230343, '젖병세정제': 540891541, '청소솔': 1198454158, '기저귀': 400000000},
    4:  {'젖병': 1686502756, '젖꼭지': 413887703, '바디워시': 675997924, '물티슈': 2283146524, '젖병세정제': 468675303, '청소솔': 951979456, '기저귀': 600000000},
    5:  {'젖병': 1700000000, '젖꼭지': 434582088, '바디워시': 680000000, '물티슈': 2900000000, '젖병세정제': 650000000, '청소솔': 1000000000, '기저귀': 850000000},
    6:  {'젖병': 1740000000, '젖꼭지': 607200000, '바디워시': 690000000, '물티슈': 3700000000, '젖병세정제': 750000000, '청소솔': 1200000000, '기저귀': 1200000000},
    7:  {'젖병': 2040000000, '젖꼭지': 811440000, '바디워시': 862500000, '물티슈': 4500000000, '젖병세정제': 920000000, '청소솔': 1285000000, '기저귀': 1800000000},
    8:  {'젖병': 2400000000, '젖꼭지': 1104000000, '바디워시': 1035000000, '물티슈': 4500000000, '젖병세정제': 977500000, '청소솔': 1350000000, '기저귀': 3000000000},
    9:  {'젖병': 2400000000, '젖꼭지': 1000000000, '바디워시': 1500000000, '물티슈': 6000000000, '젖병세정제': 1150000000, '청소솔': 2000000000, '기저귀': 2000000000},
    10: {'젖병': 2650000000, '젖꼭지': 1000000000, '바디워시': 2350000000, '물티슈': 7000000000, '젖병세정제': 1240000000, '청소솔': 2950000000, '기저귀': 2000000000},
    11: {'젖병': 2700000000, '젖꼭지': 1000000000, '바디워시': 2350000000, '물티슈': 7800000000, '젖병세정제': 1350000000, '청소솔': 2950000000, '기저귀': 2000000000},
    12: {'젖병': 2700000000, '젖꼭지': 1000000000, '바디워시': 2350000000, '물티슈': 8300000000, '젖병세정제': 1350000000, '청소솔': 2300000000, '기저귀': 2000000000},
}

CATEGORIES = ['젖병', '젖꼭지', '바디워시', '물티슈', '젖병세정제', '청소솔', '기저귀']
COMPANY_OPTIONS = ['엔젤', '엔젤엔손스', '종합']   # 종합이 제일 오른쪽
DATA_DIR = Path(__file__).parent / 'data'
DATA_DIR.mkdir(exist_ok=True)


# ─── 카테고리 분류 ─────────────────────────────────────────────────────────────
def categorize(name):
    n = str(name).lower()
    if 'tã quần' in n or 'ta quan' in n:
        return '기저귀'
    if ('khăn ướt' in n or 'khan uot' in n) \
            and 'nước rửa' not in n and 'nuoc rua' not in n \
            and 'sữa tắm' not in n and 'sua tam' not in n \
            and 'nước giặt' not in n and 'nuoc giat' not in n:
        return '물티슈'
    if 'nước giặt' in n or 'nuoc giat' in n:
        return '세탁세제'
    if 'sữa tắm' in n or 'sua tam' in n or 'bọt tắm' in n or 'bot tam' in n \
            or 'bọt rửa tay' in n or 'bot rua tay' in n:
        return '바디워시'
    if 'dụng cụ' in n or 'dung cu' in n:
        return '청소솔'
    if 'nước rửa bình' in n or 'nuoc rua binh' in n:
        return '젖병세정제'
    if 'núm' in n or ('num' in n and 'binh' not in n and 'nuoc' not in n) \
            or 'ống hút thông minh' in n or 'ong hut thong minh' in n:
        return '젖꼭지'
    is_bottle = ('bình sữa' in n or 'binh sua' in n
                 or 'bình ống hút' in n or 'binh ong hut' in n
                 or 'nắp đậy' in n or 'nap day' in n
                 or 'phễu rót' in n or 'pheu rot' in n
                 or ('ống hút' in n and 'thông minh' not in n))
    if is_bottle:
        return '젖병'
    return '기타'


# ─── 엑셀 시트 파싱 ────────────────────────────────────────────────────────────
def parse_sheet(ws):
    rows = list(ws.values)
    if not rows:
        return {}

    header_idx = None
    name_col = None
    rev_col = None

    for i, row in enumerate(rows):
        row_lower = [str(c).lower().strip() if c is not None else '' for c in row]
        has_name = any('tên' in c or ('ten' in c and 'san' in c) for c in row_lower)
        has_rev = any('doanh' in c for c in row_lower)
        if has_name and has_rev:
            header_idx = i
            for j, h in enumerate(row_lower):
                if ('tên' in h or ('ten' in h and 'san' in h)) and name_col is None:
                    name_col = j
                if 'doanh' in h and rev_col is None:
                    rev_col = j
            break

    if header_idx is None or name_col is None or rev_col is None:
        return {}

    result = {cat: 0.0 for cat in CATEGORIES}

    for row in rows[header_idx + 1:]:
        if not row or len(row) <= max(name_col, rev_col):
            continue
        name = row[name_col]
        rev = row[rev_col]
        if name is None:
            continue
        try:
            rev_val = float(str(rev).replace(',', '').replace(' ', '')) if rev is not None else 0.0
        except (ValueError, TypeError):
            rev_val = 0.0
        if rev_val <= 0:
            continue
        cat = categorize(str(name))
        if cat in result:
            result[cat] += rev_val

    return result


# ─── Gist / 로컬 저장소 ────────────────────────────────────────────────────────
def _use_gist():
    try:
        return bool(st.secrets.get('GIST_TOKEN') and st.secrets.get('GIST_ID'))
    except Exception:
        return False

def _gist_request(method, data=None):
    token = st.secrets['GIST_TOKEN']
    gist_id = st.secrets['GIST_ID']
    url = f'https://api.github.com/gists/{gist_id}'
    body = json.dumps(data).encode() if data else None
    req = urllib.request.Request(url, data=body, method=method, headers={
        'Authorization': f'token {token}',
        'Accept': 'application/vnd.github.v3+json',
        'Content-Type': 'application/json',
        'User-Agent': 'sales-dashboard',
    })
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read())

def _load_gist_records():
    try:
        res = _gist_request('GET')
        content = res['files']['sales_records.json']['content']
        return {int(k): v for k, v in json.loads(content).items()}
    except Exception:
        return {}

def _save_gist_records(records):
    payload = {str(k): v for k, v in records.items()}
    _gist_request('PATCH', {
        'files': {'sales_records.json': {'content': json.dumps(payload, ensure_ascii=False, indent=2)}}
    })

def save_record(month, date_label, actual):
    target = ANNUAL_TARGETS[month]
    pct = {cat: round(actual.get(cat, 0) / target[cat] * 100, 1) if target[cat] else 0.0 for cat in CATEGORIES}
    record = {
        'month': month,
        'date_label': date_label,
        'saved_at': datetime.now().isoformat(),
        'actual': {k: float(v) for k, v in actual.items()},
        'target': {k: float(v) for k, v in target.items()},
        'pct': pct,
    }
    if _use_gist():
        all_records = _load_gist_records()
        all_records[month] = record
        _save_gist_records(all_records)
    else:
        path = DATA_DIR / f'2026_{month:02d}.json'
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(record, f, ensure_ascii=False, indent=2)

def load_history():
    if _use_gist():
        return _load_gist_records()
    records = {}
    for fp in sorted(DATA_DIR.glob('2026_*.json')):
        m = re.match(r'2026_(\d+)', fp.stem)
        if m:
            with open(fp, encoding='utf-8') as f:
                records[int(m.group(1))] = json.load(f)
    return records


# ─── 포맷 ──────────────────────────────────────────────────────────────────────
def fmt_vnd(val):
    val = float(val)
    if val >= 1e9:
        return f"{val / 1e9:.2f} tỷ"
    if val >= 1e6:
        return f"{val / 1e6:.0f} triệu"
    return f"{val:,.0f}"


# ─── 카테고리 아이콘 ───────────────────────────────────────────────────────────
CAT_ICON = {
    '젖병': '🍼', '젖꼭지': '🔵', '바디워시': '🧴',
    '물티슈': '🧻', '젖병세정제': '🫧', '청소솔': '🪣', '기저귀': '👶'
}

# ─── 회사 구분 (엔젤 / 엔젤엔손스 / 종합) ───────────────────────────────────────
# 기저귀 실적 중 record['diaper_as'] 가 엔젤엔손스(A&S) 몫, 나머지는 엔젤. 기저귀 타겟은 절반씩.
# diaper_as 가 없는 달(A&S 원본 파일 없음)은 기저귀를 나누지 않는다.
def company_view(company, month, rec=None):
    """(카테고리 목록, 실적, 타겟) 반환. 해당 회사로 나눌 자료가 없으면 None"""
    actual = dict(rec['actual']) if rec else {c: 0 for c in CATEGORIES}
    target = dict(ANNUAL_TARGETS.get(month) or rec['target'])
    if company == '종합':
        return CATEGORIES, actual, target
    split = rec is None or 'diaper_as' in rec
    if company == '엔젤':
        if not split:
            return [c for c in CATEGORIES if c != '기저귀'], actual, target
        actual['기저귀'] = actual.get('기저귀', 0) - (rec or {}).get('diaper_as', 0)
        target['기저귀'] = target['기저귀'] / 2
        return CATEGORIES, actual, target
    if not split:
        return None
    return ['기저귀'], {'기저귀': (rec or {}).get('diaper_as', 0)}, {'기저귀': target['기저귀'] / 2}


# ─── 달성률 바 HTML ────────────────────────────────────────────────────────────
def render_bars(actual_data, target_data, date_label="", categories=CATEGORIES):
    total_actual = sum(float(actual_data.get(c, 0)) for c in categories)
    total_target = sum(float(target_data.get(c, 1)) for c in categories)
    total_pct = total_actual / total_target * 100 if total_target else 0
    under_count = sum(
        1 for c in categories
        if round(float(actual_data.get(c, 0)) / float(target_data.get(c, 1)) * 100, 1) < 100.0
    )

    def bar_colors(pct):
        if pct >= 100: return '#10b981', 'linear-gradient(90deg,#059669,#10b981)', '#d1fae5', '#065f46'
        if pct >= 70:  return '#f59e0b', 'linear-gradient(90deg,#d97706,#f59e0b)', '#fef3c7', '#92400e'
        return '#ef4444', 'linear-gradient(90deg,#dc2626,#ef4444)', '#fee2e2', '#991b1b'

    pct_card_color = '#10b981' if total_pct >= 100 else '#f59e0b' if total_pct >= 70 else '#ef4444'
    under_card_color = '#10b981' if under_count == 0 else '#ef4444'

    summary_html = f"""
    <style>
      .summary-grid {{ display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-bottom:24px; }}
      @media(max-width:600px) {{ .summary-grid {{ grid-template-columns:repeat(2,1fr); }} }}
      .s-card {{ background:#0f172a; border-radius:16px; padding:18px 16px; }}
      .s-label {{ font-size:11px; font-weight:600; letter-spacing:.06em; color:#64748b; text-transform:uppercase; margin-bottom:8px; }}
      .s-value {{ font-size:26px; font-weight:700; letter-spacing:-.5px; }}
    </style>
    <div class="summary-grid">
      <div class="s-card"><div class="s-label">전체 달성률</div><div class="s-value" style="color:{pct_card_color};">{total_pct:.1f}%</div></div>
      <div class="s-card"><div class="s-label">실적 합계</div><div class="s-value" style="color:#f1f5f9;">{fmt_vnd(total_actual)}</div></div>
      <div class="s-card"><div class="s-label">목표 합계</div><div class="s-value" style="color:#f1f5f9;">{fmt_vnd(total_target)}</div></div>
      <div class="s-card"><div class="s-label">미달 카테고리</div><div class="s-value" style="color:{under_card_color};">{under_count}개</div></div>
    </div>
    """

    items_html = ""
    for cat in categories:
        actual = float(actual_data.get(cat, 0))
        target = float(target_data.get(cat, 1))
        pct = actual / target * 100 if target else 0
        bar_w = min(pct, 100)
        solid, grad, bg_badge, text_badge = bar_colors(pct)
        icon = CAT_ICON.get(cat, '')

        over_badge = f'<span style="background:#d1fae5;color:#065f46;font-size:10px;font-weight:700;padding:3px 8px;border-radius:99px;margin-left:8px;letter-spacing:.04em;">OVER</span>' if pct > 100 else ''

        items_html += f"""
        <div style="margin-bottom:20px;">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
            <div style="display:flex;align-items:center;gap:8px;">
              <span style="font-size:16px;">{icon}</span>
              <span style="font-weight:600;font-size:14px;color:#1e293b;letter-spacing:-.2px;">{cat}</span>
              {over_badge}
            </div>
            <span style="font-weight:700;font-size:15px;color:{solid};">{pct:.1f}%</span>
          </div>
          <div style="background:#f1f5f9;border-radius:99px;height:10px;overflow:visible;position:relative;">
            <div style="width:{bar_w:.1f}%;background:{grad};height:100%;border-radius:99px;position:relative;">
              <div style="position:absolute;right:-1px;top:50%;transform:translateY(-50%);width:16px;height:16px;background:{solid};border-radius:50%;border:2px solid white;box-shadow:0 0 0 2px {solid}33;"></div>
            </div>
          </div>
          <div style="display:flex;justify-content:space-between;margin-top:6px;font-size:12px;color:#94a3b8;">
            <span>실적 <strong style="color:#475569;">{fmt_vnd(actual)}</strong></span>
            <span>목표 <strong style="color:#475569;">{fmt_vnd(target)}</strong></span>
          </div>
        </div>
        """

    total_solid, total_grad, _, _ = bar_colors(total_pct)
    total_bar_w = min(total_pct, 100)
    items_html += f"""
    <div style="margin-top:8px;padding-top:20px;border-top:1px solid #e2e8f0;">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
        <span style="font-weight:700;font-size:15px;color:#1e293b;">전체 합계</span>
        <span style="font-weight:700;font-size:16px;color:{total_solid};">{total_pct:.1f}%</span>
      </div>
      <div style="background:#f1f5f9;border-radius:99px;height:14px;overflow:visible;position:relative;">
        <div style="width:{total_bar_w:.1f}%;background:{total_grad};height:100%;border-radius:99px;position:relative;">
          <div style="position:absolute;right:-1px;top:50%;transform:translateY(-50%);width:20px;height:20px;background:{total_solid};border-radius:50%;border:2px solid white;box-shadow:0 0 0 3px {total_solid}33;"></div>
        </div>
      </div>
      <div style="display:flex;justify-content:space-between;margin-top:6px;font-size:12px;color:#94a3b8;">
        <span>실적 <strong style="color:#475569;">{fmt_vnd(total_actual)}</strong></span>
        <span>목표 <strong style="color:#475569;">{fmt_vnd(total_target)}</strong></span>
      </div>
    </div>
    """

    date_tag = f'<p style="font-size:12px;color:#94a3b8;margin:0 0 20px;letter-spacing:.02em;">{date_label} 기준</p>' if date_label else ''

    return f"""
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <div style="font-family:'Inter',sans-serif;background:#f8fafc;padding:20px;border-radius:16px;min-height:100px;">
      {date_tag}
      {summary_html}
      <div style="background:white;border-radius:16px;padding:24px;border:1px solid #e2e8f0;">
        {items_html}
      </div>
    </div>
    """



# ─── 앱 레이아웃 ───────────────────────────────────────────────────────────────
st.set_page_config(page_title="온라인 달성률", layout="wide", page_icon="📊")

st.markdown("""
<style>
  .block-container { padding-top: 1.5rem; }
</style>
""", unsafe_allow_html=True)

# ── 권한 확인 ─────────────────────────────────────────────────────────────────
if not st.session_state.get('role'):
    st.session_state['role'] = 'viewer'

is_admin = st.session_state.get('role') == 'admin'

# 제목 + 오른쪽 위 회사 스위치
col_ttl, col_sw = st.columns([5, 2])
with col_ttl:
    st.title("📊 2026년 온라인 매출 달성 현황")
with col_sw:
    st.markdown("<style>.st-key-company_switch{display:flex;flex-direction:column;align-items:flex-end;padding:4px 2px;overflow:visible !important;}.st-key-company_switch *{overflow:visible !important;}.st-key-company_switch button[data-testid=\"stBaseButton-segmented_controlActive\"],.st-key-company_switch button[aria-checked=\"true\"],.st-key-company_switch button[data-selected=\"true\"]{background:#10b981 !important;border-color:#10b981 !important;color:#ffffff !important;}</style>"
                "<div style='height:18px'></div>", unsafe_allow_html=True)
    with st.container(key="company_switch"):
        company = st.segmented_control("회사", COMPANY_OPTIONS, default="엔젤",
                                       key="company", label_visibility="collapsed")
company = company or "엔젤"
suffix = "" if company == "종합" else f" · {company}"

# ── 사이드바 ──────────────────────────────────────────────────────────────────
with st.sidebar:
    if is_admin:
        st.markdown("## 📗 Excel 업로드")
        st.markdown("---")
    else:
        with st.expander("🔑 관리자 로그인"):
            apwd = st.text_input("관리자 비밀번호", type="password", key="admin_pw_input")
            if st.button("로그인", key="admin_login_btn"):
                if apwd == st.secrets.get("ADMIN_PASSWORD", ""):
                    st.session_state['role'] = 'admin'
                    st.rerun()
                else:
                    st.error("비밀번호가 틀렸습니다.")
        st.markdown("---")
    uploaded = st.file_uploader("📗 Excel 업로드", type=['xlsx'], label_visibility='visible') if is_admin else None

    if uploaded:
        file_bytes = uploaded.read()
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        sheets = wb.sheetnames
        thang_sheets = [s for s in sheets if re.search(r'th[aá]ng', s, re.IGNORECASE)]

        if not thang_sheets:
            st.error("THÁNG XX 시트를 찾을 수 없습니다.")
        else:
            # 시트가 여러 개면 선택, 하나면 자동
            if len(thang_sheets) > 1:
                selected_sheet = st.selectbox("시트 선택", thang_sheets)
            else:
                selected_sheet = thang_sheets[0]
                st.caption(f"📄 시트: {selected_sheet}")

            m_match = re.search(r'(\d+)', selected_sheet)
            month_num = int(m_match.group(1)) if m_match else None

            if month_num:
                ws = wb[selected_sheet]
                actual = parse_sheet(ws)
                if not actual or all(v == 0 for v in actual.values()):
                    st.error("데이터를 읽지 못했습니다. 시트 구조를 확인해 주세요.")
                else:
                    today = datetime.now()
                    date_label = f"{today.month}월 {today.day}일"
                    total = sum(actual.values())
                    st.success(f"✅ {month_num}월 데이터 인식 완료 — 합계 {total/1e9:.2f} tỷ")
                    if st.button("💾 저장", use_container_width=True, type="primary"):
                        save_record(month_num, date_label, actual)
                        st.success(f"{month_num}월 기록 저장 완료!")
                        st.rerun()

    st.markdown("---")
    st.markdown("### 📌 목표매출 기준\n2026년 연간 목표매출표")

# ── 월별 히스토리 버튼 ────────────────────────────────────────────────────────
history = load_history()

st.markdown("### 📅 월별 기록")
cols = st.columns(12)
for month, col in zip(range(1, 13), cols):
    with col:
        view = company_view(company, month, history[month]) if month in history else None
        if view:
            cats, act, tgt = view
            if company == '종합':
                pcts = list(history[month]['pct'].values())
            else:
                pcts = [act.get(c, 0) / tgt[c] * 100 for c in cats if tgt.get(c)]
            avg = sum(pcts) / len(pcts) if pcts else 0
            icon = "✅" if avg >= 90 else "🟡" if avg >= 70 else "🔴"
            label = f"{icon} {month}월"
        else:
            label = f"⬜ {month}월"

        if st.button(label, key=f"m{month}", use_container_width=True):
            st.session_state['view_month'] = month

st.markdown("---")

# ── 메인 결과 표시 ────────────────────────────────────────────────────────────
view_month = st.session_state.get('view_month')
result = st.session_state.get('result')

if view_month and view_month in history:
    rec = history[view_month]
    st.subheader(f"📈 {view_month}월 달성 현황{suffix}")
    view = company_view(company, view_month, rec)
    if view is None:
        st.info("이 달은 엔젤엔손스 매출을 따로 구분할 자료가 없습니다. '종합'에서 확인해 주세요.")
    else:
        cats, actual, target = view
        if company == '엔젤' and '기저귀' not in cats:
            st.caption("이 달은 기저귀를 회사별로 구분할 자료가 없어 기저귀를 제외했습니다. '종합'에서 확인해 주세요.")
        html = render_bars(actual, target, rec.get('date_label', ''), cats)
        components.html(html, height=1000 if len(cats) > 1 else 460, scrolling=False)

elif view_month:
    # 데이터 없는 달 — 목표치만 표시
    cats, empty_actual, target = company_view(company, view_month)
    st.subheader(f"📈 {view_month}월 목표 현황{suffix}")
    st.caption("아직 실적 데이터가 없습니다. 목표치만 표시합니다.")
    html = render_bars(empty_actual, target, "", cats)
    components.html(html, height=1000 if len(cats) > 1 else 460, scrolling=False)

elif result:
    month = result['month']
    target = ANNUAL_TARGETS[month]
    st.subheader(f"📈 {month}월 달성 현황")
    html = render_bars(result['actual'], target, result['date_label'])
    components.html(html, height=1000, scrolling=False)

else:
    st.info("왼쪽에서 파일을 업로드하고 분석을 실행하세요. 또는 위 월 버튼을 클릭하면 저장된 기록을 볼 수 있습니다.")
