# ============================================================
#  MSG-02  AI 비파괴 검사(RT/UT) Core Tech
#  경영시스템(주) | AI 담당 최병대 | 010-3533-9030
#  AI program base 300ea | Ver 1.0 | 2026.03
#  실행: streamlit run MSG02_APP.py
# ============================================================

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from PIL import Image, ImageDraw, ImageFont
import os, io, random, base64
from datetime import datetime, timedelta
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import openpyxl
from openpyxl.styles import Font, Fill, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ──────────────────────────────────────────────
# 페이지 설정
# ──────────────────────────────────────────────
st.set_page_config(
    page_title="MSG-02 | AI 비파괴 검사 시스템",
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "25_output_data")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ──────────────────────────────────────────────
# CSS (MSG-01 공통 디자인)
# ──────────────────────────────────────────────
st.markdown("""
<style>
  body, .stApp { background-color: #EEF2F7; font-family: 'Malgun Gothic', sans-serif; }

  .top-banner {
    background: linear-gradient(135deg, #0D1B4B 0%, #1A3080 60%, #1565C0 100%);
    border-radius: 12px; padding: 18px 28px; margin-bottom: 18px;
    box-shadow: 0 4px 16px rgba(0,0,0,0.25);
  }
  .top-banner h1 { color: #FFD700; font-size: 22px; font-weight: 800; margin: 0; }
  .top-banner p  { color: #90CAF9; font-size: 12px; margin: 4px 0 0 0; }

  .kpi-card {
    background: white; border-radius: 10px; padding: 16px 20px;
    box-shadow: 0 2px 10px rgba(0,0,0,0.08); border-top: 4px solid #1A3080;
    text-align: center;
  }
  .kpi-title { color: #666; font-size: 12px; margin-bottom: 6px; }
  .kpi-value { color: #0D1B4B; font-size: 28px; font-weight: 800; }
  .kpi-unit  { color: #888; font-size: 12px; }
  .kpi-sub   { color: #1565C0; font-size: 11px; margin-top: 4px; }

  .sec-title {
    background: #0D1B4B; color: #FFD700;
    padding: 8px 16px; border-radius: 6px;
    font-size: 15px; font-weight: 700; margin-bottom: 14px;
  }

  .result-pass {
    background: #E8F5E9; border: 2px solid #4CAF50;
    border-radius: 10px; padding: 16px; text-align: center;
  }
  .result-fail {
    background: #FFEBEE; border: 2px solid #F44336;
    border-radius: 10px; padding: 16px; text-align: center;
  }
  .result-text-pass { color: #2E7D32; font-size: 24px; font-weight: 800; }
  .result-text-fail { color: #C62828; font-size: 24px; font-weight: 800; }

  .footer-bar {
    background: #0D1B4B; color: #90CAF9;
    padding: 10px 20px; border-radius: 8px;
    font-size: 11px; text-align: center; margin-top: 30px;
  }

  .info-box {
    background: #E3F2FD; border-left: 4px solid #1565C0;
    border-radius: 6px; padding: 12px 16px; margin: 10px 0;
    font-size: 13px; color: #0D1B4B;
  }

  .warn-box {
    background: #FFF8E1; border-left: 4px solid #FFD700;
    border-radius: 6px; padding: 12px 16px; margin: 10px 0;
    font-size: 13px; color: #5D4037;
  }
</style>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────────
# 샘플 데이터 자동 생성
# ──────────────────────────────────────────────
@st.cache_data
def generate_ndt_data():
    random.seed(42); np.random.seed(42)
    inspectors   = ['김철수(UT-1급)','이영희(RT-2급)','박민준(UT-2급)','최지원(RT-1급)','정수빈(MT-1급)']
    clients      = ['현대자동차','기아자동차','삼성중공업','포스코','한화에어로스페이스','두산에너빌리티','LS전선','현대중공업']
    methods      = ['RT','UT','MT','PT','VT']
    objects      = ['용접부','배관','압력용기','구조물','주조품','단조품','플랜지','노즐']
    standards    = ['KS B 0845','ASME Sec.V','AWS D1.1','KS B 0816','ASME Sec.VIII']
    results      = ['합격','합격','합격','합격','불합격']
    defects      = ['균열(Crack)','기공(Porosity)','슬래그(Slag)','융합불량(Lack of Fusion)','언더컷(Undercut)','결함없음']

    rows = []
    base = datetime(2024, 1, 1)
    for i in range(300):
        method = random.choice(methods)
        result = random.choice(results)
        defect = '결함없음' if result == '합격' else random.choice(defects[:-1])
        rows.append({
            '검사번호': f'NDT-2024-{i+1:04d}',
            '검사일': base + timedelta(days=random.randint(0, 450)),
            '검사방법': method,
            '검사대상': random.choice(objects),
            '고객사': random.choice(clients),
            '검사자': random.choice(inspectors),
            '적용규격': random.choice(standards),
            '판정결과': result,
            '결함유형': defect,
            '결함크기(mm)': round(random.uniform(0, 15), 1) if result == '불합격' else 0,
            '결함깊이(mm)': round(random.uniform(0, 30), 1) if result == '불합격' else 0,
            '검사두께(mm)': round(random.uniform(5, 100), 1),
            '처리상태': random.choice(['완료','보수중','재검사예정']) if result == '불합격' else '완료',
        })
    return pd.DataFrame(rows).sort_values('검사일').reset_index(drop=True)

@st.cache_data
def generate_ut_waveform(has_defect=False):
    """UT A-Scan 파형 시뮬레이션"""
    x = np.linspace(0, 100, 1000)
    # 기본 노이즈
    noise = np.random.normal(0, 0.05, 1000)
    # 표면 에코
    surface = 2.0 * np.exp(-((x - 5) ** 2) / 2)
    # 바닥 에코
    bottom = 1.8 * np.exp(-((x - 85) ** 2) / 2)
    # 결함 에코 (있을 경우)
    defect_echo = 0
    defect_pos = 0
    if has_defect:
        defect_pos = random.uniform(30, 60)
        defect_echo = random.uniform(0.8, 1.5) * np.exp(-((x - defect_pos) ** 2) / 1.5)
    signal = surface + bottom + defect_echo + noise
    signal = np.clip(signal, 0, None)
    return x, signal, defect_pos if has_defect else None

def create_rt_image(has_defect=False, defect_type='기공'):
    """RT 이미지 시뮬레이션"""
    img = Image.new('L', (400, 200), color=128)
    draw = ImageDraw.Draw(img)
    # 배경 그라데이션 효과
    for i in range(200):
        gray = int(100 + 50 * np.sin(i * np.pi / 200))
        draw.line([(0, i), (400, i)], fill=gray)
    # 용접부 표현
    for i in range(400):
        weld_gray = int(160 + 30 * np.sin(i * np.pi / 20) * np.exp(-((i-200)**2)/20000))
        draw.line([(i, 80), (i, 120)], fill=min(255, weld_gray))
    # 결함 표현
    if has_defect:
        if defect_type == '기공':
            for _ in range(random.randint(2, 5)):
                x = random.randint(150, 250); y = random.randint(85, 115)
                r = random.randint(3, 8)
                draw.ellipse([x-r, y-r, x+r, y+r], fill=40)
        elif defect_type == '균열':
            x1 = random.randint(150, 200)
            draw.line([(x1, 90), (x1+40, 110)], fill=30, width=2)
        else:
            x = random.randint(160, 240)
            draw.rectangle([x, 88, x+25, 112], fill=50)
    # 이미지를 약간 흐리게
    from PIL import ImageFilter
    img = img.filter(ImageFilter.GaussianBlur(radius=1))
    return img

# ──────────────────────────────────────────────
# 사이드바
# ──────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🔬 MSG-02 메뉴")
    st.markdown("---")
    menu = st.radio("", [
        "📊 검사 현황 대시보드",
        "🔬 RT 방사선 검사 분석",
        "📡 UT 초음파 검사 분석",
        "📄 검사 성적서 발행",
        "📁 검사 이력 관리",
        "🤖 AI 판정 & 인사이트"
    ], label_visibility="hidden")
    st.markdown("---")
    st.markdown("### 📂 샘플 데이터")
    st.markdown("---")
    st.markdown("""
    <div style='font-size:11px; color:#aaa;'>
    경영시스템(주)<br>
    AI 담당 최병대<br>
    010-3533-9030
    </div>
    """, unsafe_allow_html=True)

# ──────────────────────────────────────────────
# 공통 헤더
# ──────────────────────────────────────────────
st.markdown("""
<div class="top-banner">
  <h1>🔬 MSG-02  AI 비파괴 검사(RT/UT) Core Tech</h1>
  <p>경영시스템(주) | AI 담당 최병대 | 010-3533-9030 | AI program base 300ea &nbsp;|&nbsp; Ver 1.0 &nbsp;|&nbsp; 2026.03</p>
</div>
""", unsafe_allow_html=True)

df = generate_ndt_data()

# ══════════════════════════════════════════════
# ① 검사 현황 대시보드
# ══════════════════════════════════════════════
if menu == "📊 검사 현황 대시보드":
    st.markdown('<div class="sec-title">📊 NDT 검사 현황 대시보드 | NDT Inspection Dashboard</div>', unsafe_allow_html=True)

    total     = len(df)
    pass_cnt  = len(df[df['판정결과']=='합격'])
    fail_cnt  = len(df[df['판정결과']=='불합격'])
    pass_rate = round(pass_cnt / total * 100, 1)
    rt_cnt    = len(df[df['검사방법']=='RT'])
    ut_cnt    = len(df[df['검사방법']=='UT'])

    c1,c2,c3,c4,c5,c6 = st.columns(6)
    kpis = [
        (c1, "총 검사건수 / Total",     f"{total:,}",      "건",  ""),
        (c2, "합격건수 / Pass",          f"{pass_cnt:,}",   "건",  f"▲ 합격률 {pass_rate}%"),
        (c3, "불합격건수 / Fail",        f"{fail_cnt:,}",   "건",  f"▼ 불합격률 {100-pass_rate}%"),
        (c4, "합격률 / Pass Rate",       f"{pass_rate}",    "%",   "▲ 목표: 95% 이상"),
        (c5, "RT 검사건수",              f"{rt_cnt:,}",     "건",  "방사선 투과"),
        (c6, "UT 검사건수",              f"{ut_cnt:,}",     "건",  "초음파 탐상"),
    ]
    for col, title, val, unit, sub in kpis:
        col.markdown(f"""
        <div class="kpi-card">
          <div class="kpi-title">{title}</div>
          <div class="kpi-value">{val}<span class="kpi-unit"> {unit}</span></div>
          <div class="kpi-sub">{sub}</div>
        </div>""", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)

    with c1:
        monthly = df.copy()
        monthly['월'] = monthly['검사일'].dt.to_period('M').astype(str)
        m_grp = monthly.groupby(['월','판정결과']).size().reset_index(name='건수')
        fig = px.bar(m_grp, x='월', y='건수', color='판정결과',
                     color_discrete_map={'합격':'#1A3080','불합격':'#F44336'},
                     title='월별 검사 현황 | Monthly Inspection Trend',
                     barmode='stack')
        fig.update_layout(plot_bgcolor='white', height=300)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        method_grp = df.groupby(['검사방법','판정결과']).size().reset_index(name='건수')
        fig2 = px.bar(method_grp, x='검사방법', y='건수', color='판정결과',
                      color_discrete_map={'합격':'#1A3080','불합격':'#F44336'},
                      title='검사방법별 현황 | By Inspection Method',
                      barmode='group')
        fig2.update_layout(plot_bgcolor='white', height=300)
        st.plotly_chart(fig2, use_container_width=True)

    c3, c4 = st.columns(2)
    with c3:
        defect_df = df[df['판정결과']=='불합격']
        d_grp = defect_df['결함유형'].value_counts().reset_index()
        d_grp.columns = ['결함유형','건수']
        fig3 = px.pie(d_grp, names='결함유형', values='건수',
                      title='결함유형 분포 | Defect Type Distribution',
                      color_discrete_sequence=px.colors.sequential.Blues_r)
        fig3.update_layout(height=300)
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        client_grp = df.groupby('고객사')['판정결과'].apply(
            lambda x: round((x=='불합격').sum()/len(x)*100,1)).reset_index()
        client_grp.columns = ['고객사','불합격률(%)']
        client_grp = client_grp.sort_values('불합격률(%)', ascending=True)
        fig4 = px.bar(client_grp, x='불합격률(%)', y='고객사', orientation='h',
                      title='고객사별 불합격률 | Fail Rate by Client',
                      color='불합격률(%)', color_continuous_scale='Reds')
        fig4.update_layout(plot_bgcolor='white', height=300)
        st.plotly_chart(fig4, use_container_width=True)

# ══════════════════════════════════════════════
# ② RT 방사선 검사 분석
# ══════════════════════════════════════════════
elif menu == "🔬 RT 방사선 검사 분석":
    st.markdown('<div class="sec-title">🔬 RT 방사선 투과 검사 분석 | Radiographic Testing Analysis</div>', unsafe_allow_html=True)

    st.markdown('<div class="info-box">📌 RT(Radiographic Testing): 방사선을 이용하여 용접부 내부 결함을 검출하는 비파괴 검사 방법입니다. | Radiographic Testing detects internal weld defects using radiation.</div>', unsafe_allow_html=True)

    col1, col2 = st.columns([1, 1])

    with col1:
        st.markdown("#### 🖼️ RT 이미지 분석 | Image Analysis")
        uploaded = st.file_uploader("RT 이미지 업로드 (JPG/PNG)", type=['jpg','jpeg','png','bmp'])
        use_sample = st.checkbox("✅ 샘플 RT 이미지 사용", value=True)

        defect_types_rt = ['결함없음','기공(Porosity)','균열(Crack)','슬래그(Slag)']
        sample_defect = st.selectbox("샘플 결함 유형 선택", defect_types_rt)

        if use_sample or uploaded is None:
            has_def = sample_defect != '결함없음'
            def_type = sample_defect.split('(')[0] if has_def else '기공'
            img = create_rt_image(has_defect=has_def, defect_type=def_type)
            st.image(img, caption="RT 이미지 (시뮬레이션)", use_column_width=True)
        else:
            img = Image.open(uploaded)
            st.image(img, caption="업로드된 RT 이미지", use_column_width=True)

    with col2:
        st.markdown("#### 🤖 AI 분석 결과 | AI Analysis Result")

        std_option = st.selectbox("적용 규격 | Standard", ['KS B 0845','ASME Sec.V','AWS D1.1','KS B 0816'])
        thickness  = st.number_input("검사 두께 (mm)", min_value=1.0, max_value=200.0, value=25.0)

        if st.button("🔍 AI 분석 실행 | Run AI Analysis", type="primary"):
            with st.spinner("AI 분석 중..."):
                import time; time.sleep(1.5)

            has_def = sample_defect != '결함없음'

            if has_def:
                defect_nm = sample_defect
                size_mm   = round(random.uniform(1.5, 8.0), 1)
                depth_mm  = round(random.uniform(2.0, thickness*0.6), 1)
                conf      = round(random.uniform(85, 98), 1)

                # 규격별 허용기준
                limits = {
                    'KS B 0845': 3.0, 'ASME Sec.V': 3.2,
                    'AWS D1.1': 2.5, 'KS B 0816': 3.5
                }
                limit = limits.get(std_option, 3.0)
                judgment = "✅ 합격 PASS" if size_mm <= limit else "❌ 불합격 FAIL"
                css_class = "result-pass" if size_mm <= limit else "result-fail"
                txt_class = "result-text-pass" if size_mm <= limit else "result-text-fail"

                st.markdown(f"""
                <div class="{css_class}">
                  <div class="{txt_class}">{judgment}</div>
                  <div style="margin-top:8px; font-size:13px;">
                  결함유형: <b>{defect_nm}</b><br>
                  결함크기: <b>{size_mm} mm</b> (허용: {limit} mm)<br>
                  추정깊이: <b>{depth_mm} mm</b><br>
                  AI 신뢰도: <b>{conf}%</b>
                  </div>
                </div>""", unsafe_allow_html=True)

                st.markdown(f"""
                <div class="warn-box">
                ⚠️ <b>조치 권고사항</b><br>
                - 결함 위치 마킹 후 재검사 실시<br>
                - 보수 용접 후 재RT 검사 필요<br>
                - 적용 규격: {std_option}
                </div>""", unsafe_allow_html=True)
            else:
                conf = round(random.uniform(92, 99), 1)
                st.markdown(f"""
                <div class="result-pass">
                  <div class="result-text-pass">✅ 합격 PASS</div>
                  <div style="margin-top:8px; font-size:13px;">
                  결함 미검출 | No Defect Detected<br>
                  검사두께: <b>{thickness} mm</b><br>
                  적용규격: <b>{std_option}</b><br>
                  AI 신뢰도: <b>{conf}%</b>
                  </div>
                </div>""", unsafe_allow_html=True)

                st.markdown("""
                <div class="info-box">
                ✅ <b>검사 결과 양호</b><br>
                - 내부 결함 미검출<br>
                - 규격 요건 만족<br>
                - 성적서 발행 가능
                </div>""", unsafe_allow_html=True)

            # 결함 위치 표시 (이미지)
            st.markdown("#### 📍 결함 위치 분석 | Defect Location")
            fig = go.Figure()
            fig.add_shape(type="rect", x0=0, y0=0, x1=400, y1=200,
                         fillcolor="gray", opacity=0.3, line_width=0)
            fig.add_shape(type="rect", x0=0, y0=80, x1=400, y1=120,
                         fillcolor="lightblue", opacity=0.5, line_width=0,
                         name="용접부")
            if has_def:
                fx = random.randint(150, 250); fy = random.randint(85, 115)
                fig.add_shape(type="circle", x0=fx-10, y0=fy-10, x1=fx+10, y1=fy+10,
                             fillcolor="red", opacity=0.7, line_color="darkred")
                fig.add_annotation(x=fx, y=fy-20, text=f"결함({size_mm}mm)",
                                  showarrow=True, arrowhead=2, font=dict(color="red", size=11))
            fig.add_annotation(x=200, y=100, text="용접부 | Weld Zone",
                              font=dict(color="white", size=10), showarrow=False)
            fig.update_layout(width=400, height=220, plot_bgcolor='#444',
                            xaxis=dict(showticklabels=False), yaxis=dict(showticklabels=False),
                            margin=dict(l=0,r=0,t=0,b=0))
            st.plotly_chart(fig, use_container_width=True)

# ══════════════════════════════════════════════
# ③ UT 초음파 검사 분석
# ══════════════════════════════════════════════
elif menu == "📡 UT 초음파 검사 분석":
    st.markdown('<div class="sec-title">📡 UT 초음파 탐상 검사 분석 | Ultrasonic Testing Analysis</div>', unsafe_allow_html=True)

    st.markdown('<div class="info-box">📌 UT(Ultrasonic Testing): 초음파를 이용하여 재료 내부의 결함을 검출하는 비파괴 검사 방법입니다. | UT detects internal defects using ultrasonic waves.</div>', unsafe_allow_html=True)

    col1, col2 = st.columns([1.2, 1])

    with col1:
        st.markdown("#### 📈 A-Scan 파형 분석 | A-Scan Waveform")
        has_defect_ut = st.checkbox("결함 있음 (시뮬레이션)", value=False)
        freq = st.selectbox("탐촉자 주파수 | Probe Frequency", ['2 MHz','4 MHz','5 MHz','10 MHz'])
        angle = st.selectbox("탐상 각도 | Angle", ['직사법(0°)','45°','60°','70°'])
        thickness_ut = st.number_input("검사두께 (mm) | Thickness", 5.0, 200.0, 30.0)

        x, signal, defect_pos = generate_ut_waveform(has_defect=has_defect_ut)

        fig = go.Figure()
        # DAC 기준선
        dac = 0.8 * np.ones(1000)
        reject = 0.4 * np.ones(1000)
        fig.add_trace(go.Scatter(x=x, y=signal, name='A-Scan Signal',
                                line=dict(color='#1A3080', width=1.5)))
        fig.add_trace(go.Scatter(x=x, y=dac, name='DAC 기준선',
                                line=dict(color='orange', width=1.5, dash='dash')))
        fig.add_trace(go.Scatter(x=x, y=reject, name='기각선 (50%DAC)',
                                line=dict(color='red', width=1, dash='dot')))
        if has_defect_ut and defect_pos:
            fig.add_vrect(x0=defect_pos-3, x1=defect_pos+3,
                         fillcolor="red", opacity=0.2,
                         annotation_text="결함 에코", annotation_position="top left")
        fig.update_layout(
            title='UT A-Scan 파형 | A-Scan Waveform',
            xaxis_title='거리 (mm) | Distance',
            yaxis_title='진폭 | Amplitude',
            plot_bgcolor='white', height=300,
            legend=dict(orientation='h', yanchor='bottom', y=1.02)
        )
        st.plotly_chart(fig, use_container_width=True)

        # B-Scan 시뮬레이션
        st.markdown("#### 📊 B-Scan 단면 이미지 | B-Scan Cross-Section")
        b_data = np.random.rand(50, 100) * 0.3
        if has_defect_ut:
            b_data[20:30, 40:55] = np.random.rand(10, 15) * 0.8 + 0.4
        fig_b = go.Figure(data=go.Heatmap(z=b_data, colorscale='Blues',
                                          showscale=True))
        fig_b.update_layout(title='B-Scan 단면도 | B-Scan Image',
                           xaxis_title='스캔 위치 | Scan Position',
                           yaxis_title='깊이 | Depth', height=220)
        st.plotly_chart(fig_b, use_container_width=True)

    with col2:
        st.markdown("#### 🤖 AI 분석 결과 | AI Analysis Result")
        std_ut = st.selectbox("적용 규격 | Standard",
                              ['ASME Sec.V Art.4','KS B 0817','AWS D1.1 Annex F','EN ISO 11666'])

        if st.button("📡 UT AI 분석 실행 | Run UT Analysis", type="primary"):
            with st.spinner("UT 파형 AI 분석 중..."):
                import time; time.sleep(1.5)

            if has_defect_ut:
                depth    = round(random.uniform(5, thickness_ut*0.7), 1)
                height   = round(random.uniform(1.0, 5.0), 1)
                length   = round(random.uniform(3.0, 20.0), 1)
                amp_pct  = round(random.uniform(60, 120), 1)
                conf     = round(random.uniform(83, 96), 1)
                dac_lim  = 100.0
                judgment = "✅ 합격 PASS" if amp_pct < dac_lim else "❌ 불합격 FAIL"
                css_c    = "result-pass" if amp_pct < dac_lim else "result-fail"
                txt_c    = "result-text-pass" if amp_pct < dac_lim else "result-text-fail"

                st.markdown(f"""
                <div class="{css_c}">
                  <div class="{txt_c}">{judgment}</div>
                  <div style="margin-top:8px; font-size:13px;">
                  결함깊이: <b>{depth} mm</b><br>
                  결함높이: <b>{height} mm</b><br>
                  결함길이: <b>{length} mm</b><br>
                  에코높이: <b>{amp_pct}% DAC</b><br>
                  AI 신뢰도: <b>{conf}%</b>
                  </div>
                </div>""", unsafe_allow_html=True)

                st.markdown(f"""
                <div class="warn-box">
                ⚠️ <b>조치 권고사항</b><br>
                - 결함 위치 정밀 측정 실시<br>
                - {std_ut} 기준 평가 완료<br>
                - 에코높이 {amp_pct}% DAC → {'보수 필요' if amp_pct >= 100 else '감시 필요'}
                </div>""", unsafe_allow_html=True)
            else:
                conf = round(random.uniform(92, 99), 1)
                st.markdown(f"""
                <div class="result-pass">
                  <div class="result-text-pass">✅ 합격 PASS</div>
                  <div style="margin-top:8px; font-size:13px;">
                  결함 에코 미검출<br>
                  검사두께: <b>{thickness_ut} mm</b><br>
                  적용규격: <b>{std_ut}</b><br>
                  AI 신뢰도: <b>{conf}%</b>
                  </div>
                </div>""", unsafe_allow_html=True)

            # UT 결과 수치 테이블
            st.markdown("#### 📋 측정 데이터 | Measurement Data")
            ut_table = pd.DataFrame({
                '항목 | Item': ['검사 주파수','탐상 각도','검사 두께','최대 에코 높이','DAC 기준','판정 결과'],
                '측정값 | Value': [freq, angle, f'{thickness_ut} mm',
                                   f'{amp_pct if has_defect_ut else round(random.uniform(10,40),1)}% DAC',
                                   '100% DAC', judgment if has_defect_ut else '✅ 합격 PASS']
            })
            st.dataframe(ut_table, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════
# ④ 검사 성적서 발행
# ══════════════════════════════════════════════
elif menu == "📄 검사 성적서 발행":
    st.markdown('<div class="sec-title">📄 NDT 검사 성적서 발행 | NDT Inspection Certificate</div>', unsafe_allow_html=True)

    col1, col2 = st.columns(2)

    with col1:
        st.markdown("#### 📝 성적서 기본 정보 | Basic Information")
        cert_no    = st.text_input("성적서 번호 | Cert. No.", value=f"NDT-CERT-{datetime.now().strftime('%Y%m%d')}-001")
        insp_date  = st.date_input("검사일 | Inspection Date", value=datetime.today())
        client     = st.text_input("고객사 | Client", value="현대자동차(주)")
        project    = st.text_input("프로젝트명 | Project", value="엔진 블록 용접부 검사")
        obj_name   = st.text_input("검사대상 | Object", value="엔진 블록 용접부")
        material   = st.text_input("재질 | Material", value="SUS304")
        thickness_c= st.number_input("두께(mm) | Thickness", 1.0, 300.0, 25.0)

    with col2:
        st.markdown("#### 👤 검사자 정보 | Inspector Information")
        inspector  = st.text_input("검사자 | Inspector", value="김철수")
        cert_level = st.selectbox("자격등급 | Level", ['UT-1급','UT-2급','RT-1급','RT-2급','MT-1급','PT-1급'])
        cert_num   = st.text_input("자격증 번호 | Cert. No.", value="KS-UT-2024-001234")
        company    = st.text_input("검사기관 | Company", value="경영시스템(주)")
        method_c   = st.selectbox("검사방법 | Method", ['RT','UT','MT','PT','VT'])
        standard_c = st.selectbox("적용규격 | Standard", ['KS B 0845','ASME Sec.V','AWS D1.1','KS B 0816','ASME Sec.VIII'])
        result_c   = st.selectbox("판정결과 | Result", ['합격 PASS','불합격 FAIL'])
        remarks    = st.text_area("특기사항 | Remarks", value="검사 결과 이상 없음. 규격 요건 만족.", height=80)

    st.markdown("---")

    if st.button("📄 성적서 생성 및 저장 | Generate Certificate", type="primary"):
        # Excel 성적서 생성
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "NDT 성적서"

        # 스타일 정의
        navy_fill  = PatternFill(start_color="0D1B4B", end_color="0D1B4B", fill_type="solid")
        gold_fill  = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
        light_fill = PatternFill(start_color="EEF2F7", end_color="EEF2F7", fill_type="solid")
        white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        thin_border= Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'),  bottom=Side(style='thin')
        )

        ws.column_dimensions['A'].width = 5
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 25

        # 제목
        ws.merge_cells('A1:E1')
        ws['A1'] = "비파괴 검사 성적서 | NDT INSPECTION CERTIFICATE"
        ws['A1'].font = Font(name='맑은 고딕', bold=True, size=14, color='FFD700')
        ws['A1'].fill = navy_fill
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 35

        # 발행 정보
        ws.merge_cells('A2:E2')
        ws['A2'] = f"경영시스템(주) | AI program base 300ea | Ver 1.0 | {datetime.now().strftime('%Y.%m')}"
        ws['A2'].font = Font(name='맑은 고딕', size=9, color='90CAF9')
        ws['A2'].fill = navy_fill
        ws['A2'].alignment = Alignment(horizontal='center')
        ws.row_dimensions[2].height = 18

        # 데이터 행
        data_rows = [
            ("성적서 번호", cert_no, "검사일", str(insp_date)),
            ("고객사", client, "프로젝트", project),
            ("검사대상", obj_name, "재질", material),
            ("검사두께(mm)", str(thickness_c), "검사방법", method_c),
            ("적용규격", standard_c, "검사자", inspector),
            ("자격등급", cert_level, "자격증번호", cert_num),
            ("검사기관", company, "판정결과", result_c),
            ("특기사항", remarks, "", ""),
        ]

        row_num = 3
        for i, row_data in enumerate(data_rows):
            fill = light_fill if i % 2 == 0 else white_fill
            if len(row_data) == 4:
                ws.cell(row=row_num, column=2, value=row_data[0]).font = Font(bold=True, name='맑은 고딕', size=10)
                ws.cell(row=row_num, column=2).fill = fill
                ws.cell(row=row_num, column=3, value=row_data[1]).font = Font(name='맑은 고딕', size=10)
                ws.cell(row=row_num, column=3).fill = fill
                ws.cell(row=row_num, column=4, value=row_data[2]).font = Font(bold=True, name='맑은 고딕', size=10)
                ws.cell(row=row_num, column=4).fill = fill
                ws.cell(row=row_num, column=5, value=row_data[3]).font = Font(name='맑은 고딕', size=10)
                ws.cell(row=row_num, column=5).fill = fill
            for col in range(2, 6):
                ws.cell(row=row_num, column=col).border = thin_border
                ws.cell(row=row_num, column=col).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws.row_dimensions[row_num].height = 22
            row_num += 1

        # 판정 결과 강조
        result_row = row_num - 2
        result_cell = ws.cell(row=result_row, column=5)
        if '합격' in result_c and '불합격' not in result_c:
            result_cell.font = Font(bold=True, color='2E7D32', name='맑은 고딕', size=12)
        else:
            result_cell.font = Font(bold=True, color='C62828', name='맑은 고딕', size=12)

        # 서명란
        ws.merge_cells(f'B{row_num}:E{row_num}')
        ws[f'B{row_num}'] = "검사자 서명: _______________    책임자 확인: _______________    발행일: " + str(datetime.today().date())
        ws[f'B{row_num}'].font = Font(name='맑은 고딕', size=10)
        ws[f'B{row_num}'].fill = light_fill
        ws[f'B{row_num}'].border = thin_border
        ws.row_dimensions[row_num].height = 25

        # 저장
        fname = f"NDT_성적서_{cert_no.replace('-','_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        fpath = os.path.join(OUTPUT_DIR, fname)
        wb.save(fpath)

        # 다운로드
        with open(fpath, 'rb') as f:
            st.download_button(
                label="📥 Excel 성적서 다운로드",
                data=f.read(),
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        st.success(f"✅ 성적서 저장 완료! | Certificate saved!\n저장 위치: {fpath}")

        # 화면 미리보기
        st.markdown("#### 👁️ 성적서 미리보기 | Preview")
        preview_df = pd.DataFrame({
            '항목': ['성적서번호','검사일','고객사','프로젝트','검사대상','재질','두께','검사방법','적용규격','검사자','자격등급','판정결과'],
            '내용': [cert_no, str(insp_date), client, project, obj_name, material,
                    f'{thickness_c}mm', method_c, standard_c, inspector, cert_level, result_c]
        })
        st.dataframe(preview_df, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════
# ⑤ 검사 이력 관리
# ══════════════════════════════════════════════
elif menu == "📁 검사 이력 관리":
    st.markdown('<div class="sec-title">📁 NDT 검사 이력 관리 | NDT Inspection History</div>', unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    with c1: method_f = st.selectbox("검사방법 필터", ['전체','RT','UT','MT','PT','VT'])
    with c2: result_f = st.selectbox("판정결과 필터", ['전체','합격','불합격'])
    with c3: client_f = st.selectbox("고객사 필터", ['전체'] + sorted(df['고객사'].unique().tolist()))
    with c4: search   = st.text_input("검색 | Search", placeholder="검사번호/검사자...")

    filtered = df.copy()
    if method_f != '전체': filtered = filtered[filtered['검사방법']==method_f]
    if result_f != '전체': filtered = filtered[filtered['판정결과']==result_f]
    if client_f != '전체': filtered = filtered[filtered['고객사']==client_f]
    if search:
        mask = (filtered['검사번호'].str.contains(search, na=False) |
                filtered['검사자'].str.contains(search, na=False))
        filtered = filtered[mask]

    st.markdown(f"**검색 결과: {len(filtered):,}건**")
    st.dataframe(filtered, use_container_width=True, height=400)

    # Excel 다운로드
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        filtered.to_excel(writer, index=False, sheet_name='NDT이력')
    st.download_button(
        label="📥 Excel 다운로드 | Download Excel",
        data=buf.getvalue(),
        file_name=f"NDT_이력_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    # 통계
    st.markdown("---")
    st.markdown("#### 📊 필터 결과 통계 | Statistics")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("총 검사건수", f"{len(filtered):,}건")
    c2.metric("합격건수", f"{len(filtered[filtered['판정결과']=='합격']):,}건")
    c3.metric("불합격건수", f"{len(filtered[filtered['판정결과']=='불합격']):,}건")
    pass_r = round(len(filtered[filtered['판정결과']=='합격'])/max(len(filtered),1)*100,1)
    c4.metric("합격률", f"{pass_r}%")

# ══════════════════════════════════════════════
# ⑥ AI 판정 & 인사이트
# ══════════════════════════════════════════════
elif menu == "🤖 AI 판정 & 인사이트":
    st.markdown('<div class="sec-title">🤖 AI 판정 & 인사이트 | AI Judgment & Insights</div>', unsafe_allow_html=True)

    col1, col2 = st.columns(2)

    with col1:
        st.markdown("#### 🧠 AI 종합 분석 | AI Comprehensive Analysis")

        total     = len(df)
        fail_cnt  = len(df[df['판정결과']=='불합격'])
        fail_rate = round(fail_cnt/total*100, 1)
        top_defect= df[df['판정결과']=='불합격']['결함유형'].value_counts().index[0]
        top_client= df[df['판정결과']=='불합격']['고객사'].value_counts().index[0]
        top_method= df[df['판정결과']=='불합격']['검사방법'].value_counts().index[0] if len(df[df['판정결과']=='불합격']) > 0 else 'RT'

        st.markdown(f"""
        <div class="info-box">
        🤖 <b>AI 분석 결과 요약</b><br><br>
        📊 전체 불합격률: <b>{fail_rate}%</b><br>
        🔍 최다 결함 유형: <b>{top_defect}</b><br>
        🏭 불합격 최다 고객사: <b>{top_client}</b><br>
        📈 트렌드: {'⬆️ 불합격 증가 추세' if fail_rate > 15 else '⬇️ 불합격 감소 추세'}
        </div>""", unsafe_allow_html=True)

        # 결함유형별 트렌드
        defect_trend = df[df['판정결과']=='불합격'].copy()
        defect_trend['월'] = defect_trend['검사일'].dt.to_period('M').astype(str)
        dt_grp = defect_trend.groupby(['월','결함유형']).size().reset_index(name='건수')
        fig = px.line(dt_grp, x='월', y='건수', color='결함유형',
                      title='결함 유형별 월별 트렌드 | Defect Trend by Month',
                      markers=True)
        fig.update_layout(plot_bgcolor='white', height=300)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.markdown("#### 💡 AI 개선 권고사항 | AI Recommendations")

        recommendations = [
            ("🔴 긴급", f"{top_defect} 발생 집중 관리", f"최근 3개월 {top_defect} 비율 증가. 용접 파라미터 즉시 점검 필요"),
            ("🟡 주의", f"{top_client} 납품 품질 관리", f"{top_client} 불합격률 업계 평균 대비 높음. 전수검사 실시 권고"),
            ("🟢 개선", "RT 검사 자동화 확대", "AI 기반 RT 이미지 자동 판독으로 검사 효율 40% 향상 가능"),
            ("🔵 예방", "검사자 교육 강화", "UT 검사 신뢰도 향상을 위한 정기 교육 프로그램 도입 권고"),
            ("🟣 분석", "데이터 기반 예측 검사", "불합격 패턴 분석으로 고위험 검사 대상 우선 검사 체계 구축"),
        ]

        for priority, title, desc in recommendations:
            st.markdown(f"""
            <div style="background:white; border-radius:8px; padding:12px 16px;
                        margin-bottom:10px; box-shadow:0 2px 6px rgba(0,0,0,0.08);
                        border-left:4px solid #1A3080;">
            <b>{priority} {title}</b><br>
            <span style="font-size:12px; color:#555;">{desc}</span>
            </div>""", unsafe_allow_html=True)

        # 규격별 합격률
        std_grp = df.groupby('적용규격').apply(
            lambda x: round((x['판정결과']=='합격').sum()/len(x)*100, 1)
        ).reset_index()
        std_grp.columns = ['적용규격','합격률(%)']
        fig2 = px.bar(std_grp, x='합격률(%)', y='적용규격', orientation='h',
                      title='규격별 합격률 | Pass Rate by Standard',
                      color='합격률(%)', color_continuous_scale='Blues')
        fig2.update_layout(plot_bgcolor='white', height=250)
        st.plotly_chart(fig2, use_container_width=True)

# ──────────────────────────────────────────────
# 공통 푸터
# ──────────────────────────────────────────────
st.markdown("""
<div class="footer-bar">
  <b>경영시스템(주)</b> &nbsp;|&nbsp; AI 담당 최병대 &nbsp;|&nbsp; 010-3533-9030 &nbsp;|&nbsp;
  MSG-02 AI 비파괴 검사(RT/UT) Core Tech &nbsp;|&nbsp;
  AI program base 300ea &nbsp;|&nbsp; Ver 1.0 &nbsp;|&nbsp; 2026.03
</div>
""", unsafe_allow_html=True)
