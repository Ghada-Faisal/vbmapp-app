import io
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from docx import Document

# 1. إعداد الصفحة بدون شريط جانبي لتظهر كمنصة ويب حديثة
st.set_page_config(
    page_title="G-Ai VBMAPP Studio",
    page_icon="🧠",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# 2. حقن تنسيقات CSS لمحاكاة التصميم الحديث وفرض RTL
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700&display=swap');

html, body, [data-testid="stAppViewContainer"] {
    direction: RTL;
    text-align: right;
    font-family: 'Cairo', sans-serif;
    background-color: #f8f9fa;
}

/* إخفاء عناصر Streamlit الافتراضية */
#MainMenu, footer, header {visibility: hidden;}

/* ترويسة الترحيب المركزية */
.hero-section {
    text-align: center;
    padding: 20px 0 10px 0;
}
.hero-sub {
    color: #888;
    font-size: 14px;
    margin-bottom: 8px;
}
.hero-title {
    font-size: 32px;
    font-weight: 700;
    color: #2d3436;
    margin: 5px 0;
}
.hero-desc {
    color: #636e72;
    font-size: 15px;
    margin-bottom: 20px;
}

/* تخصيص الأزرار لتشبه البطاقات */
div.stButton > button {
    width: 100%;
    border-radius: 16px;
    border: 1px solid #e2e8f0;
    background-color: #ffffff;
    color: #2d3436;
    padding: 16px 10px;
    font-weight: 600;
    transition: all 0.2s ease;
    box-shadow: 0 2px 6px rgba(0,0,0,0.02);
}
div.stButton > button:hover {
    border-color: #e84393;
    background-color: #fff0f6;
    color: #e84393;
    transform: translateY(-2px);
}

/* زر التنفيذ الرئيسي الوردي */
.primary-btn div.stButton > button {
    background-color: #e84393 !important;
    color: white !important;
    border: none !important;
    border-radius: 50px !important;
}
</style>
""",
    unsafe_allow_html=True,
)

# 3. الترويسة المركزية
st.markdown(
    """
<div class="hero-section">
    <div class="hero-sub">أهلاً بكِ في استوديو التحليل السلوكي • إشراف: غادة فيصل IBA & QASP-S</div>
    <div class="hero-title">ماذا نُنشئ اليوم؟</div>
    <div class="hero-desc">صفِ بيانات الحالة أو اختاري الأداة السريرية لتوليد الخطة والرسوم البيانية فوراً</div>
</div>
""",
    unsafe_allow_html=True,
)

# مبدّل الوضع العلوي
mode = st.radio(
    "وضع التشغيل",
    ["استدلال حتمي كامل", "مساعد صياغة الأهداف"],
    horizontal=True,
    label_visibility="collapsed",
)

# 4. الحاوية الرئيسية
with st.container():
  col_input, col_btn = st.columns([5, 1])
  with col_input:
    case_input = st.text_input(
        "بيانات الحالة",
        placeholder=(
            "أدخلي معرّف الحالة والدرجات أو الصقي مصفوفة التقييم هنا..."
        ),
        label_visibility="collapsed",
    )
  with col_btn:
    st.markdown('<div class="primary-btn">', unsafe_allow_html=True)
    run_quick = st.button("⬅ تشغيل")
    st.markdown("</div>", unsafe_allow_html=True)

  # أشرطة الفلترة السريعة
  f1, f2, f3 = st.columns(3)
  with f1:
    level = st.selectbox(
        "المستوى النمائي",
        ["المستوى الأول (0-18 شهر)", "المستوى الثاني", "المستوى الثالث"],
        label_visibility="collapsed",
    )
  with f2:
    domain = st.selectbox(
        "المجال المستهدف",
        ["تقييم شامل", "السلوك اللفظي", "العوائق السلوكية"],
        label_visibility="collapsed",
    )
  with f3:
    case_id = st.text_input(
        "كود الحالة",
        value="4180",
        placeholder="كود الملف",
        label_visibility="collapsed",
    )

  st.markdown(
      "<p style='font-size:13px; color:#888; margin-top:15px;'>اختر ما تريد"
      " إنشاءه:</p>",
      unsafe_allow_html=True,
  )

  # 5. شبكة البطاقات (Grid 4x2)
  if "selected_tool" not in st.session_state:
    st.session_state.selected_tool = "تقييم VB-MAPP"

  r1c1, r1c2, r1c3, r1c4 = st.columns(4)
  with r1c1:
    if st.button("📊\n\nتقييم VB-MAPP"):
      st.session_state.selected_tool = "تقييم VB-MAPP"
  with r1c2:
    if st.button("🚧\n\nتحليل العوائق"):
      st.session_state.selected_tool = "تحليل العوائق"
  with r1c3:
    if st.button("🎯\n\nخطة ITP فردية"):
      st.session_state.selected_tool = "خطة ITP فردية"
  with r1c4:
    if st.button("🧩\n\nمنهج كارولينا"):
      st.session_state.selected_tool = "منهج كارولينا"

  r2c1, r2c2, r2c3, r2c4 = st.columns(4)
  with r2c1:
    if st.button("📋\n\nورقة جمع بيانات"):
      st.session_state.selected_tool = "ورقة جمع بيانات"
  with r2c2:
    if st.button("🛡️\n\nبروتوكولات تأسيسية"):
      st.session_state.selected_tool = "بروتوكولات تأسيسية"
  with r2c3:
    if st.button("📈\n\nلوحة مؤشرات BI"):
      st.session_state.selected_tool = "لوحة مؤشرات BI"
  with r2c4:
    if st.button("📑\n\nتقرير ولي الأمر"):
      st.session_state.selected_tool = "تقرير ولي الأمر"

  # وسوم الإجراءات السريعة
  st.markdown(
      "<p style='font-size:12px; color:#999; margin-top:15px;'>ابدأ بهذه"
      " القوالب الجاهزة:</p>",
      unsafe_allow_html=True,
  )
  t1, t2, t3, t4 = st.columns(4)
  with t1:
    st.caption("🏷️ بروتوكول الانتظار")
  with t2:
    st.caption("🏷️ قبول الرفض (لا)")
  with t3:
    st.caption("🏷️ سحب التلقين")
  with t4:
    st.caption("🏷️ معيار التعميم 3×3")

# 6. منطقة العمل التفاعلية للأداة المختارة
st.divider()
st.subheader(f"الأداة النشطة: {st.session_state.selected_tool} (كود {case_id})")

with st.expander("إدخال مصفوفة الدرجات الرقمية للحالة", expanded=True):
  c1, c2, c3, c4 = st.columns(4)
  mand = c1.number_input("الطلب (Mand)", 0.0, 15.0, 3.5, 0.5)
  tact = c2.number_input("التسمية (Tact)", 0.0, 15.0, 6.5, 0.5)
  listener = c3.number_input("المستمع (Listener)", 0.0, 15.0, 4.0, 0.5)
  vpmts = c4.number_input("المطابقة (VP-MTS)", 0.0, 15.0, 11.5, 0.5)

  b_total = c1.number_input("إجمالي العوائق", 0, 96, 52)
  t_score = c2.number_input("مؤشر الانتقال", 0, 90, 25)

  generate = st.button("🚀 توليد التقرير والرسوم البيانية الآن")

if generate or run_quick:
  total_m = mand + tact + listener + vpmts
  fig, ax = plt.subplots(figsize=(8, 3.5))
  domains = ["VP-MTS", "Tact", "Listener", "Mand"]
  vals = [vpmts, tact, listener, mand]
  ax.barh(domains, vals, color="#e84393", height=0.55)
  ax.axvline(5, color="#00b894", linestyle="--", label="Level 1")
  ax.axvline(10, color="#fdcb6e", linestyle="--", label="Level 2")
  ax.set_xlim(0, 16)
  ax.set_title(
      f"Case {case_id} - Operant Profile ({st.session_state.selected_tool})"
  )
  ax.legend(loc="lower right")
  st.pyplot(fig)

  # زر تصدير Word
  doc = Document()
  doc.add_heading(
      f"{st.session_state.selected_tool} - حالة كود {case_id}", level=1
  )
  doc.add_paragraph(
      "إشراف: غادة فيصل، محلل سلوك دولي معتمد IBA & QASP-S"
  )
  doc.add_paragraph(
      f"مجموع المعالم المدخلة: {total_m} | العوائق: {b_total} | الانتقال:"
      f" {t_score}"
  )
  buf = io.BytesIO()
  doc.save(buf)

  st.download_button(
      "📥 تحميل الملف بصيغة Word",
      data=buf.getvalue(),
      file_name=f"تقرير_{case_id}.docx",
  )
