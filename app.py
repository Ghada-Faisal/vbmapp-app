import io
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from docx import Document

# 1. إعداد الصفحة
st.set_page_config(
    page_title="G-Ai VBMAPP Studio",
    page_icon="🧠",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# 2. تنسيقات CSS متجاوبة للهاتف وتفرض RTL
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');

html, body, [data-testid="stAppViewContainer"] {
    direction: RTL;
    text-align: right;
    font-family: 'Cairo', sans-serif;
    background-color: #f8f9fa;
}

#MainMenu, footer, header {visibility: hidden;}

.hero-section {
    text-align: center;
    padding: 15px 0 8px 0;
}
.hero-sub {
    color: #718096;
    font-size: 13px;
    margin-bottom: 6px;
}
.hero-title {
    font-size: 28px;
    font-weight: 800;
    color: #1a202c;
    margin: 4px 0;
}
.hero-desc {
    color: #4a5568;
    font-size: 14px;
    margin-bottom: 16px;
}

/* أزرار البطاقات */
div.stButton > button {
    width: 100%;
    border-radius: 16px;
    border: 1.5px solid #e2e8f0;
    background-color: #ffffff;
    color: #2d3748;
    padding: 14px 8px;
    font-size: 14px;
    font-weight: 700;
    transition: all 0.2s ease;
    box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    min-height: 68px;
}
div.stButton > button:hover, div.stButton > button:focus {
    border-color: #e84393;
    background-color: #fff0f6;
    color: #e84393;
}

/* زر التشغيل الرئيسي الوردي */
.primary-btn div.stButton > button {
    background-color: #e84393 !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 16px !important;
    min-height: 48px !important;
    font-size: 15px !important;
    box-shadow: 0 4px 12px rgba(232, 67, 147, 0.25) !important;
}

/* بطاقات المؤشرات */
[data-testid="stMetric"] {
    background-color: #ffffff;
    border: 1px solid #edf2f7;
    padding: 12px 14px;
    border-radius: 16px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.02);
}
</style>
""",
    unsafe_allow_html=True,
)

# 3. الترويسة المركزية
st.markdown(
    """
<div class="hero-section">
    <div class="hero-sub">استوديو التحليل السلوكي المؤتمت • إشراف: غادة فيصل IBA & QASP-S</div>
    <div class="hero-title">ماذا نُنشئ اليوم؟</div>
    <div class="hero-desc">أدخلي بيانات الحالة أو اختاري الأداة السريرية لتوليد التحليل والرسوم البيانية فوراً</div>
</div>
""",
    unsafe_allow_html=True,
)

# مبدّل وضع التشغيل
mode = st.radio(
    "وضع التشغيل",
    ["استدلال حتمي كامل", "مساعد صياغة الأهداف"],
    horizontal=True,
    label_visibility="collapsed",
)

# 4. شريط الحالة السريع
col_id, col_age, col_btn = st.columns([2, 2, 1.5])
with col_id:
  case_id = st.text_input("معرّف الحالة", value="4180")
with col_age:
  chrono_age = st.number_input(
      "العمر الزمني (شهور)", min_value=1, max_value=240, value=48
  )
with col_btn:
  st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
  st.markdown('<div class="primary-btn">', unsafe_allow_html=True)
  run_quick = st.button("⬅ تشغيل")
  st.markdown("</div>", unsafe_allow_html=True)

# 5. شبكة البطاقات السريرية (8 أدوات)
st.markdown(
    "<p style='font-size:13px; color:#718096; margin-top:10px;"
    " font-weight:600;'>اختاري الأداة السريرية:</p>",
    unsafe_allow_html=True,
)

if "selected_tool" not in st.session_state:
  st.session_state.selected_tool = "تقييم VB-MAPP الشامل"

r1c1, r1c2, r1c3, r1c4 = st.columns(4)
with r1c1:
  if st.button("📊\nتقييم VB-MAPP"):
    st.session_state.selected_tool = "تقييم VB-MAPP الشامل"
with r1c2:
  if st.button("🚧\nتحليل العوائق"):
    st.session_state.selected_tool = "تحليل العوائق السلوكية"
with r1c3:
  if st.button("🎯\nخطة ITP فردية"):
    st.session_state.selected_tool = "خطة التدخل الفردية ITP"
with r1c4:
  if st.button("🧩\nمنهج كارولينا"):
    st.session_state.selected_tool = "مهارات الاستقلالية (كارولينا)"

r2c1, r2c2, r2c3, r2c4 = st.columns(4)
with r2c1:
  if st.button("📋\nورقة بيانات"):
    st.session_state.selected_tool = "ورقة جمع البيانات DTT"
with r2c2:
  if st.button("🛡️\nبروتوكولات"):
    st.session_state.selected_tool = "البروتوكولات التأسيسية"
with r2c3:
  if st.button("📈\nمؤشرات BI"):
    st.session_state.selected_tool = "لوحة مؤشرات الأداء BI"
with r2c4:
  if st.button("📑\nتقرير الأسرة"):
    st.session_state.selected_tool = "تقرير ولي الأمر المبسط"

st.divider()
st.subheader(f"الأداة النشطة: {st.session_state.selected_tool} (ملف {case_id})")

# 6. مصفوفة الإدخال الكاملة (16 مجالاً بإجمالي 170 نقطة)
with st.expander(
    "إدخال مصفوفة معالم VB-MAPP الكاملة (16 مجالاً / 170 نقطة)", expanded=True
):
  tab1, tab2, tab3, tab4 = st.tabs([
      "المجالات الأساسية (1-6)",
      "المهارات الاجتماعية واللفظية (7-11)",
      "المجالات الأكاديمية المتقدمة (12-16)",
      "العوائق والانتقال",
  ])

  with tab1:
    c1, c2 = st.columns(2)
    mand = c1.number_input("1. الطلب (Mand - من 15)", 0.0, 15.0, 3.5, 0.5)
    tact = c2.number_input("2. التسمية (Tact - من 15)", 0.0, 15.0, 6.5, 0.5)
    listener = c1.number_input(
        "3. استجابة المستمع (Listener - من 15)", 0.0, 15.0, 4.0, 0.5
    )
    vpmts = c2.number_input(
        "4. المطابقة البصرية (VP-MTS - من 15)", 0.0, 15.0, 11.5, 0.5
    )
    play = c1.number_input(
        "5. اللعب المستقل (Play - من 15)", 0.0, 15.0, 3.0, 0.5
    )
    social = c2.number_input(
        "6. السلوك الاجتماعي (Social - من 15)", 0.0, 15.0, 2.0, 0.5
    )

  with tab2:
    c1, c2 = st.columns(2)
    imitation = c1.number_input(
        "7. التقليد الحركي (Imitation - من 10)", 0.0, 10.0, 4.5, 0.5
    )
    echoic = c2.number_input(
        "8. التقليد اللفظي (Echoic - من 10)", 0.0, 10.0, 5.5, 0.5
    )
    vocal = c1.number_input(
        "9. التفاعل اللفظي التلقائي (Vocal - من 5)", 0.0, 5.0, 4.0, 0.5
    )
    lrffc = c2.number_input(
        "10. المستمع بالوظيفة والفئة (LRFFC - من 10)", 0.0, 10.0, 1.5, 0.5
    )
    intraverbal = c1.number_input(
        "11. المداخلات الحوارية (Intraverbal - من 10)", 0.0, 10.0, 1.0, 0.5
    )

  with tab3:
    c1, c2 = st.columns(2)
    group = c1.number_input(
        "12. الروتين الصفي والمجموعة (Group - من 10)", 0.0, 10.0, 1.0, 0.5
    )
    linguistic = c2.number_input(
        "13. البنية اللغوية (Linguistic - من 10)", 0.0, 10.0, 1.0, 0.5
    )
    reading = c1.number_input(
        "14. القراءة (Reading - من 5)", 0.0, 5.0, 0.0, 0.5
    )
    writing = c2.number_input(
        "15. الكتابة (Writing - من 5)", 0.0, 5.0, 0.0, 0.5
    )
    math = c1.number_input("16. الرياضيات (Math - من 5)", 0.0, 5.0, 0.0, 0.5)

  with tab4:
    c1, c2 = st.columns(2)
    b_escape = c1.slider("عائق الهروب والتحكم التعليمي (0-4)", 0, 4, 4)
    b_mand = c2.slider("عائق ضعف الطلب الوظيفي (0-4)", 0, 4, 4)
    b_prompt = c1.slider("عائق الاعتماد على التلقين (0-4)", 0, 4, 3)
    b_negative = c2.slider("عائق السلوكيات السلبية (0-4)", 0, 4, 3)
    b_total = c1.number_input(
        "إجمالي عبء العوائق السلوكية (من 96)", 0, 96, 52
    )
    t_score = c2.number_input(
        "مؤشر الجاهزية الانتقالية (من 90)", 0, 90, 25
    )

  st.markdown('<div class="primary-btn">', unsafe_allow_html=True)
  generate = st.button("🚀 تحليل الحالة وتوليد التقرير الشامل")
  st.markdown("</div>", unsafe_allow_html=True)

# 7. المحرك الحتمي للحسابات والاستدلال السريري
if generate or run_quick:
  milestones_dict = {
      "Mand (15)": mand,
      "Tact (15)": tact,
      "Listener (15)": listener,
      "VP-MTS (15)": vpmts,
      "Play (15)": play,
      "Social (15)": social,
      "Imitation (10)": imitation,
      "Echoic (10)": echoic,
      "Spont. Vocal (5)": vocal,
      "LRFFC (10)": lrffc,
      "Intraverbal (10)": intraverbal,
      "Group (10)": group,
      "Linguistic (10)": linguistic,
      "Reading (5)": reading,
      "Writing (5)": writing,
      "Math (5)": math,
  }

  total_milestones = sum(milestones_dict.values())

  # معادلة حساب العمر التطوري التقديري بالشهور
  if total_milestones <= 25:
    dev_age = round((total_milestones / 25) * 12)
  elif total_milestones <= 75:
    dev_age = round(12 + ((total_milestones - 25) / 50) * 18)
  else:
    dev_age = round(30 + ((total_milestones - 75) / 95) * 18)

  clinical_gap = max(0, chrono_age - dev_age)

  # عرض بطاقات المؤشرات الرئيسية
  m1, m2, m3, m4 = st.columns(4)
  m1.metric("رصيد المعالم", f"{total_milestones} / 170")
  m2.metric("العمر التطوري", f"{dev_age} شهراً")
  m3.metric("الفجوة النمائية", f"{clinical_gap} شهراً")
  m4.metric("عبء العوائق", f"{b_total} / 96")

  # توليد الرسم البياني الشامل للمجالات الـ 16
  plt.close("all")
  fig, ax = plt.subplots(figsize=(9, 6.5))
  labels = list(milestones_dict.keys())[::-1]
  vals = [milestones_dict[k] for k in labels]
  bars = ax.barh(labels, vals, color="#e84393", height=0.65)
  ax.axvline(
      5, color="#00b894", linestyle="--", linewidth=1.2, label="Level 1 (5)"
  )
  ax.axvline(
      10, color="#fdcb6e", linestyle="--", linewidth=1.2, label="Level 2 (10)"
  )
  ax.axvline(
      15, color="#6c5ce7", linestyle="--", linewidth=1.2, label="Level 3 (15)"
  )
  ax.set_xlim(0, 16.5)
  ax.set_xlabel("Raw Score", fontweight="bold")
  ax.set_title(
      f"Case {case_id} | Full 16-Domain VB-MAPP Profile ({total_milestones}"
      " / 170)",
      fontweight="bold",
  )
  ax.grid(axis="x", linestyle=":", alpha=0.6)
  ax.legend(loc="lower right")
  st.pyplot(fig)

  # قواعد الاستدلال السريري الحتمي (Rule-Based Clinical Logic)
  insights = []
  if clinical_gap >= 18:
    insights.append(
        f"**فجوة نمائية مرتفعة ({clinical_gap} شهراً):** تتطلب خطة تدخل مكثفة"
        " وتحديد أولويات وظيفية عاجلة لسد الفجوة بين العمر الزمني"
        f" ({chrono_age} شهراً) والعمر التطوري ({dev_age} شهراً)."
    )
  elif clinical_gap > 0:
    insights.append(
        f"**فجوة نمائية متوسطة ({clinical_gap} شهراً):** يُوصى بالتركيز على"
        " المهارات المحورية لتسريع اللحاق بالأقران."
    )
  else:
    insights.append(
        "**توافق نمائي جيد:** الأداء الوظيفي متقارب مع العمر الزمني للطفل."
    )

  if (vpmts - mand) >= 5.0:
    insights.append(
        f"**تباين إجرائي ومهارات معزولة (Splinter Skills):** تفوق ملحوظ في"
        f" المعالجة البصرية والمطابقة ({vpmts}/15) مقابل ضعف حاد في التواصل"
        f" الوظيفي والطلب ({mand}/15)؛ يجب استثمار القوة البصرية كجسر لتدريب"
        " الطلب."
    )

  if b_escape >= 3 or b_negative >= 3:
    insights.append(
        "**أولوية التدخل السلوكي العاجلة:** ارتفاع عائق الهروب من المهمة"
        f" ({b_escape}/4) والسلوكيات السلبية ({b_negative}/4) يستدعي تأسيس"
        " بروتوكولات التحكم التعليمي، الانتظار، وقبول الرفض قبل إدخال أهداف"
        " أكاديمية أو حوارية متقدمة."
    )

  if b_prompt >= 3:
    insights.append(
        "**كسر الاعتماد على التلقين:** تطبيق جداول سحب التلقين الزمني"
        " (Time Delay) وتعزيز الاستجابات المستقلة تفاضلياً."
    )

  st.subheader("الاستنتاج الإكلينيكي وخطة العمل المقترحة")
  for item in insights:
    st.markdown(f"* {item}")

  # إعداد ملفات التصدير (Word + Excel)
  doc = Document()
  doc.add_heading(
      f"تقرير التقييم السريري الشامل (VB-MAPP) - ملف {case_id}", level=1
  )
  doc.add_paragraph(
      "الإشراف الإكلينيكي: غادة فيصل، محلل سلوك دولي معتمد IBA & QASP-S"
  )
  doc.add_paragraph(
      f"العمر الزمني: {chrono_age} شهراً | العمر التطوري التقديري: {dev_age}"
      f" شهراً | الفجوة النمائية: {clinical_gap} شهراً"
  )
  doc.add_paragraph(
      f"إجمالي المعالم: {total_milestones} / 170 | عبء العوائق: {b_total} / 96"
      f" | مؤشر الانتقال: {t_score} / 90"
  )
  doc.add_heading("الاستنتاجات وأولويات التدخل:", level=2)
  for item in insights:
    doc.add_paragraph(item.replace("**", ""), style="List Bullet")
  doc_buf = io.BytesIO()
  doc.save(doc_buf)

  excel_buf = io.BytesIO()
  df_export = pd.DataFrame({
      "المجال السلوكي": (
          list(milestones_dict.keys())
          + ["إجمالي المعالم", "العمر التطوري", "الفجوة النمائية", "إجمالي العوائق", "مؤشر الانتقال"]
      ),
      "الدرجة": (
          list(milestones_dict.values())
          + [total_milestones, dev_age, clinical_gap, b_total, t_score]
      ),
  })
  with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
    df_export.to_excel(writer, index=False, sheet_name="VB-MAPP")

  d1, d2 = st.columns(2)
  d1.download_button(
      "📥 تحميل تقرير Word",
      data=doc_buf.getvalue(),
      file_name=f"تقرير_VBMAPP_{case_id}.docx",
      use_container_width=True,
  )
  d2.download_button(
      "📥 تحميل مصفوفة Excel",
      data=excel_buf.getvalue(),
      file_name=f"بيانات_VBMAPP_{case_id}.xlsx",
      use_container_width=True,
  )
