import streamlit as st
import pandas as pd
import anthropic
import json
import io
import time
from collections import Counter

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="UX Feedback Analyzer",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ── Constants ─────────────────────────────────────────────────────────────────
PERSONAL_COLS = ["uuid", "ID"]

TYPE_COLORS = {
    "Жалоба": "#E24B4A",
    "Баг":    "#BA7517",
    "Идея":   "#378ADD",
    "Похвала":"#639922",
}

THEMES = [
    "Таймеры", "Баги и краши", "Распределение заказов", "Геолокация",
    "Слоты / смены", "Навигация", "Оплата", "Сканирование", "UX",
    "Уведомления", "Сборка", "Батарея", "Кнопка «на месте»",
    "Копирование / адрес", "Поддержка",
]

SCORE_ORDER = ["Ужасно", "Плохо", "Нейтрально", "Хорошо", "Отлично"]
SCORE_COLORS = ["#E24B4A", "#F09595", "#F7C1C1", "#9FE1CB", "#1D9E75"]

# ── CSS ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .block-container { padding: 2rem 2.5rem 3rem; max-width: 1100px; }
    .stButton > button { border-radius: 8px; font-weight: 500; }
    .stButton > button[kind="primary"] { background: #111; color: #fff; border: none; }
    .stButton > button[kind="primary"]:hover { background: #333; }
    div[data-testid="metric-container"] {
        background: #F9FAFB; border: 1px solid #E5E7EB;
        border-radius: 10px; padding: 14px 18px;
    }
    .report-badge {
        display: inline-block; padding: 2px 10px; border-radius: 4px;
        font-size: 12px; font-weight: 500; margin: 2px;
    }
    .section-header {
        font-size: 13px; font-weight: 600; letter-spacing: 0.07em;
        text-transform: uppercase; color: #9CA3AF; margin: 0 0 12px;
    }
    blockquote { border-left: 3px solid #E5E7EB; padding-left: 12px; color: #6B7280; font-size: 14px; }
</style>
""", unsafe_allow_html=True)

# ── Helpers ───────────────────────────────────────────────────────────────────
def get_score_col(df):
    for c in df.columns:
        if "Оцените" in c.replace("\xa0", " "):
            return c
    return None

def anonymize(df):
    found = [c for c in PERSONAL_COLS if c in df.columns]
    if found:
        df = df.drop(columns=found)
    return df, found

def build_prompt(score, text):
    return f"""Ты — аналитик UX-отзывов приложения Шоппер (Самокат). Классифицируй отзыв.

Оценка: {score or "не указана"}
Текст: "{text}"

Верни ТОЛЬКО JSON без пояснений:
{{"тип":"...","тема":"...","роль":"..."}}

тип — одно из: Баг | Идея | Жалоба | Похвала
  Баг — что-то не работает, глючит, крашится
  Идея — предложение по улучшению
  Жалоба — недовольство условиями или процессом (не техническое)
  Похвала — позитивный отзыв

тема — одна из: {", ".join(THEMES)}
  или предложи свою (1–3 слова) если не подходит ни одна
  null если отзыв слишком короткий/нечёткий

роль — одно из: Курьер | Сборщик | Неизвестно"""

def classify_row(client, score, text):
    if not text or len(str(text).strip()) < 2:
        return {"тип": "Жалоба", "тема": None, "роль": "Неизвестно"}
    try:
        msg = client.messages.create(
            model="claude-haiku-4-5-20251001",
            max_tokens=120,
            messages=[{"role": "user", "content": build_prompt(score, text)}],
        )
        raw = msg.content[0].text
        clean = raw.replace("```json", "").replace("```", "").strip()
        result = json.loads(clean)
        vt = ["Баг", "Идея", "Жалоба", "Похвала"]
        vr = ["Курьер", "Сборщик", "Неизвестно"]
        return {
            "тип":  result.get("тип")  if result.get("тип")  in vt else "Жалоба",
            "тема": result.get("тема") or None,
            "роль": result.get("роль") if result.get("роль") in vr else "Неизвестно",
        }
    except Exception:
        return {"тип": "Жалоба", "тема": None, "роль": "Неизвестно"}

def badge(label, color):
    return f'<span class="report-badge" style="background:{color}22;color:{color}">{label}</span>'

def make_bar(count, total, color, height=6):
    pct = int(count / total * 100) if total else 0
    return f"""
    <div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">
      <div style="flex:1;height:{height}px;background:#F3F4F6;border-radius:3px;overflow:hidden">
        <div style="height:100%;width:{pct}%;background:{color};border-radius:3px"></div>
      </div>
      <span style="font-size:13px;font-weight:500;min-width:22px;text-align:right">{count}</span>
    </div>"""

# ── API key ───────────────────────────────────────────────────────────────────
api_key = st.secrets.get("ANTHROPIC_API_KEY", "") if hasattr(st, "secrets") else ""

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("## 📊 UX Feedback Analyzer")
st.markdown(
    "<p style='color:#6B7280;margin-top:-8px;margin-bottom:24px'>"
    "Загрузите выгрузку из UX-feedback — анализатор удалит персданные, "
    "классифицирует отзывы и сформирует отчёт.</p>",
    unsafe_allow_html=True,
)

# ── Upload ────────────────────────────────────────────────────────────────────
col_up, col_key = st.columns([2, 1])

with col_up:
    uploaded = st.file_uploader(
        "Выгрузка UX-feedback (.xlsx)",
        type=["xlsx"],
        label_visibility="collapsed",
        help="XLSX-файл из платформы UX-feedback",
    )

with col_key:
    if not api_key:
        api_key = st.text_input(
            "Anthropic API Key",
            type="password",
            placeholder="sk-ant-...",
            help="Получить: console.anthropic.com → API Keys",
        )

# ── Process ───────────────────────────────────────────────────────────────────
if uploaded:
    df_raw = pd.read_excel(uploaded, dtype=str).fillna("")
    df, removed = anonymize(df_raw)
    score_col = get_score_col(df)

    # Anonymization notice
    if removed:
        st.success(f"✓ Персданные удалены автоматически: **{', '.join(removed)}**")
    else:
        st.info("Колонки с персданными не найдены.")

    st.caption(f"{len(df)} отзывов · {len(df.columns)} колонок после анонимизации")

    # Classify button
    run = st.button("▶ Классифицировать и построить отчёт", type="primary",
                     disabled=not api_key)
    if not api_key:
        st.caption("⚠ Введите API ключ для запуска классификации")

    if run and api_key:
        client = anthropic.Anthropic(api_key=api_key)
        progress_bar = st.progress(0, text="Инициализация…")
        results = []

        for i, row in df.iterrows():
            score = row.get(score_col, "") if score_col else ""
            text  = row.get("Расскажите подробнее", "")
            progress_bar.progress(
                (i + 1) / len(df),
                text=f"Классифицирую {i + 1} / {len(df)}…",
            )
            results.append(classify_row(client, score, text))
            time.sleep(0.15)

        progress_bar.empty()

        df["Тип"]  = [r["тип"]  for r in results]
        df["Тема"] = [r["тема"] for r in results]
        df["Роль"] = [r["роль"] for r in results]

        st.session_state["result"] = df
        st.session_state["score_col"] = score_col
        st.rerun()

# ── Report ────────────────────────────────────────────────────────────────────
if "result" in st.session_state:
    df = st.session_state["result"]
    score_col = st.session_state.get("score_col")
    n = len(df)

    st.markdown("---")
    st.markdown("### Отчёт")

    # ── KPI row ───────────────────────────────────────────────────────────────
    k1, k2, k3, k4, k5 = st.columns(5)

    scores = df[score_col].tolist() if score_col else []
    neg = sum(1 for s in scores if s in ["Ужасно", "Плохо"])
    pos = sum(1 for s in scores if s in ["Хорошо", "Отлично"])
    complaints = (df["Тип"] == "Жалоба").sum()
    bugs = (df["Тип"] == "Баг").sum()

    k1.metric("Отзывов",         n)
    k2.metric("Негативных",      neg,  f"{neg/n*100:.0f}%" if n else "0%")
    k3.metric("Позитивных",      pos,  f"{pos/n*100:.0f}%" if n else "0%")
    k4.metric("Жалоб",           int(complaints))
    k5.metric("Багов",           int(bugs))

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Charts row ────────────────────────────────────────────────────────────
    c1, c2, c3 = st.columns(3)

    with c1:
        st.markdown('<p class="section-header">По типу</p>', unsafe_allow_html=True)
        type_counts = df["Тип"].value_counts()
        bars_html = "".join(
            f'<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:8px">'
            f'{badge(t, TYPE_COLORS.get(t,"#888"))}'
            f'{make_bar(c, n, TYPE_COLORS.get(t,"#888"))}'
            f'</div>'
            for t, c in type_counts.items()
        )
        st.markdown(bars_html, unsafe_allow_html=True)

    with c2:
        st.markdown('<p class="section-header">Топ тем</p>', unsafe_allow_html=True)
        theme_counts = df["Тема"].dropna().replace("", None).dropna().value_counts().head(6)
        max_t = theme_counts.max() if len(theme_counts) else 1
        bars_html = "".join(
            f'<div style="display:flex;align-items:center;gap:8px;margin-bottom:7px">'
            f'<span style="font-size:12px;min-width:110px;color:#374151">{t}</span>'
            f'{make_bar(c, max_t, "#378ADD")}'
            f'</div>'
            for t, c in theme_counts.items()
        )
        st.markdown(bars_html, unsafe_allow_html=True)

    with c3:
        st.markdown('<p class="section-header">По роли</p>', unsafe_allow_html=True)
        role_colors = {"Курьер": "#534AB7", "Сборщик": "#0F6E56", "Неизвестно": "#888780"}
        role_counts = df["Роль"].value_counts()
        bars_html = "".join(
            f'<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:8px">'
            f'{badge(r, role_colors.get(r,"#888"))}'
            f'{make_bar(c, n, role_colors.get(r,"#888"))}'
            f'</div>'
            for r, c in role_counts.items()
        )
        st.markdown(bars_html, unsafe_allow_html=True)

    # ── Score distribution ────────────────────────────────────────────────────
    if score_col:
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown('<p class="section-header">Распределение оценок</p>', unsafe_allow_html=True)
        score_counts = df[score_col].value_counts()

        cols_s = st.columns(5)
        for i, (label, color) in enumerate(zip(SCORE_ORDER, SCORE_COLORS)):
            cnt = int(score_counts.get(label, 0))
            cols_s[i].markdown(
                f'<div style="background:{color}22;border:1px solid {color}44;border-radius:8px;'
                f'padding:12px;text-align:center">'
                f'<div style="font-size:20px;font-weight:700;color:{color}">{cnt}</div>'
                f'<div style="font-size:11px;color:#6B7280;margin-top:2px">{label}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

    # ── Top issues ────────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown('<p class="section-header">Самые частые проблемы</p>', unsafe_allow_html=True)

    pain_df = df[df["Тип"].isin(["Жалоба", "Баг"])].copy()
    if len(pain_df):
        top_themes = pain_df["Тема"].dropna().replace("", None).dropna().value_counts().head(4)
        pain_cols = st.columns(min(4, len(top_themes)))
        for i, (theme, count) in enumerate(top_themes.items()):
            with pain_cols[i]:
                samples = pain_df[pain_df["Тема"] == theme]["Расскажите подробнее"].dropna()
                sample  = samples.iloc[0] if len(samples) else ""
                st.markdown(
                    f'<div style="border:1px solid #E5E7EB;border-radius:10px;padding:14px">'
                    f'<div style="font-weight:600;font-size:13px;margin-bottom:6px">{theme}</div>'
                    f'<div style="font-size:22px;font-weight:700;color:#E24B4A;margin-bottom:6px">{count}</div>'
                    f'<div style="font-size:12px;color:#9CA3AF;margin-bottom:8px">отзывов</div>'
                    f'<blockquote>{str(sample)[:120]}{"…" if len(str(sample)) > 120 else ""}</blockquote>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
    else:
        st.caption("Жалоб и багов не обнаружено.")

    # ── Ideas ─────────────────────────────────────────────────────────────────
    ideas_df = df[df["Тип"] == "Идея"]
    if len(ideas_df):
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown(f'<p class="section-header">Идеи · {len(ideas_df)} шт.</p>', unsafe_allow_html=True)
        for _, row in ideas_df.head(5).iterrows():
            text = row.get("Расскажите подробнее", "")
            theme = row.get("Тема", "") or ""
            st.markdown(
                f'<div style="padding:8px 12px;border-left:3px solid #378ADD;margin-bottom:6px;background:#EFF6FF22">'
                f'<span style="font-size:12px;color:#0C447C;font-weight:500">{theme}</span>'
                f'<div style="font-size:13px;color:#374151;margin-top:2px">{text}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

    # ── Full table ────────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    with st.expander("Полная таблица"):
        st.dataframe(df, use_container_width=True)

    # ── Download ──────────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    csv_bytes = df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="⬇ Скачать CSV",
        data=csv_bytes,
        file_name="feedback_classified.csv",
        mime="text/csv",
    )
