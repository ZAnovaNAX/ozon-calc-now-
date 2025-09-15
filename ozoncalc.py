# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.set_page_config(page_title="Расчёт прибыли Ozon (FBO/FBS)", layout="wide")
st.title("📊 Расчёт прибыли (FBO/FBS)")

# --- Утилиты ---
def normalize_art(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    s = s.replace(".0", "")
    s = re.sub(r"^0+", "", s)  # убираем ведущие нули
    return s

def to_float_safe(x):
    try:
        if pd.isna(x):
            return 0
        s = str(x)
        s = re.sub(r"[^\d\-,\.]", "", s)
        s = s.replace(",", ".")
        if s == "":
            return 0
        return float(s)
    except:
        return 0

def compute_fbo_expenses(row, sale_price):
    reward_pct = to_float_safe(row.get("Вознаграждение Ozon, FBO, %")) / 100.0
    reward = sale_price * reward_pct if sale_price else 0
    acquiring = to_float_safe(row.get("Эквайринг"))
    log_min = to_float_safe(row.get("Логистика Ozon, минимум, FBO"))
    log_max = to_float_safe(row.get("Логистика Ozon, максимум, FBO"))
    delivery = to_float_safe(row.get("Доставка до места выдачи, FBO"))
    exp_min = reward + acquiring + log_min + delivery
    exp_max = reward + acquiring + log_max + delivery
    return exp_min, exp_max

def compute_fbs_expenses(row, sale_price):
    reward_pct = to_float_safe(row.get("Вознаграждение Ozon, FBS, %")) / 100.0
    reward = sale_price * reward_pct if sale_price else 0
    acquiring = to_float_safe(row.get("Эквайринг"))
    processing_min = to_float_safe(row.get("Обработка отправления, минимум FBS"))
    processing_max = to_float_safe(row.get("Обработка отправления, максимум FBS"))
    log_min = to_float_safe(row.get("Логистика Ozon, минимум, FBS"))
    log_max = to_float_safe(row.get("Логистика Ozon, максимум, FBS"))
    delivery = to_float_safe(row.get("Доставка до места выдачи, FBS"))
    exp_min = reward + acquiring + log_min + delivery + processing_min
    exp_max = reward + acquiring + log_max + delivery + processing_max
    return exp_min, exp_max

# --- Чтение файлов ---
uploaded_template = st.file_uploader("📂 Загрузите файл Шаблон цен", type=["xlsx"])
uploaded_new = st.file_uploader("📂 Загрузите файл Новый", type=["xlsx"])

if uploaded_template and uploaded_new:
    template_df = pd.read_excel(uploaded_template, sheet_name=0, engine="openpyxl")
    new_df = pd.read_excel(uploaded_new, sheet_name=0, header=None, engine="openpyxl")

    # Чистим
    template_df = template_df[template_df["Артикул"].notna()].copy()
    new_df = new_df[new_df[3].notna()].copy()

    # Нормализация артикулов
    template_df["_art"] = template_df["Артикул"].apply(normalize_art)
    new_df["_art"] = new_df[3].apply(normalize_art)

    # Закупка
    new_df = new_df.rename(columns={8: "purchase_upper", 10: "purchase_lower"})
    new_df["purchase_upper"] = new_df["purchase_upper"].apply(to_float_safe)
    new_df["purchase_lower"] = new_df["purchase_lower"].apply(to_float_safe)

    # Цена
    template_df["price_sale"] = template_df["Цена с учетом акции или стратегии, руб."].apply(to_float_safe)

    # Объединяем
    merged = pd.merge(
        template_df,
        new_df[["_art", "purchase_upper", "purchase_lower"]],
        on="_art",
        how="inner"
    )

    # --- Поиск по названию ---
    search_term = st.text_input("🔍 Поиск по названию товара:")
    if search_term:
        merged = merged[merged["Название товара"].str.contains(search_term, case=False, na=False)]

    # --- Вкладки ---
    tab1, tab2 = st.tabs(["📑 Общий расчёт", "🔍 Один артикул"])

    def color_profit(val):
        if val is None:
            return ""
        return f"color: {'green' if val > 0 else 'red'}; font-weight: bold"

    with tab1:
        st.subheader("📊 Общий расчёт по всем артикулам")
        results = []
        for _, row in merged.iterrows():
            sale_price = row["price_sale"] or 0
            fbo_min, fbo_max = compute_fbo_expenses(row, sale_price)
            fbs_min, fbs_max = compute_fbs_expenses(row, sale_price)
            pu, pl = row["purchase_upper"], row["purchase_lower"]

            res = {
                "Артикул": row["_art"],  # нормализованный артикул
                "Название товара": row["Название товара"],
                "Цена продажи": sale_price,
                "FBO Расходы min": fbo_min,
                "FBO Расходы max": fbo_max,
                "FBS Расходы min": fbs_min,
                "FBS Расходы max": fbs_max,
                "Закупка верхняя": pu,
                "Закупка нижняя": pl,
                "Прибыль FBO верхняя (min)": sale_price - (pu or 0) - fbo_min if pu else None,
                "Прибыль FBO верхняя (max)": sale_price - (pu or 0) - fbo_max if pu else None,
                "Прибыль FBO нижняя (min)": sale_price - (pl or 0) - fbo_min if pl else None,
                "Прибыль FBO нижняя (max)": sale_price - (pl or 0) - fbo_max if pl else None,
                "Прибыль FBS верхняя (min)": sale_price - (pu or 0) - fbs_min if pu else None,
                "Прибыль FBS верхняя (max)": sale_price - (pu or 0) - fbs_max if pu else None,
                "Прибыль FBS нижняя (min)": sale_price - (pl or 0) - fbs_min if pl else None,
                "Прибыль FBS нижняя (max)": sale_price - (pl or 0) - fbs_max if pl else None,
            }
            results.append(res)

        df_out = pd.DataFrame(results)
        st.dataframe(df_out.style.applymap(color_profit, subset=[
            "Прибыль FBO верхняя (min)", "Прибыль FBO верхняя (max)",
            "Прибыль FBO нижняя (min)", "Прибыль FBO нижняя (max)",
            "Прибыль FBS верхняя (min)", "Прибыль FBS верхняя (max)",
            "Прибыль FBS нижняя (min)", "Прибыль FBS нижняя (max)"
        ]), use_container_width=True)

        # Выгрузка
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df_out.to_excel(writer, index=False, sheet_name="Results")
        st.download_button("💾 Скачать Excel", data=buffer.getvalue(),
                           file_name="profit_fbo_fbs.xlsx", mime="application/vnd.ms-excel")

    with tab2:
        st.subheader("🔍 Расчёт по одному артикулу")
        art_input = st.text_input("Введите артикул:")
        if art_input:
            art_norm = normalize_art(art_input)
            row_t = merged[merged["_art"] == art_norm]

            if row_t.empty:
                st.error("❌ Артикул не найден")
            else:
                row = row_t.iloc[0]
                sale_price = row["price_sale"]
                pu = row["purchase_upper"]
                pl = row["purchase_lower"]

                fbo_min, fbo_max = compute_fbo_expenses(row, sale_price)
                fbs_min, fbs_max = compute_fbs_expenses(row, sale_price)

                st.write(f"**Название товара:** {row['Название товара']}")
                st.write(f"**Артикул:** {art_norm}")
                st.write(f"**Цена продажи:** {sale_price} ₽")
                st.write(f"**Закупка верхняя:** {pu} ₽, **нижняя:** {pl} ₽")
                st.write(f"**FBO Расходы (min/max):** {fbo_min:.2f} / {fbo_max:.2f} ₽")
                st.write(f"**FBS Расходы (min/max):** {fbs_min:.2f} / {fbs_max:.2f} ₽")

                profit_upper_min = sale_price - (pu or 0) - fbo_min if pu else None
                profit_upper_max = sale_price - (pu or 0) - fbo_max if pu else None
                profit_lower_min = sale_price - (pl or 0) - fbo_min if pl else None
                profit_lower_max = sale_price - (pl or 0) - fbo_max if pl else None

                profit_fbs_upper_min = sale_price - (pu or 0) - fbs_min if pu else None
                profit_fbs_upper_max = sale_price - (pu or 0) - fbs_max if pu else None
                profit_fbs_lower_min = sale_price - (pl or 0) - fbs_min if pl else None
                profit_fbs_lower_max = sale_price - (pl or 0) - fbs_max if pl else None

                df_one = pd.DataFrame([{
                    "Артикул": art_norm,
                    "Название товара": row["Название товара"],
                    "Цена продажи": sale_price,
                    "Закупка верхняя": pu,
                    "Закупка нижняя": pl,
                    "FBO Расходы min": fbo_min,
                    "FBO Расходы max": fbo_max,
                    "FBS Расходы min": fbs_min,
                    "FBS Расходы max": fbs_max,
                    "Прибыль FBO верхняя (min)": profit_upper_min,
                    "Прибыль FBO верхняя (max)": profit_upper_max,
                    "Прибыль FBO нижняя (min)": profit_lower_min,
                    "Прибыль FBO нижняя (max)": profit_lower_max,
                    "Прибыль FBS верхняя (min)": profit_fbs_upper_min,
                    "Прибыль FBS верхняя (max)": profit_fbs_upper_max,
                    "Прибыль FBS нижняя (min)": profit_fbs_lower_min,
                    "Прибыль FBS нижняя (max)": profit_fbs_lower_max,
                }])

                st.dataframe(df_one.style.applymap(color_profit, subset=[
                    "Прибыль FBO верхняя (min)", "Прибыль FBO верхняя (max)",
                    "Прибыль FBO нижняя (min)", "Прибыль FBO нижняя (max)",
                    "Прибыль FBS верхняя (min)", "Прибыль FBS верхняя (max)",
                    "Прибыль FBS нижняя (min)", "Прибыль FBS нижняя (max)"
                ]), use_container_width=True)
