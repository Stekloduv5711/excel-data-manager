# app.py
import streamlit as st
import pandas as pd
import os
from core.excel_processor import ExcelProcessor

st.set_page_config(page_title="Excel Data Manager", layout="wide")

hide_streamlit_style = """
            <style>
            #MainMenu {visibility: hidden;}
            footer {visibility: hidden;}
            header {visibility: hidden;}
            .block-container {padding-top: 1rem; padding-bottom: 0rem;}
            </style>
            """
st.markdown(hide_streamlit_style, unsafe_allow_html=True)

DATA_DIR = "data"
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)
CURRENT_FILE_PATH = os.path.join(DATA_DIR, "current_workfile.xlsx")

col_logo, col_btn1, col_btn2, col_btn3, col_btn4 = st.columns([2, 1, 1, 1, 1])
with col_logo:
    st.markdown("### 📊 Excel Data Manager")
with col_btn1:
    st.button("🏢 Справочник", use_container_width=True)
with col_btn2:
    st.button("🔄 Слияние", type="primary", use_container_width=True)
with col_btn3:
    st.button("➕ Добавить", type="primary", use_container_width=True)
with col_btn4:
    st.button("💾 Сохранить", use_container_width=True)

st.divider()

# --- ИНИЦИАЛИЗАЦИЯ СОСТОЯНИЯ ---
if 'df' not in st.session_state:
    st.session_state.df = None
if 'show_dups' not in st.session_state:
    st.session_state.show_dups = False
if 'dup_cols' not in st.session_state:
    st.session_state.dup_cols = []

# --- ЗАГРУЗКА ФАЙЛА ---
if not os.path.exists(CURRENT_FILE_PATH):
    uploaded_file = st.file_uploader("Загрузите ваш первый Excel файл (.xlsx)", type=["xlsx"])
    if uploaded_file is not None:
        with open(CURRENT_FILE_PATH, "wb") as f:
            f.write(uploaded_file.getbuffer())
        st.session_state.df = None # Сбрасываем кэш
        st.success("Файл загружен!")
        st.rerun()
else:
    if st.button("🔄 Загрузить другой файл (сбросить текущий)"):
        os.remove(CURRENT_FILE_PATH)
        st.session_state.df = None
        st.session_state.show_dups = False
        st.rerun()

    tab1, tab2, tab3 = st.tabs(["📋 Таблица данных", "📈 Ежемесячные счетчики", "🕒 История"])

    with tab1:
        try:
            # Если данных нет в памяти, читаем файл
            if st.session_state.df is None:
                processor = ExcelProcessor(CURRENT_FILE_PATH)
                processor.load_data()
                processor.clean_basic()
                st.session_state.df = processor.df.copy()

            st.markdown("💡 **Подсказка:** Вы можете редактировать данные прямо в таблице ниже.")

            # ОСНОВНАЯ ТАБЛИЦА
            edited_df = st.data_editor(
                st.session_state.df, 
                use_container_width=True,
                num_rows="dynamic",
                hide_index=True,
                key="main_editor"
            )
            
            # Если пользователь изменил основную таблицу, обновляем память и файл
            if not edited_df.equals(st.session_state.df):
                st.session_state.df = edited_df.copy()
                st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')

            st.divider()
            
            col_check, col_export = st.columns(2)
            with col_check:
                if st.button("🔍 Проверить на дубли", type="primary", use_container_width=True):
                    st.session_state.show_dups = True
                    st.session_state.dup_cols = ['Организация', 'Модель оборудования', 'Серийный номер']
            
            with col_export:
                output_file = "cleaned_data.xlsx"
                st.session_state.df.to_excel(output_file, index=False, engine='openpyxl')
                with open(output_file, "rb") as f:
                    st.download_button(
                        label="💾 Скачать Excel",
                        data=f,
                        file_name="cleaned_data.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                if os.path.exists(output_file):
                    os.remove(output_file)

            # --- БЛОК ДУБЛЕЙ ---
            if st.session_state.show_dups:
                st.markdown("---")
                col_title, col_close = st.columns([4, 1])
                with col_title:
                    st.warning("⚠️ Результаты поиска дублей")
                with col_close:
                    if st.button("❌ Закрыть результаты", use_container_width=True):
                        st.session_state.show_dups = False
                        st.rerun()
                
                available_cols = [c for c in st.session_state.dup_cols if c in st.session_state.df.columns]
                
                if available_cols:
                    # Находим дубли (сохраняем оригинальные индексы)
                    duplicates = st.session_state.df[st.session_state.df.duplicated(subset=available_cols, keep=False)].copy()
                    
                    if not duplicates.empty:
                        st.info("""
                        **Как исправить:**
                        * **Редактировать:** Кликните дважды по ячейке.
                        * **Удалить:** Поставьте галочку слева от строки и нажмите **Delete** (Del).
                        """)
                        
                        # РЕДАКТОР ДУБЛЕЙ
                        edited_dups = st.data_editor(
                            duplicates, 
                            use_container_width=True, 
                            hide_index=False, # Показываем индексы, чтобы Streamlit мог их отслеживать
                            num_rows="dynamic", 
                            key="dup_editor"
                        )
                        
                        # --- СИНХРОНИЗАЦИЯ УДАЛЕНИЙ И ПРАВОК ---
                        # Если пользователь удалил строку в таблице дублей, она исчезнет из edited_dups
                        # Сравниваем индексы и удаляем из основной таблицы
                        deleted_indices = set(duplicates.index) - set(edited_dups.index)
                        if deleted_indices:
                            st.session_state.df = st.session_state.df.drop(deleted_indices)
                            st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            st.success(f"Удалено дублей: {len(deleted_indices)}. Изменения сохранены в файл!")
                            st.rerun() # Обновляем интерфейс
                            
                        # Если пользователь отредактировал ячейку в дублях, обновляем основную таблицу
                        elif not edited_dups.equals(duplicates):
                            st.session_state.df.update(edited_dups)
                            st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            st.success("Изменения сохранены в файл!")
                            st.rerun()
                    else:
                        st.success("✅ Дублей не найдено!")

        except Exception as e:
            st.error(f"Ошибка: {e}")

    with tab2:
        st.info("📈 Раздел в разработке (Версия 2.0).")
    with tab3:
        st.info("🕒 Раздел в разработке (Версия 2.0).")