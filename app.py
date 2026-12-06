# app.py
import streamlit as st
import pandas as pd
import os
from core.excel_processor import ExcelProcessor
from core.database import log_action, get_history, clear_history # Подключаем базу данных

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

if 'df' not in st.session_state:
    st.session_state.df = None
if 'show_dups' not in st.session_state:
    st.session_state.show_dups = False
if 'dup_cols' not in st.session_state:
    st.session_state.dup_cols = []

if not os.path.exists(CURRENT_FILE_PATH):
    uploaded_file = st.file_uploader("Загрузите ваш первый Excel файл (.xlsx)", type=["xlsx"])
    if uploaded_file is not None:
        with open(CURRENT_FILE_PATH, "wb") as f:
            f.write(uploaded_file.getbuffer())
        log_action("Импорт", f"Загружен новый файл: {uploaded_file.name}")
        st.session_state.df = None 
        st.success("Файл загружен!")
        st.rerun()
else:
    if st.button("🔄 Загрузить другой файл (сбросить текущий)"):
        os.remove(CURRENT_FILE_PATH)
        st.session_state.df = None
        st.session_state.show_dups = False
        log_action("Сброс", "Текущий файл удален из системы")
        st.rerun()

    tab1, tab2, tab3 = st.tabs(["📋 Таблица данных", "📈 Ежемесячные счетчики", "🕒 История"])

    with tab1:
        try:
            if st.session_state.df is None:
                processor = ExcelProcessor(CURRENT_FILE_PATH)
                processor.load_data()
                processor.clean_basic()
                st.session_state.df = processor.df.copy()

            st.markdown("💡 **Подсказка:** Вы можете редактировать данные прямо в таблице ниже.")

            edited_df = st.data_editor(
                st.session_state.df, 
                use_container_width=True,
                num_rows="dynamic",
                hide_index=True,
                key="main_editor"
            )
            
            # Если пользователь изменил основную таблицу, логируем
            if not edited_df.equals(st.session_state.df):
                st.session_state.df = edited_df.copy()
                st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                log_action("Изменение", "Внесены ручные правки в основную таблицу")
                st.toast("Изменения сохранены в файл и историю!")

            st.divider()
            
            col_check, col_export = st.columns(2)
            with col_check:
                if st.button("🔍 Проверить на дубли", type="primary", use_container_width=True):
                    st.session_state.show_dups = True
                    st.session_state.dup_cols = ['Организация', 'Модель оборудования', 'Серийный номер']
                    log_action("Проверка", "Запущен поиск дублей по 3 параметрам")
            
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
                    duplicates = st.session_state.df[st.session_state.df.duplicated(subset=available_cols, keep=False)].copy()
                    
                    if not duplicates.empty:
                        st.info("""
                        **Как исправить:**
                        * **Редактировать:** Кликните дважды по ячейке.
                        * **Удалить:** Поставьте галочку слева от строки и нажмите **Delete** (Del).
                        """)
                        
                        edited_dups = st.data_editor(
                            duplicates, 
                            use_container_width=True, 
                            hide_index=False,
                            num_rows="dynamic", 
                            key="dup_editor"
                        )
                        
                        # СИНХРОНИЗАЦИЯ
                        deleted_indices = set(duplicates.index) - set(edited_dups.index)
                        if deleted_indices:
                            st.session_state.df = st.session_state.df.drop(deleted_indices)
                            st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            
                            # ЛОГИРУЕМ УДАЛЕНИЕ ДУБЛЕЙ
                            log_action("Удаление дублей", f"Удалено строк: {len(deleted_indices)}")
                            
                            st.success(f"Удалено дублей: {len(deleted_indices)}. Изменения сохранены!")
                            st.rerun() 
                            
                        elif not edited_dups.equals(duplicates):
                            st.session_state.df.update(edited_dups)
                            st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            
                            # ЛОГИРУЕМ ПРАВКУ ДУБЛЯ
                            log_action("Исправление дубля", "Изменены данные в таблице дублей")
                            
                            st.success("Изменения сохранены в файл!")
                            st.rerun()
                    else:
                        st.success("✅ Дублей не найдено!")

        except Exception as e:
            st.error(f"Ошибка: {e}")

    with tab2:
        st.info("📈 Раздел в разработке (Версия 2.0).")
        
    # --- ВКЛАДКА 3: ИСТОРИЯ (ТЕПЕРЬ РАБОТАЕТ) ---
    with tab3:
        st.subheader("🕒 История действий (Audit Trail)")
        st.markdown("Здесь отображаются все изменения, которые были внесены в базу данных.")
        
        # Получаем историю из SQLite
        history_data = get_history()
        
        if history_data:
            # Превращаем в DataFrame для красивого вывода
            df_history = pd.DataFrame(history_data, columns=["Дата и время", "Действие", "Детали"])
            st.dataframe(df_history, use_container_width=True, hide_index=True)
            
            st.divider()
            if st.button("🗑️ Очистить историю (для тестов)"):
                clear_history()
                log_action("Система", "История очищена пользователем")
                st.rerun()
        else:
            st.info("История пока пуста. Внесите изменения в таблицу или удалите дубль, чтобы здесь появились записи.")