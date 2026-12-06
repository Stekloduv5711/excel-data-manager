import streamlit as st
import pandas as pd
import os
from core.excel_processor import ExcelProcessor
from core.database import log_action, get_history, clear_history

st.set_page_config(page_title="Excel Data Manager", layout="wide")

custom_css = """
            <style>
            header[data-testid="stHeader"] { display: none !important; }
            #MainMenu { visibility: hidden; }
            footer { visibility: hidden; }
            .block-container { padding-top: 2rem !important; padding-bottom: 0rem; }
            .logo-container { display: flex; align-items: center; height: 100%; margin-bottom: 0px; }
            .logo-container h3 { margin: 0; padding: 0; line-height: 1.2; }
            div[class*="st-key-btn_merge"] button { background-color: #2563eb !important; color: white !important; border: none !important; }
            div[class*="st-key-btn_add"] button { background-color: #10b981 !important; color: white !important; border: none !important; }
            </style>
            """
st.markdown(custom_css, unsafe_allow_html=True)

DATA_DIR = "data"
if not os.path.exists(DATA_DIR): os.makedirs(DATA_DIR)
CURRENT_FILE_PATH = os.path.join(DATA_DIR, "current_workfile.xlsx")

if 'df' not in st.session_state: st.session_state.df = None
if 'show_dups' not in st.session_state: st.session_state.show_dups = False
if 'dup_cols' not in st.session_state: st.session_state.dup_cols = []
if 'show_merge' not in st.session_state: st.session_state.show_merge = False
if 'merge_results' not in st.session_state: st.session_state.merge_results = None
if 'merge_success' not in st.session_state: st.session_state.merge_success = False

# --- ВЕРХНЯЯ ПАНЕЛЬ ---
col_logo, col_btn1, col_btn2, col_btn3, col_btn4, col_btn5 = st.columns([2, 1, 1, 1, 1, 1])
with col_logo: st.markdown('<div class="logo-container"><h3>📊 Excel Data Manager</h3></div>', unsafe_allow_html=True)
with col_btn1: st.button("🏢 Справочник", width='stretch')
with col_btn2:
    if st.button("🔄 Слияние", width='stretch', key="btn_merge"):
        st.session_state.show_merge = True
        st.session_state.merge_results = None
        st.session_state.merge_success = False
        st.rerun()
with col_btn3: st.button("➕ Добавить", width='stretch', key="btn_add")
with col_btn4: st.button("💾 Сохранить", width='stretch')
with col_btn5:
    if os.path.exists(CURRENT_FILE_PATH):
        if st.button("↩️ Отменить", width='stretch'):
            processor = ExcelProcessor(CURRENT_FILE_PATH)
            if processor.restore_latest_backup():
                log_action("Отмена", "Восстановлена предыдущая версия файла")
                st.session_state.df = None 
                st.success("Последнее действие отменено!")
                st.rerun()
            else: st.warning("Нет действий для отмены.")
    else: st.button("↩️ Отменить", disabled=True, width='stretch')

st.divider()

# --- ЗАГРУЗКА ---
if not os.path.exists(CURRENT_FILE_PATH):
    uploaded_file = st.file_uploader("Загрузите ваш первый Excel файл (.xlsx)", type=["xlsx"])
    if uploaded_file is not None:
        with open(CURRENT_FILE_PATH, "wb") as f: f.write(uploaded_file.getbuffer())
        log_action("Импорт", f"Загружен новый файл: {uploaded_file.name}")
        st.session_state.df = None 
        st.success("Файл загружен!")
        st.rerun()
else:
    if st.button("🔄 Загрузить другой файл (сбросить текущий)"):
        os.remove(CURRENT_FILE_PATH)
        st.session_state.df = None
        st.session_state.show_dups = False
        st.session_state.show_merge = False
        st.session_state.merge_results = None
        st.session_state.merge_success = False
        log_action("Сброс", "Текущий файл удален из системы")
        st.rerun()

    # --- СЛИЯНИЕ ---
    if st.session_state.show_merge:
        st.subheader("🔄 Мастер слияния файлов")
        
        if not st.session_state.merge_success:
            merge_file = st.file_uploader("Загрузите второй файл для сравнения", type=["xlsx"], key="merge_uploader")
            
            if merge_file is not None:
                temp_merge_path = os.path.join(DATA_DIR, "temp_merge.xlsx")
                with open(temp_merge_path, "wb") as f: f.write(merge_file.getbuffer())
                    
                if st.button("🔍 Сравнить файлы", type="primary"):
                    with st.spinner("🦖 Динозаврик усердно сравнивает таблицы..."):
                        try:
                            processor = ExcelProcessor(CURRENT_FILE_PATH)
                            processor.load_data()
                            keys = ['Организация', 'Модель оборудования', 'Серийный номер']
                            new_rows, conflicts = processor.merge_with_another_file(temp_merge_path, keys)
                            
                            new_rows = new_rows.astype(str)
                            if not conflicts.empty: conflicts = conflicts.astype(str)
                                
                            st.session_state.merge_results = {
                                "new_rows": new_rows, "conflicts": conflicts,
                                "total_new": len(new_rows), "total_conflicts": len(conflicts)
                            }
                            os.remove(temp_merge_path)
                            st.toast("Сравнение завершено!", icon="✅")
                        except Exception as e: 
                            st.error(f"Ошибка слияния: {e}")

            if st.session_state.merge_results:
                res = st.session_state.merge_results
                st.divider()
                
                st.markdown(f"### 🆕 Новые устройства в файле: {res['total_new']}")
                if res['total_new'] > 0:
                    st.dataframe(res['new_rows'], width='stretch', hide_index=True)
                    if st.button("✅ ДОБАВИТЬ НОВЫЕ СТРОКИ В БАЗУ", type="primary"):
                        with st.spinner("💾 Сохраняем новые строки в базу..."):
                            processor = ExcelProcessor(CURRENT_FILE_PATH)
                            processor.create_backup()
                            final_df = pd.concat([processor.df, res['new_rows']], ignore_index=True)
                            final_df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            log_action("Слияние", f"Добавлено новых строк: {res['total_new']}")
                            
                            st.session_state.df = None # Сбрасываем кэш таблицы
                            st.session_state.merge_success = True # Флаг успеха
                            st.rerun()
                else:
                    st.success("Все записи из файла уже есть в базе данных.")

                st.divider()
                st.markdown(f"### ⚠️ Расхождения в существующих данных: {res['total_conflicts']}")
                if res['total_conflicts'] > 0:
                    st.dataframe(res['conflicts'], width='stretch', hide_index=True)
                else:
                    st.success("Совпадающие строки абсолютно идентичны.")
        
        else:
            # ЭКРАН УСПЕШНОГО СЛИЯНИЯ
            st.success(f"🎉 Успех! Данные из файла добавлены в основную таблицу.")
            st.info("Новые строки добавлены в конец вашего основного реестра. Вы можете скачать обновленный файл прямо сейчас или перейти во вкладку «Таблица данных», чтобы увидеть их.")
            
            # Кнопка скачивания итогового файла
            with open(CURRENT_FILE_PATH, "rb") as f:
                st.download_button(
                    label="💾 Скачать итоговый Excel-файл", 
                    data=f, 
                    file_name="Обновленный_реестр.xlsx", 
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary"
                )

        if st.button("❌ Закрыть мастер слияния"):
            st.session_state.show_merge = False
            st.session_state.merge_results = None
            st.session_state.merge_success = False
            if os.path.exists(os.path.join(DATA_DIR, "temp_merge.xlsx")):
                os.remove(os.path.join(DATA_DIR, "temp_merge.xlsx"))
            st.rerun()
        st.divider()

    # --- ВКЛАДКИ ---
    tab1, tab2, tab3 = st.tabs(["📋 Таблица данных", "📈 Ежемесячные счетчики", "🕒 История"])

    with tab1:
        try:
            if st.session_state.df is None:
                with st.spinner("📂 Загрузка данных из файла..."):
                    processor = ExcelProcessor(CURRENT_FILE_PATH)
                    processor.load_data()
                    processor.clean_basic()
                    st.session_state.df = processor.df.copy()

            edited_df = st.data_editor(st.session_state.df, width='stretch', num_rows="dynamic", key="main_editor")
            
            if not edited_df.equals(st.session_state.df):
                ExcelProcessor(CURRENT_FILE_PATH).create_backup()
                st.session_state.df = edited_df.copy()
                st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                log_action("Изменение", "Внесены ручные правки в основную таблицу")
                st.toast("Изменения сохранены в файл и историю!")

            st.divider()
            col_check, col_export = st.columns(2)
            with col_check:
                if st.button("🔍 Проверить на дубли", type="primary", width='stretch'):
                    st.session_state.show_dups = True
                    st.session_state.dup_cols = ['Организация', 'Модель оборудования', 'Серийный номер']
                    log_action("Проверка", "Запущен поиск дублей по 3 параметрам")
                    st.rerun()
            
            with col_export:
                output_file = "cleaned_data.xlsx"
                st.session_state.df.to_excel(output_file, index=False, engine='openpyxl')
                with open(output_file, "rb") as f:
                    st.download_button(label="💾 Скачать Excel", data=f, file_name="cleaned_data.xlsx", width='stretch')
                if os.path.exists(output_file): os.remove(output_file)

            # --- БЛОК ДУБЛЕЙ ---
            if st.session_state.show_dups:
                st.markdown("---")
                col_title, col_close = st.columns([4, 1])
                with col_title: st.warning("⚠️ Результаты поиска дублей")
                with col_close:
                    if st.button("❌ Закрыть результаты", width='stretch'):
                        st.session_state.show_dups = False
                        st.rerun()
                
                available_cols = [c for c in st.session_state.dup_cols if c in st.session_state.df.columns]
                if available_cols:
                    with st.spinner("🦖 Ищем дубликаты..."):
                        duplicates = st.session_state.df[st.session_state.df.duplicated(subset=available_cols, keep=False)].copy().reset_index()
                    
                    if not duplicates.empty:
                        st.info("Как исправить: Редактировать (двойной клик) или Удалить (галочка слева + клавиша Delete).")
                        
                        original_indices = duplicates['index'].tolist()
                        duplicates_display = duplicates.astype(str)
                        
                        edited_dups = st.data_editor(duplicates_display, width='stretch', num_rows="dynamic", key="dup_editor")
                        
                        new_indices = edited_dups['index'].tolist()
                        deleted_indices = [idx for idx in original_indices if str(idx) not in new_indices]
                        
                        if deleted_indices:
                            ExcelProcessor(CURRENT_FILE_PATH).create_backup()
                            st.session_state.df = st.session_state.df.drop(deleted_indices)
                            st.session_state.df.to_excel(CURRENT_FILE_PATH, index=False, engine='openpyxl')
                            log_action("Удаление дублей", f"Удалено строк: {len(deleted_indices)}")
                            st.success(f"Удалено дублей: {len(deleted_indices)}.")
                            st.rerun() 
                    else: st.success("✅ Дублей не найдено!")
        except Exception as e: st.error(f"Ошибка: {e}")

    with tab2: st.info("📈 Раздел в разработке (Версия 2.0).")
        
    with tab3:
        st.subheader("🕒 История действий")
        history_data = get_history()
        if history_data:
            df_history = pd.DataFrame(history_data, columns=["Дата и время", "Действие", "Детали"])
            st.dataframe(df_history, width='stretch', hide_index=True)
            if st.button("🗑️ Очистить историю"): clear_history(); st.rerun()
        else: st.info("История пуста.")