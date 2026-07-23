import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import os

# НАСТРОЙКА СТРАНИЦЫ

st.set_page_config(
    page_title="Профориентация. Обучение",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ЦВЕТА ПО БРЕНДБУКУ

COLORS = {
    'green': '#82BB31',
    'blue': '#0050A5',
    'white': '#FFFFFF',
    'gray_dark': '#6D6D6D',
    'gray_medium': '#A9A9A9',
    'gray_light': '#ECECEC',
    'black': '#000000',
}

# CSS СТИЛИ

st.markdown(f"""
<style>
    .main {{
        background-color: {COLORS['white']};
    }}
    .stApp {{
        background-color: {COLORS['white']};
    }}
    .block-container {{
        padding-top: 1rem !important;
        padding-bottom: 0.3rem !important;
        background-color: {COLORS['white']};
    }}
    
    .main-header {{
        font-family: 'Pragmatica', 'Arial', sans-serif;
        font-weight: 700;
        font-size: 28px !important;
        color: {COLORS['blue']};
        padding-bottom: 4px;
        border-bottom: 3px solid {COLORS['green']};
    }}
    .sub-header {{
        font-family: 'Pragmatica', 'Arial', sans-serif;
        font-weight: 600;
        font-size: 20px !important;
        color: {COLORS['blue']};
        margin-top: 4px;
        margin-bottom: 6px;
        padding-left: 12px;
        border-left: 4px solid {COLORS['green']};
    }}
    .block-header {{
        font-family: 'Pragmatica', 'Arial', sans-serif;
        font-weight: 600;
        font-size: 15px !important;
        color: {COLORS['gray_dark']};
        margin-bottom: 6px;
        padding: 4px 8px;
        background-color: {COLORS['gray_light']};
        border-radius: 4px;
        text-align: center;
    }}
    
    .brand-card {{
        background: {COLORS['white']};
        border-radius: 10px;
        padding: 12px 14px 10px 14px;
        border: 1px solid {COLORS['gray_light']};
        height: 100%;
        box-shadow: 0 2px 8px rgba(0, 80, 165, 0.08);
        transition: box-shadow 0.2s ease;
    }}
    .brand-card:hover {{
        box-shadow: 0 4px 16px rgba(0, 80, 165, 0.15);
    }}
    
    .brand-divider {{
        margin: 6px 0 10px 0;
        border: none;
        height: 2px;
        background: linear-gradient(to right, {COLORS['green']}, {COLORS['blue']});
    }}
    
    .footer {{
        font-family: 'Arial', sans-serif;
        font-size: 12px;
        color: {COLORS['gray_medium']};
        text-align: center;
        padding-top: 10px;
        border-top: 1px solid {COLORS['gray_light']};
        margin-top: 6px;
    }}
    
    hr {{
        margin: 4px 0px !important;
        border: none !important;
        height: 2px !important;
        background: linear-gradient(to right, {COLORS['green']}, {COLORS['blue']}) !important;
    }}
    
    /* Стили для блока загрузки в подвале */
    .upload-footer {{
        background: {COLORS['gray_light']};
        border-radius: 10px;
        padding: 12px 18px;
        margin-top: 10px;
        border: 1px solid {COLORS['gray_light']};
        display: flex;
        align-items: center;
        gap: 15px;
        flex-wrap: wrap;
    }}
    .upload-footer:hover {{
        border-color: {COLORS['blue']};
    }}
    .upload-footer-text {{
        font-weight: 600;
        color: {COLORS['blue']};
        font-size: 14px;
    }}
    .upload-footer-hint {{
        font-size: 13px;
        color: {COLORS['gray_dark']};
        flex: 1;
    }}
    .upload-footer-btn {{
        background: {COLORS['blue']};
        color: white;
        padding: 6px 14px;
        border-radius: 6px;
        font-size: 13px;
        text-align: center;
        display: inline-block;
        flex-shrink: 0;
    }}
    .upload-footer-btn:hover {{
        background: {COLORS['green']};
    }}
</style>
""", unsafe_allow_html=True)

# ЗАГОЛОВОК

st.markdown(f'''
<div class="main-header">
    <span style="color: {COLORS['green']};">📊</span> Профориентация. Обучение
</div>
''', unsafe_allow_html=True)
st.caption("Отчет")

# ПОИСК EXCEL-ФАЙЛА

def find_excel_file():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    if os.path.exists(os.path.join(script_dir, "data.xlsx")):
        return os.path.join(script_dir, "data.xlsx")
    excel_files = [f for f in os.listdir(script_dir) if f.endswith('.xlsx')]
    if not excel_files:
        return None
    return os.path.join(script_dir, excel_files[0])

# ЗАГРУЗКА ДАННЫХ

@st.cache_data(ttl=60)
def load_data():
    file_path = find_excel_file()
    if file_path is None:
        return None, None, None
    
    try:
        excel_file = pd.ExcelFile(file_path)
    except PermissionError:
        st.error(" Файл открыт в другой программе. Закройте его и обновите страницу.")
        return None, None, None
    
    all_sheets = excel_file.sheet_names
    
    sheet_mapping = {
        'Практика': ['Практика', 'практика', 'ПРАКТИКА', 'Practice', 'practice'],
        'Обучение': ['Обучение', 'обучение', 'ОБУЧЕНИЕ', 'Training', 'training'],
        'МС': ['МС', 'мс', 'Ms', 'ms', 'Молодые специалисты']
    }
    
    data = {}
    for target_name, possible_names in sheet_mapping.items():
        found_sheet = None
        for sheet in all_sheets:
            for possible in possible_names:
                if sheet.strip() == possible or possible.lower() in sheet.lower():
                    found_sheet = sheet
                    break
            if found_sheet:
                break
        
        if found_sheet:
            df = pd.read_excel(file_path, sheet_name=found_sheet)
            data[target_name] = df
        else:
            data[target_name] = pd.DataFrame()
    
    return data.get('Практика'), data.get('Обучение'), data.get('МС')

practice_df, training_df, recruitment_df = load_data()

if practice_df is None and training_df is None and recruitment_df is None:
    st.warning("Нет данных. Загрузите Excel-файл внизу страницы.")
    
    st.markdown("""
    <div style="text-align: center; padding: 40px 20px;">
        <div style="font-size: 48px; margin-bottom: 20px;">📊</div>
        <div style="font-size: 20px; font-weight: 600; color: #0050A5;">Данные не загружены</div>
        <div style="font-size: 16px; color: #6D6D6D; margin-top: 10px;">
            Прокрутите страницу вниз и загрузите Excel-файл с данными.
        </div>
        <div style="font-size: 14px; color: #A9A9A9; margin-top: 8px;">
            Файл должен содержать листы: <strong>Практика</strong>, <strong>Обучение</strong>, <strong>МС</strong>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("---")
    st.markdown(f'''
    <div class="upload-footer">
        <span class="upload-footer-text">📂 Обновление данных</span>
        <span class="upload-footer-hint">
            Загрузите Excel-файл с актуальными данными
        </span>
        <span class="upload-footer-btn">⬇️ Выбрать файл</span>
    </div>
    ''', unsafe_allow_html=True)
    
    uploaded_file = st.file_uploader(
        "Выберите Excel-файл с данными (.xlsx)",
        type=["xlsx"],
        label_visibility="collapsed",
        key="uploader_main"
    )
    
    if uploaded_file is not None:
        with open("data.xlsx", "wb") as f:
            f.write(uploaded_file.getbuffer())
        st.success(" Данные успешно загружены! Перезагружаем...")
        st.rerun()
    
    st.stop()

if practice_df.empty and training_df.empty and recruitment_df.empty:
    st.warning(" В Excel-файле нет данных. Проверьте листы: 'Практика', 'Обучение', 'МС'")
    st.stop()

filtered_practice = practice_df.copy()
filtered_training = training_df.copy()
filtered_recruitment = recruitment_df.copy()

# СТРОКА 1: ПРАКТИКА

st.markdown('<div class="sub-header">🧑‍🎓 Практика</div>', unsafe_allow_html=True)

if filtered_practice.empty:
    st.info("Нет данных по практике")
else:
    col0, col1, col2, col3 = st.columns([1, 1.3, 1.3, 1.3])
    
    # Всего практикантов
    with col0:
        st.markdown('<div class="block-header">📊 Всего практикантов</div>', unsafe_allow_html=True)
        
        total_practice = len(filtered_practice) if 'ФИО' in filtered_practice.columns else 0
        
        prod_count = 0
        pred_count = 0
        other_count = 0
        
        if 'Вид практики' in filtered_practice.columns and 'ФИО' in filtered_practice.columns:
            prod_data = filtered_practice[filtered_practice['Вид практики'].str.contains('Производствен', case=False, na=False)]
            prod_count = len(prod_data) if not prod_data.empty else 0
            
            pred_data = filtered_practice[filtered_practice['Вид практики'].str.contains('Преддипломн', case=False, na=False)]
            pred_count = len(pred_data) if not pred_data.empty else 0
            
            other_data = filtered_practice[
                ~filtered_practice['Вид практики'].str.contains('Производствен|Преддипломн', case=False, na=False)
            ]
            other_count = len(other_data) if not other_data.empty else 0
        
        st.markdown(f'''
        <div class="brand-card" style="text-align: center; padding: 10px 12px;">
            <div style="font-size: 34px; font-weight: 700; color: {COLORS['blue']};">
                {total_practice}
            </div>
            <div style="font-size: 14px; color: {COLORS['gray_dark']}; margin-bottom: 10px;">
                чел.
            </div>
            <hr style="margin: 6px 0; border: none; height: 1px; background: {COLORS['gray_light']};">
            <div style="text-align: left; font-size: 14px; color: {COLORS['gray_dark']};">
                <div style="display: flex; justify-content: space-between; padding: 3px 0;">
                    <span>🟢 Производственная</span>
                    <span><strong>{prod_count}</strong></span>
                </div>
                <div style="display: flex; justify-content: space-between; padding: 3px 0;">
                    <span>🔵 Преддипломная</span>
                    <span><strong>{pred_count}</strong></span>
                </div>
                <div style="display: flex; justify-content: space-between; padding: 3px 0;">
                    <span>⚪ Иные</span>
                    <span><strong>{other_count}</strong></span>
                </div>
            </div>
        </div>
        ''', unsafe_allow_html=True)
    
    # 1.1 Учебное заведение
    with col1:
        st.markdown('<div class="block-header">Уч. заведение</div>', unsafe_allow_html=True)
        if 'Учебное заведение' in filtered_practice.columns and 'ФИО' in filtered_practice.columns:
            practice_by_edu = filtered_practice.groupby('Учебное заведение')['ФИО'].count().reset_index()
            practice_by_edu.columns = ['Учебное заведение', 'Количество']
            practice_by_edu = practice_by_edu.sort_values('Количество', ascending=False).head(8)
            fig1 = px.bar(practice_by_edu, x='Учебное заведение', y='Количество', text_auto=True,
                          color='Количество', color_continuous_scale=['#0050A5', '#82BB31'])
            fig1.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15), showlegend=False,
                              font=dict(size=14, color=COLORS['gray_dark']),
                              xaxis=dict(title='', tickfont=dict(size=13)),
                              yaxis=dict(title='', tickfont=dict(size=13)),
                              paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
            fig1.update_traces(textfont=dict(size=14))
            st.plotly_chart(fig1, use_container_width=True)
        else:
            st.caption("Нет данных")
    
    # 1.2 Специальность
    with col2:
        st.markdown('<div class="block-header">Специальность</div>', unsafe_allow_html=True)
        if 'Специальность' in filtered_practice.columns and 'ФИО' in filtered_practice.columns:
            practice_by_spec = filtered_practice.groupby('Специальность')['ФИО'].count().reset_index()
            practice_by_spec.columns = ['Специальность', 'Количество']
            practice_by_spec = practice_by_spec.sort_values('Количество', ascending=False).head(8)
            fig2 = px.bar(practice_by_spec, x='Специальность', y='Количество', text_auto=True,
                          color='Количество', color_continuous_scale=['#0050A5', '#82BB31'])
            fig2.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15), showlegend=False,
                              font=dict(size=14, color=COLORS['gray_dark']),
                              xaxis=dict(title='', tickfont=dict(size=13)),
                              yaxis=dict(title='', tickfont=dict(size=13)),
                              paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
            fig2.update_traces(textfont=dict(size=14))
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.caption("Нет данных")
    
    # 1.3 Распределение по цехам
    with col3:
        st.markdown('<div class="block-header">По цехам</div>', unsafe_allow_html=True)
        if 'Цех' in filtered_practice.columns and 'ФИО' in filtered_practice.columns:
            practice_by_workshop = filtered_practice.groupby('Цех')['ФИО'].count().reset_index()
            practice_by_workshop.columns = ['Цех', 'Количество']
            practice_by_workshop = practice_by_workshop.sort_values('Количество', ascending=False).head(8)
            fig3 = px.bar(practice_by_workshop, x='Цех', y='Количество', text_auto=True,
                          color='Количество', color_continuous_scale=['#0050A5', '#82BB31'])
            fig3.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15), showlegend=False,
                              font=dict(size=14, color=COLORS['gray_dark']),
                              xaxis=dict(title='', tickfont=dict(size=13)),
                              yaxis=dict(title='', tickfont=dict(size=13)),
                              paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
            fig3.update_traces(textfont=dict(size=14))
            st.plotly_chart(fig3, use_container_width=True)
        else:
            st.caption("Нет данных")

st.markdown('<hr class="brand-divider">', unsafe_allow_html=True)

# СТРОКА 2: ОБУЧЕНИЕ

st.markdown('<div class="sub-header">📚 Обучение</div>', unsafe_allow_html=True)

if filtered_training.empty:
    st.info("Нет данных по обучению")
else:
    col6, col7, col8 = st.columns(3)
    
    # 2.1 Корп. университет
    with col6:
        st.markdown('<div class="block-header">Корп. университет</div>', unsafe_allow_html=True)
        if 'Где проходило обучение' in filtered_training.columns and 'Тип обучения' in filtered_training.columns and 'ФИО' in filtered_training.columns:
            ku_data = filtered_training[filtered_training['Где проходило обучение'] == 'Корп. университет']
            if not ku_data.empty:
                ku_summary = ku_data.groupby('Тип обучения')['ФИО'].count().reset_index()
                ku_summary.columns = ['Тип обучения', 'Количество']
                fig6 = px.bar(ku_summary, x='Тип обучения', y='Количество', text_auto=True,
                              color='Тип обучения', color_discrete_sequence=[COLORS['blue'], COLORS['green']])
                fig6.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15), showlegend=False,
                                  font=dict(size=14, color=COLORS['gray_dark']),
                                  xaxis=dict(title='', tickfont=dict(size=13)),
                                  yaxis=dict(title='', tickfont=dict(size=13)),
                                  paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
                fig6.update_traces(textfont=dict(size=14))
                st.plotly_chart(fig6, use_container_width=True)
            else:
                st.caption("Нет данных")
        else:
            st.caption("Нет данных")
    
    # 2.2 Подразделение
    with col7:
        st.markdown('<div class="block-header">Подразделение</div>', unsafe_allow_html=True)
        if 'Где проходило обучение' in filtered_training.columns and 'Тип обучения' in filtered_training.columns and 'ФИО' in filtered_training.columns:
            pod_data = filtered_training[filtered_training['Где проходило обучение'] == 'Подразделение']
            if not pod_data.empty:
                pod_summary = pod_data.groupby('Тип обучения')['ФИО'].count().reset_index()
                pod_summary.columns = ['Тип обучения', 'Количество']
                fig7 = px.bar(pod_summary, x='Тип обучения', y='Количество', text_auto=True,
                              color='Тип обучения', color_discrete_sequence=[COLORS['blue'], COLORS['green']])
                fig7.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15), showlegend=False,
                                  font=dict(size=14, color=COLORS['gray_dark']),
                                  xaxis=dict(title='', tickfont=dict(size=13)),
                                  yaxis=dict(title='', tickfont=dict(size=13)),
                                  paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
                fig7.update_traces(textfont=dict(size=14))
                st.plotly_chart(fig7, use_container_width=True)
            else:
                st.caption("Нет данных")
        else:
            st.caption("Нет данных")
    
    # 2.3 Сторонние организации
    with col8:
        st.markdown('<div class="block-header">Сторонние орг.</div>', unsafe_allow_html=True)
        if 'Где проходило обучение' in filtered_training.columns and 'ФИО' in filtered_training.columns:
            ext_data = filtered_training[filtered_training['Где проходило обучение'] == 'Сторонняя организация']
            if not ext_data.empty:
                if 'Тип обучения' in ext_data.columns:
                    ext_summary = ext_data.groupby('Тип обучения')['ФИО'].count().reset_index()
                    ext_summary.columns = ['Тип обучения', 'Количество']
                    ext_summary = ext_summary[ext_summary['Количество'] > 0]
                    ext_summary = ext_summary.sort_values('Количество', ascending=False)
                    
                    if not ext_summary.empty:
                        brand_colors = [COLORS['blue'], COLORS['green'], COLORS['gray_dark'], COLORS['gray_medium']]
                        if len(ext_summary) > len(brand_colors):
                            brand_colors = brand_colors * (len(ext_summary) // len(brand_colors) + 1)
                        
                        fig8 = px.bar(
                            ext_summary,
                            x='Тип обучения',
                            y='Количество',
                            text_auto=True,
                            color='Тип обучения',
                            color_discrete_sequence=brand_colors[:len(ext_summary)]
                        )
                        fig8.update_layout(
                            height=200,
                            margin=dict(l=5, r=5, t=15, b=15),
                            showlegend=False,
                            font=dict(size=14, color=COLORS['gray_dark']),
                            xaxis=dict(title='', tickfont=dict(size=13)),
                            yaxis=dict(title='', tickfont=dict(size=13)),
                            paper_bgcolor=COLORS['white'],
                            plot_bgcolor=COLORS['white']
                        )
                        fig8.update_traces(textfont=dict(size=14))
                        st.plotly_chart(fig8, use_container_width=True)
                    else:
                        st.caption("Нет данных")
                else:
                    st.caption("Нет столбца 'Тип обучения'")
            else:
                st.caption("Нет данных по сторонним организациям")
        else:
            st.caption("Нет данных")

st.markdown('<hr class="brand-divider">', unsafe_allow_html=True)

# СТРОКА 3: ЗАТРАТЫ + ПРИЁМ МС

col9, col10 = st.columns(2)

# 3.1 Затраты на обучение
with col9:
    st.markdown(f'<div class="sub-header" style="font-size:16px; border-left-color: {COLORS["green"]};">💰 Затраты на обучение</div>', unsafe_allow_html=True)
    
    if not filtered_training.empty and 'Затраты (руб.)' in filtered_training.columns:
        ext_data = filtered_training[filtered_training['Где проходило обучение'] == 'Сторонняя организация']
        
        if not ext_data.empty and 'Организация' in ext_data.columns:
            cost_summary = ext_data.groupby('Организация')['Затраты (руб.)'].sum().reset_index()
            cost_summary.columns = ['Организация', 'Затраты']
            cost_summary = cost_summary[cost_summary['Затраты'] > 0]
            cost_summary = cost_summary.sort_values('Затраты', ascending=False)
            
            if not cost_summary.empty:
                fig9 = px.line(
                    cost_summary,
                    x='Организация',
                    y='Затраты',
                    markers=True,
                    line_shape='spline',
                    text=cost_summary['Затраты'].apply(lambda x: f'{x:,.0f}')
                )
                fig9.update_traces(
                    textposition='top center',
                    line=dict(color=COLORS['blue'], width=3),
                    marker=dict(size=14, symbol='circle', color=COLORS['green']),
                    textfont=dict(size=14, color=COLORS['gray_dark'])
                )
                fig9.update_layout(
                    height=200,
                    margin=dict(l=10, r=10, t=20, b=20),
                    font=dict(size=14, color=COLORS['gray_dark']),
                    xaxis=dict(title='', tickangle=-15, tickfont=dict(size=13)),
                    yaxis=dict(title='Затраты (руб.)', title_font=dict(size=14),
                               tickfont=dict(size=13)),
                    showlegend=False,
                    paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white']
                )
                st.plotly_chart(fig9, use_container_width=True)
                
                total_cost = cost_summary['Затраты'].sum()
                st.caption(f'<span style="color: {COLORS["gray_dark"]}; font-size:14px;">💰 Всего затрат: <strong style="color: {COLORS["blue"]};">{total_cost:,.0f} руб.</strong></span>', unsafe_allow_html=True)
            else:
                st.info("Нет данных по затратам")
        else:
            st.info("Нет данных по затратам для сторонних организаций")
    else:
        st.info("Нет данных по затратам")

# 3.2 Приём МС
with col10:
    st.markdown(f'<div class="sub-header" style="font-size:16px; border-left-color: {COLORS["green"]};">👨‍💼 Приём МС</div>', unsafe_allow_html=True)
    
    ms_data = []
    ms_labels = []
    
    if not filtered_recruitment.empty and 'Статус' in filtered_recruitment.columns and 'ФИО' in filtered_recruitment.columns:
        status_counts = filtered_recruitment.groupby('Статус')['ФИО'].count().reset_index()
        status_counts.columns = ['Статус', 'Количество']
        
        for _, row in status_counts.iterrows():
            ms_data.append(row['Количество'])
            ms_labels.append(row['Статус'])
        
        if 'Проходил практику' in filtered_recruitment.columns:
            practice_count = len(filtered_recruitment[filtered_recruitment['Проходил практику'] == 'Да'])
            if practice_count > 0:
                ms_data.append(practice_count)
                ms_labels.append('Проходили практику')
    
    if not ms_data and not filtered_training.empty:
        if 'План 2026' in filtered_training.columns and 'Факт 2026' in filtered_training.columns:
            plan_sum = filtered_training['План 2026'].sum()
            fact_sum = filtered_training['Факт 2026'].sum()
            if plan_sum > 0:
                ms_data.append(plan_sum)
                ms_labels.append('План')
            if fact_sum > 0:
                ms_data.append(fact_sum)
                ms_labels.append('Факт')
    
    if ms_data:
        brand_colors = [COLORS['blue'], COLORS['green'], COLORS['gray_dark'], COLORS['gray_medium']]
        if len(ms_data) > len(brand_colors):
            brand_colors = brand_colors * (len(ms_data) // len(brand_colors) + 1)
        
        fig10 = go.Figure()
        for i, (label, value) in enumerate(zip(ms_labels, ms_data)):
            fig10.add_trace(go.Bar(
                x=[label],
                y=[value],
                name=label,
                marker_color=brand_colors[i % len(brand_colors)],
                text=[value],
                textposition='outside',
                textfont=dict(size=14, color=COLORS['gray_dark'])
            ))
        
        fig10.update_layout(height=200, margin=dict(l=5, r=5, t=15, b=15),
                           font=dict(size=14, color=COLORS['gray_dark']),
                           xaxis=dict(title='', tickfont=dict(size=13)),
                           yaxis=dict(title='', tickfont=dict(size=13)),
                           showlegend=False,
                           paper_bgcolor=COLORS['white'], plot_bgcolor=COLORS['white'])
        st.plotly_chart(fig10, use_container_width=True)
    else:
        st.caption("Нет данных")

# ЗАГРУЗКА ДАННЫХ

st.markdown("---")

st.markdown(f'''
<div class="upload-footer">
    <span class="upload-footer-text">📂 Обновление данных</span>
    <span class="upload-footer-hint">
        Загрузите Excel-файл с актуальными данными.
        Файл должен содержать листы: <strong>Практика</strong>, <strong>Обучение</strong>, <strong>МС</strong>
    </span>
    <span class="upload-footer-btn">⬇️ Выбрать файл</span>
</div>
''', unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Выберите Excel-файл с данными (.xlsx)",
    type=["xlsx"],
    label_visibility="collapsed",
    key="uploader_footer"
)

if uploaded_file is not None:
    with open("data.xlsx", "wb") as f:
        f.write(uploaded_file.getbuffer())
    st.success(" Данные успешно обновлены! Дашборд перезагружается...")
    st.rerun()

# ПОДВАЛ

st.markdown(f'''
<div class="footer">
    © 2026 ГК «Титан» · Данные загружены автоматически из Excel-файла
</div>
''', unsafe_allow_html=True)