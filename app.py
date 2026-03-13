import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="시간표 자동 변환기", page_icon="🗓️", layout="centered")
st.title("🗓️ 구리 국비반 시간표 자동 변환기")
st.write("학원 시간표 파일(CSV 또는 엑셀)을 업로드하면, 가독성 좋은 출력용 엑셀 파일로 자동 변환해 줍니다.")

uploaded_file = st.file_uploader("시간표 파일(CSV, XLSX)을 여기에 끌어다 놓으세요.", type=['csv', 'xlsx'])

if uploaded_file is not None:
    file_ext = uploaded_file.name.split('.')[-1].lower()
    st.success("파일이 성공적으로 업로드되었습니다!")
    
    if st.button("✨ 가독성 최적화 엑셀로 변환하기"):
        with st.spinner('변환 중입니다... 잠시만 기다려주세요.'):
            try:
                # 1. 파일 읽기 (엑셀 또는 CSV)
                if file_ext == 'csv':
                    df = pd.read_csv(uploaded_file, header=None, dtype=str)
                else:
                    df = pd.read_excel(uploaded_file, header=None, dtype=str)
                
                # 2. 제목줄(헤더) 똑똑하게 찾기 (1교시 삭제 현상 완벽 방지)
                header_idx = 0
                for i in range(min(15, len(df))): # 위에서부터 15줄까지만 검사
                    row_text = " ".join(df.iloc[i].fillna("").astype(str))
                    if '교시' in row_text and '시간' in row_text:
                        header_idx = i
                        break
                
                # 찾은 제목줄을 기준으로 데이터 자르기
                df = df.iloc[header_idx+1:].reset_index(drop=True)
                df = df.iloc[:, :8] # 앞의 8개 열만 추출
                
                # 열 갯수 맞추기 (부족할 경우 빈 칸 채움)
                while df.shape[1] < 8:
                    df[df.shape[1]] = ""
                    
                df.columns = ['Date', 'Day', 'Period', 'Time', 'Code', 'Subject', 'Detail', 'Teacher']

                # 3. 데이터 클리닝
                df = df.dropna(subset=['Period'])
                df['Date'] = df['Date'].ffill()
                df['Day'] = df['Day'].ffill()
                df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
                df = df.dropna(subset=['Date'])
                
                # 교시 정제 (0교시 방지 및 '1.0' 같은 찌꺼기 완벽 제거)
                df['Period'] = df['Period'].astype(str).str.replace('.0', '', regex=False).str.strip()
                # 오직 1~9교시, 실습, 방학만 통과시킴
                valid_periods = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '실습', '방학']
                df = df[df['Period'].isin(valid_periods)]

                # 4. 핵심 정보 추출
                def extract_info(row):
                    if pd.isna(row['Subject']): return None
                    subj = str(row['Subject']).replace("[1]", "").replace("[2]", "").replace("[3]", "").replace("[4]", "").strip()
                    detail = str(row['Detail']).strip() if pd.notna(row['Detail']) else ""
                    teacher = str(row['Teacher']).strip() if pd.notna(row['Teacher']) else ""
                    
                    if subj in ["방학", "실습"]: return (subj, "", "")
                    if subj or detail or teacher: return (subj, detail, teacher)
                    return None

                df['Info'] = df.apply(extract_info, axis=1)
                
                # 정렬을 위한 교시 변환
                def safe_numeric(val):
                    try: return int(val)
                    except: return 99 # 실습이나 방학은 맨 뒤로 배치
                df['Period_Num'] = df['Period'].apply(safe_numeric)
                df = df.sort_values(['Date', 'Period_Num'])

                # 주차별 분리용 컬럼
                df['Year'] = df['Date'].dt.isocalendar().year
                df['Week'] = df['Date'].dt.isocalendar().week
                df['YearWeek'] = df['Year'].astype(str) + "-" + df['Week'].astype(str).str.zfill(2)

                # 5. 엑셀 파일 생성
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    workbook = writer.book
                    worksheet = workbook.add_worksheet("전체시간표")
                    
                    # 인쇄 설정
                    worksheet.set_landscape()
                    worksheet.set_paper(9)
                    worksheet.fit_to_pages(1, 0)
                    worksheet.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
                    
                    # 서식 설정
                    title_format = workbook.add_format({'bold': True, 'font_size': 13, 'valign': 'vcenter'})
                    header_format = workbook.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter', 'bg_color': '#D9E1F2', 'border': 1, 'font_size': 10})
                    cell_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'text_wrap': True, 'border': 1, 'font_size': 9})
                    time_format = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'bg_color': '#FCE4D6', 'border': 1, 'font_size': 9})
                    bold_font = workbook.add_format({'bold': True, 'font_size': 9})
                    normal_font = workbook.add_format({'font_size': 9})
                    
                    row_idx = 0
                    kr_days = ['월', '화', '수', '목', '금', '토', '일']
                    
                    # 인쇄 시 페이지 나누기를 위한 리스트 생성
                    h_page_breaks = []
                    
                    # 주차별 렌더링
                    for yw, week_group in df.groupby('YearWeek', sort=False):
                        dates = week_group['Date'].dt.date.unique()
                        dates.sort()
                        start_date, end_date = dates[0].strftime('%Y년 %m월 %d일'), dates[-1].strftime('%m월 %d일')
                        
                        worksheet.write(row_idx, 0, f"■ {start_date} ~ {end_date} 주간 시간표", title_format)
                        worksheet.set_row(row_idx, 20)
                        row_idx += 1
                        
                        worksheet.write(row_idx, 0, "교시", header_format)
                        worksheet.write(row_idx, 1, "시간", header_format)
                        worksheet.set_column(0, 0, 4.5)
                        worksheet.set_column(1, 1, 11)
                        
                        col_idx = 2
                        date_col_map = {}
                        for d in dates:
                            day_val_in_df = df[df['Date'].dt.date == d].iloc[0]['Day']
                            day_str = day_val_in_df if pd.notna(day_val_in_df) and str(day_val_in_df).strip() != '' else kr_days[pd.Timestamp(d).weekday()]
                            worksheet.write(row_idx, col_idx, f"{d.strftime('%m/%d')}({day_str})", header_format)
                            worksheet.set_column(col_idx, col_idx, 16)
                            date_col_map[d] = col_idx
                            col_idx += 1
                            
                        row_idx += 1
                        
                        periods = week_group[['Period_Num', 'Period']].drop_duplicates().sort_values('Period_Num')
                        
                        for _, p_row in periods.iterrows():
                            p_num, p_str = p_row['Period_Num'], str(p_row['Period'])
                            
                            # 공통 시간 찾기 (시간이 부분적으로 비어있어도 찾아냄)
                            valid_times = week_group[week_group['Period'] == p_str]['Time'].dropna().astype(str).str.strip()
                            valid_times = valid_times[(valid_times != "nan") & (valid_times != "")]
                            t_str = valid_times.iloc[0] if not valid_times.empty else ""
                            
                            worksheet.write(row_idx, 0, p_str, time_format)
                            worksheet.write(row_idx, 1, t_str, time_format)
                            
                            for d in dates:
                                cell_data = week_group[(week_group['Date'].dt.date == d) & (week_group['Period'] == p_str)]
                                if cell_data.empty or cell_data.iloc[0]['Info'] is None:
                                    worksheet.write(row_idx, date_col_map[d], "", cell_format)
                                else:
                                    info_tuple = cell_data.iloc[0]['Info']
                                    if info_tuple[0] in ["방학", "실습"]:
                                        worksheet.write(row_idx, date_col_map[d], info_tuple[0], cell_format)
                                    else:
                                        subj, detail, teacher = info_tuple
                                        bottom_line = ""
                                        if detail: bottom_line += detail
                                        if teacher: bottom_line += f" ({teacher})" if bottom_line else f"({teacher})"
                                        
                                        if subj and bottom_line:
                                            worksheet.write_rich_string(row_idx, date_col_map[d], normal_font, subj + "\n", bold_font, bottom_line, cell_format)
                                        elif subj:
                                            worksheet.write(row_idx, date_col_map[d], subj, cell_format)
                                        elif bottom_line:
                                            bold_cell = workbook.add_format({'align': 'center', 'valign': 'vcenter', 'text_wrap': True, 'border': 1, 'font_size': 9, 'bold': True})
                                            worksheet.write(row_idx, date_col_map[d], bottom_line, bold_cell)
                                            
                            worksheet.set_row(row_idx, 45)
                            row_idx += 1
                            
                        # 한 주가 끝날 때 여백을 주고 페이지 나누기 포인트 저장
                        row_idx += 2
                        h_page_breaks.append(row_idx)
                        
                    # 생성된 페이지 나누기 포인트를 문서에 일괄 적용 (한 장에 한 주씩 인쇄)
                    worksheet.set_h_pagebreaks(h_page_breaks)
                
                st.balloons()
                st.download_button(
                    label="📥 변환된 엑셀 파일 다운로드",
                    data=output.getvalue(),
                    file_name="출력용_시간표.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"오류가 발생했습니다: {e}\n(파일 형식에 문제가 없는지 확인해 주세요.)")