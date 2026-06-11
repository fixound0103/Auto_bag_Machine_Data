import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime

# 1. 웹페이지 설정
st.set_page_config(page_title="물류 출고내역 분석기", layout="centered")

st.title("📊 출고내역 자동 분석 프로그램")
st.write("엑셀 파일을 업로드하고 '분석 시작' 버튼을 클릭하세요.")

# 2. 파일 업로드 섹션
uploaded_file = st.file_uploader("출고내역 엑셀 파일(xlsx)을 업로드해주세요.", type=["xlsx"])

if uploaded_file is not None:
    st.success("파일이 업로드되었습니다!")

    # 3. 분석 시작 버튼
    if st.button("🚀 분석 시작"):
        try:
            # 로딩 바 표시
            with st.spinner('데이터를 분석 중입니다...'):
                # --- [데이터 가공 로직 시작] ---

                # 엑셀 읽기
                df = pd.read_excel(uploaded_file)

                # 집계 대상 작업자 리스트
                target_workers = [
                    'logis_out05@deali.net',
                    'jj.bae@deali.net',
                    'sangh@deali.net',
                    'heki@deali.net',
                    'delmongu@deali.net'
                ]

                # 기본 필터링 (작업자 5명 + 작업구분 '출고' + 총도매수량 0 제외)
                condition = (
                        (df['작업자'].isin(target_workers)) &
                        (df['작업구분'] == '출고') &
                        (df['총도매수량'] != 0)
                )
                df_filtered = df[condition].copy()

                # '작업일시'에서 날짜 추출
                df_filtered['작업일시'] = pd.to_datetime(df_filtered['작업일시']).dt.strftime('%Y-%m-%d')

                # 항목별 계산
                df_filtered['일반주문건수'] = (df_filtered['주문 유형'] == '일반').astype(int)
                df_filtered['당특주문건수'] = (df_filtered['주문 유형'] == '당특').astype(int)

                df_filtered['일반소봉수'] = df_filtered.apply(lambda row: row['총도매수량'] if row['주문 유형'] == '일반' else 0,
                                                         axis=1)
                df_filtered['당특소봉수'] = df_filtered.apply(lambda row: row['총도매수량'] if row['주문 유형'] == '당특' else 0,
                                                         axis=1)

                # 날짜별 그룹화 합산
                temp_columns = ['일반주문건수', '일반소봉수', '당특주문건수', '당특소봉수']
                result = df_filtered.groupby('작업일시')[temp_columns].sum().reset_index()

                # 총합 계산
                result['총합주문건수'] = result['일반주문건수'] + result['당특주문건수']
                result['총합소봉수'] = result['일반소봉수'] + result['당특소봉수']

                # 열 순서 정렬
                final_columns = [
                    '작업일시',
                    '총합주문건수', '총합소봉수',
                    '일반주문건수', '일반소봉수',
                    '당특주문건수', '당특소봉수'
                ]
                result = result[final_columns]

                # --- [데이터 가공 로직 끝] ---

                # 4. 결과 파일을 메모리에 생성 (다운로드용)
                output = BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    result.to_excel(writer, index=False)
                processed_data = output.getvalue()

                # 오늘 날짜 구하기 (파일명용)
                today_str = datetime.now().strftime('%Y%m%d')

                st.balloons()  # 성공 축하 풍선 효과
                st.success("✅ 분석이 완료되었습니다!")

                # 5. 다운로드 버튼 표시
                st.download_button(
                    label="📥 가공된 엑셀 파일 다운로드",
                    data=processed_data,
                    file_name=f"분석결과_{today_str}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"⚠️ 에러 발생: {e}")
            st.info("엑셀 파일의 열 이름(작업자, 작업구분, 총도매수량 등)이 일치하는지 확인해주세요.")