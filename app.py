import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Excel Merge App", page_icon="📘", layout="wide")

st.title("📘 Excel 파일 합치기")
st.write("여러 개의 Excel 파일을 올리면, 첫 번째 시트의 데이터를 한 번에 합쳐서 다운로드할 수 있습니다.")

uploaded_files = st.file_uploader(
    "엑셀 파일을 여러 개 선택하세요 (.xlsx, .xls)",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
)

if uploaded_files:
    frames = []
    warnings = []

    progress_bar = st.progress(0)
    status_text = st.empty()

    for idx, uploaded_file in enumerate(uploaded_files, start=1):
        status_text.text(f"{idx}/{len(uploaded_files)} 파일 처리 중: {uploaded_file.name}")
        progress_bar.progress(idx / len(uploaded_files))

        try:
            file_bytes = uploaded_file.getvalue()
            if not file_bytes:
                warnings.append(f"{uploaded_file.name}: 빈 파일이라 건너뜁니다.")
                continue

            file_extension = uploaded_file.name.lower().split(".")[-1]

            if file_extension == "xlsx":
                df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0)
            elif file_extension == "xls":
                df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, engine="xlrd")
            else:
                warnings.append(f"{uploaded_file.name}: 지원하지 않는 파일 형식입니다.")
                continue

            if df.empty:
                warnings.append(f"{uploaded_file.name}: 데이터가 비어 있어 건너뜁니다.")
                continue

            frames.append(df)

        except Exception as e:
            warnings.append(f"{uploaded_file.name}: 읽기 실패 - {e}")

    progress_bar.progress(1.0)
    status_text.text("처리 완료")

    if warnings:
        for warning in warnings:
            st.warning(warning)

    if frames:
        merged_df = pd.concat(frames, ignore_index=True)

        st.success(f"총 {len(frames)}개 파일에서 {len(merged_df)}행을 합쳤습니다.")

        st.subheader("미리보기")
        st.dataframe(merged_df.head(10), use_container_width=True)

        st.subheader("다운로드")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            merged_df.to_excel(writer, index=False, sheet_name="merged_data")
        output.seek(0)

        st.download_button(
            label="merged_data.xlsx 다운로드",
            data=output,
            file_name="merged_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.error("합칠 수 있는 유효한 데이터가 없습니다. 업로드한 파일을 확인해 주세요.")
else:
    st.info("엑셀 파일을 업로드하면 자동으로 합쳐집니다.")
