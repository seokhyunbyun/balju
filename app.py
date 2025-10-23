#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import streamlit as st
import pandas as pd
import zipfile
import io
from pathlib import Path
from datetime import datetime
import tempfile
import os

# 기존 make_balju.py의 핵심 로직을 import
from make_balju import (
    BRAND_TEMPLATES, 
    process_brand, 
    log,
    normalize_phone,
    extract_color,
    norm_header_text,
    find_header_row,
    copy_cell_style,
    clear_old_rows,
    write_rows_preserving_style,
    build_rows
)

def detect_date_format(template_path: str, date_column: str = "주문일자") -> str:
    """
    템플릿에서 날짜 형식을 자동 감지
    """
    try:
        from openpyxl import load_workbook
        wb = load_workbook(template_path)
        ws = wb.active
        
        # 헤더에서 날짜 컬럼 찾기
        date_col_idx = None
        for col in range(1, ws.max_column + 1):
            cell_value = str(ws.cell(row=1, column=col).value or "").strip()
            if date_column in cell_value:
                date_col_idx = col
                break
        
        if date_col_idx:
            # 데이터 행에서 날짜 형식 확인
            for row in range(2, min(ws.max_row + 1, 10)):  # 최대 8개 행 확인
                cell = ws.cell(row=row, column=date_col_idx)
                if cell.value and cell.number_format:
                    # openpyxl의 number_format에서 날짜 형식 확인
                    if 'yyyy' in cell.number_format.lower() or 'mm' in cell.number_format.lower() or 'dd' in cell.number_format.lower():
                        return cell.number_format
                    elif isinstance(cell.value, datetime):
                        # 날짜 객체인 경우
                        if cell.value.strftime('%Y-%m-%d') == str(cell.value.date()):
                            return 'yyyy-mm-dd'
                        elif cell.value.strftime('%Y/%m/%d') == str(cell.value.date()):
                            return 'yyyy/mm/dd'
                        elif cell.value.strftime('%m/%d/%Y') == str(cell.value.date()):
                            return 'mm/dd/yyyy'
        
        return None
    except:
        return None

def create_simple_balju(df_brand: pd.DataFrame, brand: str, out_dir: Path, input_file_path: str = None) -> tuple:
    """
    템플릿 없이 input.xlsx와 동일한 양식으로 발주서 생성 (모든 서식 복사)
    """
    try:
        from openpyxl import load_workbook
        from openpyxl.utils.dataframe import dataframe_to_rows
        from copy import copy
        
        today = datetime.now().strftime("%Y%m%d")
        out_path = out_dir / f"{brand}_발주서_{today}.xlsx"
        
        if input_file_path and Path(input_file_path).exists():
            # input.xlsx의 서식을 그대로 복사
            wb = load_workbook(input_file_path)
            ws = wb.active
            
            # 원본 데이터의 모든 셀 스타일을 저장
            original_styles = {}
            for row in ws.iter_rows():
                for cell in row:
                    if cell.coordinate not in original_styles:
                        original_styles[cell.coordinate] = {
                            'font': copy(cell.font) if cell.has_style else None,
                            'border': copy(cell.border) if cell.has_style else None,
                            'fill': copy(cell.fill) if cell.has_style else None,
                            'number_format': cell.number_format if cell.has_style else None,
                            'protection': copy(cell.protection) if cell.has_style else None,
                            'alignment': copy(cell.alignment) if cell.has_style else None,
                        }
            
            # 헤더 행 찾기 (첫 번째 행이 헤더라고 가정)
            header_row = 1
            
            # 기존 데이터 행들 삭제 (헤더 제외)
            for row in range(ws.max_row, header_row, -1):
                ws.delete_rows(row)
            
            # 날짜 형식 감지
            date_format = detect_date_format(input_file_path)
            
            # 새로운 데이터 추가 (원본 셀별 서식 유지)
            for i, row_data in enumerate(dataframe_to_rows(df_brand, index=False, header=False)):
                new_row = header_row + 1 + i
                for j, value in enumerate(row_data):
                    cell = ws.cell(row=new_row, column=j+1)
                    
                    # 날짜 컬럼인지 확인하고 형식 적용
                    header_cell_value = str(ws.cell(row=header_row, column=j+1).value or "").strip()
                    if "주문일자" in header_cell_value and date_format:
                        try:
                            # 날짜 형식에 맞게 변환
                            if isinstance(value, str) and value:
                                from datetime import datetime
                                # 다양한 날짜 형식 파싱 시도
                                for fmt in ['%Y-%m-%d', '%Y/%m/%d', '%m/%d/%Y', '%d/%m/%Y', '%Y.%m.%d']:
                                    try:
                                        parsed_date = datetime.strptime(str(value), fmt)
                                        cell.value = parsed_date
                                        cell.number_format = date_format
                                        break
                                    except:
                                        continue
                                else:
                                    cell.value = value
                            else:
                                cell.value = value
                        except:
                            cell.value = value
                    else:
                        cell.value = value
                    
                    # 원본 데이터의 해당 위치 셀 스타일 복사
                    original_row = header_row + 1 + i  # 원본 데이터 행 (헤더 다음 행부터)
                    original_coord = f"{chr(65+j)}{original_row}"  # A2, B2, C2...
                    
                    if original_coord in original_styles:
                        style = original_styles[original_coord]
                        if style['font']:
                            cell.font = style['font']
                        if style['border']:
                            cell.border = style['border']
                        if style['fill']:
                            cell.fill = style['fill']
                        if style['number_format'] and "주문일자" not in header_cell_value:
                            cell.number_format = style['number_format']
                        if style['protection']:
                            cell.protection = style['protection']
                        if style['alignment']:
                            cell.alignment = style['alignment']
                    else:
                        # 원본 스타일이 없으면 헤더 스타일 사용
                        header_coord = f"{chr(65+j)}{header_row}"  # A1, B1, C1...
                        if header_coord in original_styles:
                            style = original_styles[header_coord]
                            if style['font']:
                                cell.font = style['font']
                            if style['border']:
                                cell.border = style['border']
                            if style['fill']:
                                cell.fill = style['fill']
                            if style['number_format'] and "주문일자" not in header_cell_value:
                                cell.number_format = style['number_format']
                            if style['protection']:
                                cell.protection = style['protection']
                            if style['alignment']:
                                cell.alignment = style['alignment']
            
            # 컬럼 너비 조정 (원본과 동일하게)
            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column].width = adjusted_width
            
            wb.save(out_path)
        else:
            # input.xlsx가 없으면 기본 방식으로 저장
            df_brand.to_excel(out_path, index=False)
        
        return len(df_brand), out_path
    except Exception as e:
        log(f"오류 발생 ({brand}): {str(e)}")
        return 0, None

def main():
    st.set_page_config(
        page_title="발주서 생성기",
        page_icon="📋",
        layout="wide"
    )
    
    st.title("📋 발주서 생성기")
    st.markdown("---")
    
    # 사이드바 - 파일 업로드
    with st.sidebar:
        st.header("📁 파일 업로드")
        
        # 입력 파일 업로드
        input_file = st.file_uploader(
            "입력 파일",
            type=['xlsx'],
            help="주문 데이터가 포함된 엑셀 파일을 업로드하세요 (파일명 상관없음)"
        )
        
        st.markdown("---")
        st.header("📄 템플릿 파일")
        
        # input.xlsx에서 브랜드 목록을 가져와서 템플릿 업로드 제공
        template_files = {}
        if input_file:
            try:
                df_preview = pd.read_excel(input_file, dtype=str).fillna("")
                if "브랜드" in df_preview.columns:
                    available_brands = sorted(df_preview["브랜드"].unique())
                    
                    for brand in available_brands:
                        # 기존 BRAND_TEMPLATES에 있는 브랜드인지 확인
                        if brand in BRAND_TEMPLATES:
                            config = BRAND_TEMPLATES[brand]
                            template_file = st.file_uploader(
                                f"{brand} 템플릿 (선택사항)",
                                type=['xlsx'],
                                key=f"template_{brand}",
                                help=f"템플릿 파일 (파일명 상관없음) - 없으면 입력파일과 동일한 양식으로 생성"
                            )
                        else:
                            template_file = st.file_uploader(
                                f"{brand} 템플릿 (선택사항)",
                                type=['xlsx'],
                                key=f"template_{brand}",
                                help="템플릿 파일 (파일명 상관없음) - 없으면 입력파일과 동일한 양식으로 생성"
                            )
                        
                        if template_file:
                            template_files[brand] = template_file
                else:
                    st.warning("입력 파일에 '브랜드' 컬럼이 없습니다.")
            except Exception as e:
                st.error(f"입력 파일을 읽을 수 없습니다: {str(e)}")
        else:
            st.warning("입력 파일을 먼저 업로드해주세요.")
    
    # 메인 영역
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.header("⚙️ 설정")
        
        # 브랜드 선택
        st.subheader("브랜드 선택")
        
        # input.xlsx에서 실제 브랜드 목록 가져오기
        if input_file:
            try:
                df_preview = pd.read_excel(input_file, dtype=str).fillna("")
                if "브랜드" in df_preview.columns:
                    available_brands = sorted(df_preview["브랜드"].unique())
                    st.info(f"📋 입력 파일에서 발견된 브랜드: {', '.join(available_brands)}")
                    
                    selected_brands = []
                    for brand in available_brands:
                        if st.checkbox(f"{brand}", value=True, key=f"brand_{brand}"):
                            selected_brands.append(brand)
                else:
                    st.error("입력 파일에 '브랜드' 컬럼이 없습니다.")
                    selected_brands = []
            except Exception as e:
                st.error(f"입력 파일을 읽을 수 없습니다: {str(e)}")
                selected_brands = []
        else:
            st.warning("입력 파일을 먼저 업로드해주세요.")
            selected_brands = []
        
        # 실행 버튼
        st.markdown("---")
        if st.button("🚀 발주서 생성", type="primary", use_container_width=True):
            if not input_file:
                st.error("입력 파일을 업로드해주세요.")
                return
            
            if not selected_brands:
                st.error("최소 하나의 브랜드를 선택해주세요.")
                return
            
            # 템플릿이 없는 브랜드들에 대해 안내
            missing_templates = [b for b in selected_brands if b not in template_files]
            if missing_templates:
                st.info(f"📝 다음 브랜드는 input.xlsx와 동일한 양식으로 생성됩니다: {', '.join(missing_templates)}")
            
            # 처리 시작
            with st.spinner("발주서를 생성하고 있습니다..."):
                try:
                    # 입력 파일 처리
                    df = pd.read_excel(input_file, dtype=str).fillna("")
                    if "브랜드" not in df.columns:
                        st.error("입력 파일에 '브랜드' 컬럼이 없습니다.")
                        return
                    
                    # 임시 디렉토리 생성
                    with tempfile.TemporaryDirectory() as temp_dir:
                        temp_path = Path(temp_dir)
                        templates_dir = temp_path / "templates"
                        templates_dir.mkdir()
                        out_dir = temp_path / "output"
                        out_dir.mkdir()
                        
                        # 템플릿 파일들 저장
                        for brand, template_file in template_files.items():
                            if brand in selected_brands:
                                template_path = templates_dir / BRAND_TEMPLATES[brand]["template_file"]
                                with open(template_path, "wb") as f:
                                    f.write(template_file.getbuffer())
                        
                        # 각 브랜드별로 처리
                        results = []
                        total_rows = 0
                        
                        progress_bar = st.progress(0)
                        status_text = st.empty()
                        
                        for i, brand in enumerate(selected_brands):
                            status_text.text(f"처리 중: {brand}")
                            progress_bar.progress((i + 1) / len(selected_brands))
                            
                            # 브랜드별 데이터 필터링
                            df_brand = df[df["브랜드"] == brand].copy()
                            if df_brand.empty:
                                st.warning(f"{brand}: 데이터가 없습니다.")
                                continue
                            
                            # 템플릿이 있는 경우와 없는 경우 분기 처리
                            if brand in template_files and brand in BRAND_TEMPLATES:
                                # 기존 템플릿 방식
                                n, path = process_brand(df_brand, brand, BRAND_TEMPLATES[brand], templates_dir, out_dir)
                            else:
                                # input.xlsx와 동일한 양식으로 생성 (서식 포함)
                                # input 파일을 임시로 저장
                                input_temp_path = temp_path / "input_temp.xlsx"
                                with open(input_temp_path, "wb") as f:
                                    f.write(input_file.getbuffer())
                                n, path = create_simple_balju(df_brand, brand, out_dir, str(input_temp_path))
                            
                            if n > 0:
                                results.append((brand, n, path))
                                total_rows += n
                                st.success(f"✅ {brand}: {n}건 처리 완료")
                        
                        progress_bar.empty()
                        status_text.empty()
                        
                        if results:
                            st.success(f"🎉 완료! 총 {total_rows}건 처리")
                            
                            # 결과 파일들을 zip으로 압축
                            zip_buffer = io.BytesIO()
                            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                                for brand, count, file_path in results:
                                    zip_file.write(file_path, file_path.name)
                            
                            zip_buffer.seek(0)
                            
                            # 다운로드 버튼
                            st.download_button(
                                label="📥 발주서 파일 다운로드 (ZIP)",
                                data=zip_buffer.getvalue(),
                                file_name=f"발주서_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                                mime="application/zip",
                                use_container_width=True
                            )
                            
                            # 개별 파일 다운로드
                            st.subheader("📄 개별 파일 다운로드")
                            for brand, count, file_path in results:
                                with open(file_path, "rb") as f:
                                    st.download_button(
                                        label=f"📄 {brand} 발주서 ({count}건)",
                                        data=f.read(),
                                        file_name=file_path.name,
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key=f"download_{brand}"
                                    )
                        else:
                            st.error("처리된 데이터가 없습니다.")
                
                except Exception as e:
                    st.error(f"오류가 발생했습니다: {str(e)}")
    
    with col2:
        st.header("ℹ️ 사용법")
        st.markdown("""
        1. **입력 파일 업로드**: 주문 데이터가 포함된 엑셀 파일 (파일명 상관없음)
        2. **브랜드 자동 감지**: 입력 파일의 '브랜드' 컬럼에서 자동으로 브랜드 목록 생성
        3. **템플릿 파일 업로드**: 각 브랜드별 템플릿 파일 (선택사항, 파일명 상관없음)
        4. **브랜드 선택**: 처리할 브랜드 선택
        5. **실행**: 발주서 생성 버튼 클릭
        6. **다운로드**: 생성된 파일들 다운로드
        """)
        
        st.markdown("---")
        st.subheader("📋 처리 방식")
        st.markdown("""
        • **템플릿 있는 브랜드**: 기존 템플릿 방식으로 처리
        • **템플릿 없는 브랜드**: input.xlsx와 동일한 양식으로 생성
        • **새로운 브랜드**: 자동으로 감지되어 처리
        """)

if __name__ == "__main__":
    main()
