#!/usr/bin/env python3
"""
FPA (Function Point Analysis) Report Generator
Generates Excel reports for software effort estimation using IFPUG method.
Features: Dropdown menus for complexity, formula-driven calculations.
"""

import argparse
import json
import sys
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


# Style definitions
TITLE_FONT = Font(name='SimHei', size=18, bold=True, color='000000')
HEADER_FONT = Font(name='SimHei', size=11, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
ALT_ROW_FILL = PatternFill(start_color='E7E6E6', end_color='E7E6E6', fill_type='solid')
PARAM_HEADER_FILL = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
INPUT_FILL = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
RESULT_FILL = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
BORDER = Border(
    left=Side(style='thin', color='A6A6A6'),
    right=Side(style='thin', color='A6A6A6'),
    top=Side(style='thin', color='A6A6A6'),
    bottom=Side(style='thin', color='A6A6A6')
)
CENTER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT_ALIGN = Alignment(horizontal='left', vertical='center', wrap_text=True)


def create_title_row(ws, title, row_num=2):
    """Create a title row with proper styling (no background)."""
    ws.cell(row=row_num, column=2, value=title)
    ws.cell(row=row_num, column=2).font = TITLE_FONT
    ws.cell(row=row_num, column=2).alignment = LEFT_ALIGN
    ws.row_dimensions[row_num].height = 30


def create_header_row(ws, headers, row_num):
    """Create a header row with styling."""
    for col, header in enumerate(headers, start=2):
        cell = ws.cell(row=row_num, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
    ws.row_dimensions[row_num].height = 25


def set_column_widths(ws, widths):
    """Set column widths."""
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def create_data_row(ws, data, row_num, is_alt=False):
    """Create a data row with optional alternating color."""
    for col, value in enumerate(data, start=2):
        cell = ws.cell(row=row_num, column=col, value=value)
        cell.alignment = LEFT_ALIGN if col == 2 else CENTER_ALIGN
        cell.border = BORDER
        if is_alt:
            cell.fill = ALT_ROW_FILL


def create_params_sheet(wb):
    """Create hidden parameters sheet with FP lookup tables."""
    ws = wb.create_sheet(title='参数表')
    
    # Function Point values table
    ws['A1'] = '功能点值对照表'
    ws['A1'].font = Font(bold=True)
    
    # Headers
    headers = ['功能类型', '低', '中', '高']
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = PARAM_HEADER_FILL
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
    
    # Data
    fp_values = [
        ['ILF', 7, 10, 15],
        ['EIF', 5, 7, 10],
        ['EI', 3, 4, 6],
        ['EO', 4, 5, 7],
        ['EQ', 3, 4, 6]
    ]
    
    for row_idx, row_data in enumerate(fp_values, start=3):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
    
    # Complexity options
    ws['E1'] = '复杂度选项'
    ws['E1'].font = Font(bold=True)
    ws['E2'] = '低'
    ws['E3'] = '中'
    ws['E4'] = '高'
    
    # Function type options
    ws['G1'] = '功能类型选项'
    ws['G1'].font = Font(bold=True)
    ws['G2'] = 'ILF'
    ws['G3'] = 'EIF'
    ws['G4'] = 'EI'
    ws['G5'] = 'EO'
    ws['G6'] = 'EQ'
    
    # Hide this sheet
    ws.sheet_state = 'hidden'
    
    return ws


def create_function_point_sheet(wb, ilf_data, eif_data, ei_data, eo_data, eq_data):
    """Create the function point counting worksheet with formulas and dropdowns."""
    ws = wb.create_sheet(title='功能点计数工作表')
    
    # Title
    create_title_row(ws, '功能点计数工作表 (Function Point Counting Sheet)', 2)
    
    # Headers - column layout: 序号(2), 功能类型(3), 功能名称(4), 功能描述(5), DET(6), RET/FTR(7), 复杂度(8), 功能点(9), 备注(10)
    headers = ['序号', '功能类型', '功能名称', '功能描述', 'DET', 'RET/FTR', '复杂度', '功能点', '备注']
    create_header_row(ws, headers, 4)
    
    # Set column widths
    set_column_widths(ws, [5, 8, 12, 18, 40, 8, 10, 10, 10, 20])
    
    # Create data validations
    # Complexity dropdown
    complexity_dv = DataValidation(
        type='list',
        formula1='"低,中,高"',
        allow_blank=True,
        showDropDown=False
    )
    complexity_dv.error = '请选择：低、中、高'
    complexity_dv.errorTitle = '无效输入'
    complexity_dv.prompt = '请选择复杂度'
    complexity_dv.promptTitle = '复杂度'
    ws.add_data_validation(complexity_dv)
    
    # Function type dropdown
    type_dv = DataValidation(
        type='list',
        formula1='"ILF,EIF,EI,EO,EQ"',
        allow_blank=True,
        showDropDown=False
    )
    type_dv.error = '请选择：ILF、EIF、EI、EO、EQ'
    type_dv.errorTitle = '无效输入'
    type_dv.prompt = '请选择功能类型'
    type_dv.promptTitle = '功能类型'
    ws.add_data_validation(type_dv)
    
    # Data rows - track row ranges for each type
    data_start_row = 5
    row_num = 5
    seq = 1
    all_data = [
        ('ILF', ilf_data, 'ret'),
        ('EIF', eif_data, 'ret'),
        ('EI', ei_data, 'ftr'),
        ('EO', eo_data, 'ftr'),
        ('EQ', eq_data, 'ftr')
    ]
    
    type_row_ranges = {}  # Track row ranges for each type
    
    for fp_type, data_list, rate_field in all_data:
        type_start = row_num
        for item in data_list:
            # Sequence number
            cell = ws.cell(row=row_num, column=2, value=seq)
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            
            # Function type (with dropdown)
            cell = ws.cell(row=row_num, column=3, value=fp_type)
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            type_dv.add(cell)
            
            # Function name
            cell = ws.cell(row=row_num, column=4, value=item.get('name', ''))
            cell.alignment = LEFT_ALIGN
            cell.border = BORDER
            
            # Description
            cell = ws.cell(row=row_num, column=5, value=item.get('description', ''))
            cell.alignment = LEFT_ALIGN
            cell.border = BORDER
            
            # DET (input cell - yellow)
            cell = ws.cell(row=row_num, column=6, value=item.get('det', 0))
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            cell.fill = INPUT_FILL
            
            # RET/FTR (input cell - yellow)
            cell = ws.cell(row=row_num, column=7, value=item.get(rate_field, 0))
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            cell.fill = INPUT_FILL
            
            # Complexity (dropdown - yellow)
            cell = ws.cell(row=row_num, column=8, value=item.get('complexity', '中'))
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            cell.fill = INPUT_FILL
            complexity_dv.add(cell)
            
            # Function Point (formula - green)
            # Formula: Use nested IF to lookup FP value based on type and complexity
            # VLOOKUP approach using parameters sheet
            col_c = get_column_letter(3)  # Type column
            col_h = get_column_letter(8)  # Complexity column
            row = row_num
            
            # Build formula that looks up from parameters sheet
            # =IF(OR(C5="",H5=""),0,IF(H5="低",VLOOKUP(C5,参数表!A:C,2,FALSE),IF(H5="中",VLOOKUP(C5,参数表!A:D,3,FALSE),VLOOKUP(C5,参数表!A:E,4,FALSE))))
            fp_formula = f'=IF(OR({col_c}{row}="",{col_h}{row}=""),0,IF({col_h}{row}="低",VLOOKUP({col_c}{row},参数表!A:C,2,FALSE),IF({col_h}{row}="中",VLOOKUP({col_c}{row},参数表!A:D,3,FALSE),VLOOKUP({col_c}{row},参数表!A:E,4,FALSE))))'
            
            cell = ws.cell(row=row_num, column=9, value=fp_formula)
            cell.alignment = CENTER_ALIGN
            cell.border = BORDER
            cell.fill = RESULT_FILL
            
            # Remark
            cell = ws.cell(row=row_num, column=10, value=item.get('remark', ''))
            cell.alignment = LEFT_ALIGN
            cell.border = BORDER
            
            # Alternating row color for non-input cells
            if seq % 2 == 0:
                for col in [2, 3, 4, 5, 10]:
                    ws.cell(row=row_num, column=col).fill = ALT_ROW_FILL
            
            row_num += 1
            seq += 1
        
        type_end = row_num - 1
        if type_start <= type_end:
            type_row_ranges[fp_type] = (type_start, type_end)
    
    data_end_row = row_num - 1
    
    # Summary section
    row_num += 2
    summary_start_row = row_num
    summary_headers = ['功能类型', '数量', '低复杂度数', '中复杂度数', '高复杂度数', '功能点小计']
    create_header_row(ws, summary_headers, row_num)
    row_num += 1
    
    # Summary data with formulas
    summary_data_start = row_num
    for fp_type in ['ILF', 'EIF', 'EI', 'EO', 'EQ']:
        type_start, type_end = type_row_ranges.get(fp_type, (data_start_row, data_start_row - 1))
        
        # Type name
        cell = ws.cell(row=row_num, column=2, value=fp_type)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        
        # Count formula
        if type_start <= type_end:
            count_formula = f'=COUNTIF(C{data_start_row}:C{data_end_row},B{row_num})'
            low_formula = f'=COUNTIFS(C{data_start_row}:C{data_end_row},B{row_num},H{data_start_row}:H{data_end_row},"低")'
            mid_formula = f'=COUNTIFS(C{data_start_row}:C{data_end_row},B{row_num},H{data_start_row}:H{data_end_row},"中")'
            high_formula = f'=COUNTIFS(C{data_start_row}:C{data_end_row},B{row_num},H{data_start_row}:H{data_end_row},"高")'
            fp_sum_formula = f'=SUMIF(C{data_start_row}:C{data_end_row},B{row_num},I{data_start_row}:I{data_end_row})'
        else:
            count_formula = '=0'
            low_formula = '=0'
            mid_formula = '=0'
            high_formula = '=0'
            fp_sum_formula = '=0'
        
        # Count
        cell = ws.cell(row=row_num, column=3, value=count_formula)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = RESULT_FILL
        
        # Low count
        cell = ws.cell(row=row_num, column=4, value=low_formula)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = RESULT_FILL
        
        # Mid count
        cell = ws.cell(row=row_num, column=5, value=mid_formula)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = RESULT_FILL
        
        # High count
        cell = ws.cell(row=row_num, column=6, value=high_formula)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = RESULT_FILL
        
        # FP sum
        cell = ws.cell(row=row_num, column=7, value=fp_sum_formula)
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = RESULT_FILL
        
        row_num += 1
    
    summary_data_end = row_num - 1
    
    # Total row with formulas
    cell = ws.cell(row=row_num, column=2, value='合计')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.font = Font(bold=True)
    
    # Total count
    cell = ws.cell(row=row_num, column=3, value=f'=SUM(C{summary_data_start}:C{summary_data_end})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.font = Font(bold=True)
    
    # Total low
    cell = ws.cell(row=row_num, column=4, value=f'=SUM(D{summary_data_start}:D{summary_data_end})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    
    # Total mid
    cell = ws.cell(row=row_num, column=5, value=f'=SUM(E{summary_data_start}:E{summary_data_end})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    
    # Total high
    cell = ws.cell(row=row_num, column=6, value=f'=SUM(F{summary_data_start}:F{summary_data_end})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    
    # Total FP
    total_fp_row = row_num
    cell = ws.cell(row=row_num, column=7, value=f'=SUM(G{summary_data_start}:G{summary_data_end})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.font = Font(bold=True)
    
    return ws, total_fp_row, summary_start_row


def create_gsc_sheet(wb, gsc_data):
    """Create the General System Characteristics worksheet with formulas."""
    ws = wb.create_sheet(title='调整因子评估表')
    
    # Title
    create_title_row(ws, '调整因子评估表 (General System Characteristics)', 2)
    
    # Headers
    headers = ['特性编号', '特性名称', '评分 (0-5)', '评分依据']
    create_header_row(ws, headers, 4)
    
    # Set column widths
    set_column_widths(ws, [5, 12, 25, 12, 60])
    
    # Create score validation (0-5)
    score_dv = DataValidation(
        type='whole',
        operator='between',
        formula1='0',
        formula2='5',
        allow_blank=False
    )
    score_dv.error = '请输入0-5之间的整数'
    score_dv.errorTitle = '无效评分'
    score_dv.prompt = '请输入0-5的评分'
    score_dv.promptTitle = '评分'
    ws.add_data_validation(score_dv)
    
    # Data rows
    row_num = 5
    gsc_start_row = row_num
    for i, item in enumerate(gsc_data):
        # ID
        cell = ws.cell(row=row_num, column=2, value=item.get('id', i+1))
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        
        # Name
        cell = ws.cell(row=row_num, column=3, value=item.get('name', ''))
        cell.alignment = LEFT_ALIGN
        cell.border = BORDER
        
        # Score (input - yellow)
        cell = ws.cell(row=row_num, column=4, value=item.get('score', 0))
        cell.alignment = CENTER_ALIGN
        cell.border = BORDER
        cell.fill = INPUT_FILL
        score_dv.add(cell)
        
        # Rationale
        cell = ws.cell(row=row_num, column=5, value=item.get('rationale', ''))
        cell.alignment = LEFT_ALIGN
        cell.border = BORDER
        
        if i % 2 == 1:
            for col in [2, 3, 5]:
                ws.cell(row=row_num, column=col).fill = ALT_ROW_FILL
        
        row_num += 1
    
    gsc_end_row = row_num - 1
    
    # VAF calculation section with formulas
    row_num += 2
    vaf_section_start = row_num
    create_title_row(ws, '价值调整因子 (VAF) 计算', row_num)
    row_num += 2
    
    # Total score (formula)
    cell = ws.cell(row=row_num, column=2, value='特性评分总和')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value=f'=SUM(D{gsc_start_row}:D{gsc_end_row})')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    total_score_cell = f'C{row_num}'
    row_num += 1
    
    # VAF formula description
    cell = ws.cell(row=row_num, column=2, value='VAF计算公式')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value='VAF = 0.65 + 0.01 × Σ(特性评分)')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # VAF calculation (formula)
    cell = ws.cell(row=row_num, column=2, value='VAF计算过程')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value=f'="VAF = 0.65 + 0.01 × "&{total_score_cell}&" = "&TEXT(0.65+0.01*{total_score_cell},"0.00")')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # VAF final value (formula)
    cell = ws.cell(row=row_num, column=2, value='VAF最终值')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    cell.font = Font(bold=True)
    
    vaf_cell_row = row_num
    cell = ws.cell(row=row_num, column=3, value=f'=0.65+0.01*{total_score_cell}')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.font = Font(bold=True)
    cell.number_format = '0.00'
    
    return ws, vaf_cell_row


def create_effort_sheet(wb, project_name, system_boundary, productivity, productivity_basis, fp_sheet_total_row, vaf_cell_row):
    """Create the effort estimation report worksheet with formulas."""
    ws = wb.create_sheet(title='工作量估算报告')
    
    # Title
    create_title_row(ws, '工作量估算报告 (Effort Estimation Report)', 2)
    
    # Set column widths
    set_column_widths(ws, [5, 25, 60, 15, 15])
    
    # Project info section
    row_num = 4
    create_title_row(ws, '一、项目基本信息', row_num)
    row_num += 2
    
    info_headers = ['项目', '内容']
    create_header_row(ws, info_headers, row_num)
    row_num += 1
    
    # Project name (input - yellow)
    cell = ws.cell(row=row_num, column=2, value='项目名称')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value=project_name)
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    cell.fill = INPUT_FILL
    project_name_row = row_num
    row_num += 1
    
    create_data_row(ws, ['评估日期', datetime.now().strftime('%Y-%m-%d')], row_num, True)
    row_num += 1
    create_data_row(ws, ['评估方法', 'IFPUG 功能点分析法'], row_num, False)
    row_num += 2
    
    # System boundary section
    create_title_row(ws, '二、系统边界描述', row_num)
    row_num += 2
    
    # Merge cells for system boundary description
    cell = ws.cell(row=row_num, column=2, value=system_boundary)
    cell.alignment = LEFT_ALIGN
    ws.merge_cells(start_row=row_num, start_column=2, end_row=row_num+3, end_column=5)
    for r in range(row_num, row_num+4):
        for c in range(2, 6):
            ws.cell(row=r, column=c).border = BORDER
    row_num += 5
    
    # Function point summary section with formulas
    create_title_row(ws, '三、功能点计数汇总', row_num)
    row_num += 2
    
    fp_headers = ['项目', '数值', '说明']
    create_header_row(ws, fp_headers, row_num)
    row_num += 1
    
    # UFP (reference to function point sheet)
    cell = ws.cell(row=row_num, column=2, value='未调整功能点数 (UFP)')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    ufp_row = row_num
    cell = ws.cell(row=row_num, column=3, value=f"=功能点计数工作表!G{fp_sheet_total_row}")
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    
    cell = ws.cell(row=row_num, column=4, value='各类型功能点之和')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # VAF (reference to GSC sheet)
    cell = ws.cell(row=row_num, column=2, value='价值调整因子 (VAF)')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    vaf_row = row_num
    cell = ws.cell(row=row_num, column=3, value=f"=调整因子评估表!C{vaf_cell_row}")
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.number_format = '0.00'
    
    cell = ws.cell(row=row_num, column=4, value='基于14个通用特性计算')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # AFP (formula)
    cell = ws.cell(row=row_num, column=2, value='调整后功能点数 (AFP)')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    afp_row = row_num
    cell = ws.cell(row=row_num, column=3, value=f'=C{ufp_row}*C{vaf_row}')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.number_format = '0.0'
    
    cell = ws.cell(row=row_num, column=4, value=f'=CONCATENATE("AFP = UFP × VAF = ",C{ufp_row}," × ",TEXT(C{vaf_row},"0.00"))')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 2
    
    # Productivity section
    create_title_row(ws, '四、生产率参数', row_num)
    row_num += 2
    
    prod_headers = ['项目', '数值', '依据/说明']
    create_header_row(ws, prod_headers, row_num)
    row_num += 1
    
    # Productivity (input - yellow)
    cell = ws.cell(row=row_num, column=2, value='生产率 (FP/人天)')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    
    prod_row = row_num
    cell = ws.cell(row=row_num, column=3, value=productivity)
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = INPUT_FILL
    cell.number_format = '0.00'
    
    cell = ws.cell(row=row_num, column=4, value=productivity_basis)
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 2
    
    # Effort estimation section with formulas
    create_title_row(ws, '五、工作量估算结果', row_num)
    row_num += 2
    
    effort_headers = ['估算单位', '计算公式', '估算结果', '说明']
    create_header_row(ws, effort_headers, row_num)
    row_num += 1
    
    # Days (formula)
    cell = ws.cell(row=row_num, column=2, value='人天')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    days_row = row_num
    cell = ws.cell(row=row_num, column=3, value=f'=CONCATENATE(TEXT(C{afp_row},"0.0")," ÷ ",TEXT(C{prod_row},"0.00"))')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=4, value=f'=C{afp_row}/C{prod_row}')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.number_format = '0.0'
    cell.font = Font(bold=True)
    
    cell = ws.cell(row=row_num, column=5, value='基础工作量')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # Months (formula)
    cell = ws.cell(row=row_num, column=2, value='人月')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value=f'=CONCATENATE(TEXT(D{days_row},"0.0")," ÷ 22")')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=4, value=f'=D{days_row}/22')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.number_format = '0.0'
    
    cell = ws.cell(row=row_num, column=5, value='按每月22个工作日')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 1
    
    # Years (formula)
    cell = ws.cell(row=row_num, column=2, value='人年')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=3, value=f'=CONCATENATE(TEXT(D{days_row},"0.0")," ÷ 250")')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    
    cell = ws.cell(row=row_num, column=4, value=f'=D{days_row}/250')
    cell.alignment = CENTER_ALIGN
    cell.border = BORDER
    cell.fill = RESULT_FILL
    cell.number_format = '0.00'
    
    cell = ws.cell(row=row_num, column=5, value='按每年250个工作日')
    cell.alignment = LEFT_ALIGN
    cell.border = BORDER
    row_num += 2
    
    # Notes section
    create_title_row(ws, '六、备注与假设', row_num)
    row_num += 2
    
    notes = """1. 本评估基于IFPUG功能点分析标准进行
2. 生产率参数根据项目类型、团队经验、技术栈等因素综合确定
3. 工作量估算仅包含开发工作量，不包含项目管理、测试、部署等额外工作
4. 实际工作量可能因需求变更、技术风险等因素有所调整
5. 建议在项目启动后根据实际情况进行调整
6. 黄色单元格为可编辑区域，绿色单元格为公式自动计算"""
    
    cell = ws.cell(row=row_num, column=2, value=notes)
    cell.alignment = LEFT_ALIGN
    ws.merge_cells(start_row=row_num, start_column=2, end_row=row_num+6, end_column=5)
    for r in range(row_num, row_num+7):
        for c in range(2, 6):
            ws.cell(row=r, column=c).border = BORDER
    
    return ws


def generate_report(args):
    """Generate the complete FPA report with formulas and dropdowns."""
    # Parse JSON data
    ilf_data = json.loads(args.ilf_data) if args.ilf_data else []
    eif_data = json.loads(args.eif_data) if args.eif_data else []
    ei_data = json.loads(args.ei_data) if args.ei_data else []
    eo_data = json.loads(args.eo_data) if args.eo_data else []
    eq_data = json.loads(args.eq_data) if args.eq_data else []
    gsc_data = json.loads(args.gsc_data) if args.gsc_data else []
    
    # Create workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    # Create parameters sheet first (hidden)
    create_params_sheet(wb)
    
    # Create function point sheet with formulas
    fp_sheet, fp_total_row, summary_row = create_function_point_sheet(
        wb, ilf_data, eif_data, ei_data, eo_data, eq_data
    )
    
    # Create GSC sheet with formulas
    gsc_sheet, vaf_row = create_gsc_sheet(wb, gsc_data)
    
    # Create effort sheet with formulas
    create_effort_sheet(
        wb, args.project_name, args.system_boundary,
        float(args.productivity), args.productivity_basis,
        fp_total_row, vaf_row
    )
    
    # Save workbook
    wb.save(args.output_path)
    print(f"Report generated successfully: {args.output_path}")
    return args.output_path


def main():
    parser = argparse.ArgumentParser(
        description='FPA Report Generator - Generate Function Point Analysis Excel reports with formulas'
    )
    
    subparsers = parser.add_subparsers(dest='command', help='Commands')
    
    # Generate command
    gen_parser = subparsers.add_parser('generate', help='Generate FPA report')
    gen_parser.add_argument('--project_name', required=True, help='Project name')
    gen_parser.add_argument('--system_boundary', required=True, help='System boundary description')
    gen_parser.add_argument('--ilf_data', default='[]', help='ILF data as JSON array')
    gen_parser.add_argument('--eif_data', default='[]', help='EIF data as JSON array')
    gen_parser.add_argument('--ei_data', default='[]', help='EI data as JSON array')
    gen_parser.add_argument('--eo_data', default='[]', help='EO data as JSON array')
    gen_parser.add_argument('--eq_data', default='[]', help='EQ data as JSON array')
    gen_parser.add_argument('--gsc_data', default='[]', help='GSC data as JSON array')
    gen_parser.add_argument('--productivity', type=float, default=0.8, help='Productivity (FP/person-day)')
    gen_parser.add_argument('--productivity_basis', default='', help='Basis for productivity selection')
    gen_parser.add_argument('--output_path', required=True, help='Output Excel file path')
    
    args = parser.parse_args()
    
    if args.command == 'generate':
        generate_report(args)
    else:
        parser.print_help()


if __name__ == '__main__':
    main()
