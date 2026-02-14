#!/usr/bin/env python3
"""
FPA Analysis Helper
Helps analyze requirement documents and generate FPA data structures.
"""

import json
import argparse
from openpyxl import load_workbook


def get_complexity_ilf_eif(det, ret):
    """Calculate complexity for ILF/EIF based on DET and RET."""
    if ret <= 1:
        if det <= 19:
            return "低"
        elif det <= 50:
            return "低"
        else:
            return "中"
    elif ret <= 5:
        if det <= 19:
            return "低"
        elif det <= 50:
            return "中"
        else:
            return "高"
    else:
        if det <= 19:
            return "中"
        elif det <= 50:
            return "高"
        else:
            return "高"


def get_complexity_ei(det, ftr):
    """Calculate complexity for EI based on DET and FTR."""
    if ftr <= 1:
        if det <= 4:
            return "低"
        elif det <= 15:
            return "低"
        else:
            return "中"
    elif ftr == 2:
        if det <= 4:
            return "低"
        elif det <= 15:
            return "中"
        else:
            return "高"
    else:
        if det <= 4:
            return "中"
        elif det <= 15:
            return "高"
        else:
            return "高"


def get_complexity_eo_eq(det, ftr):
    """Calculate complexity for EO/EQ based on DET and FTR."""
    if ftr <= 1:
        if det <= 5:
            return "低"
        elif det <= 19:
            return "低"
        else:
            return "中"
    elif ftr <= 3:
        if det <= 5:
            return "低"
        elif det <= 19:
            return "中"
        else:
            return "高"
    else:
        if det <= 5:
            return "中"
        elif det <= 19:
            return "高"
        else:
            return "高"


def get_fp_value(fp_type, complexity):
    """Get function point value based on type and complexity."""
    fp_values = {
        "ILF": {"低": 7, "中": 10, "高": 15},
        "EIF": {"低": 5, "中": 7, "高": 10},
        "EI": {"低": 3, "中": 4, "高": 6},
        "EO": {"低": 4, "中": 5, "高": 7},
        "EQ": {"低": 3, "中": 4, "高": 6}
    }
    return fp_values.get(fp_type, {}).get(complexity, 0)


def create_ilf_item(name, description, det, ret, remark=""):
    """Create an ILF item with calculated complexity and FP."""
    complexity = get_complexity_ilf_eif(det, ret)
    fp = get_fp_value("ILF", complexity)
    return {
        "name": name,
        "description": description,
        "det": det,
        "ret": ret,
        "complexity": complexity,
        "fp": fp,
        "remark": remark
    }


def create_eif_item(name, description, det, ret, remark=""):
    """Create an EIF item with calculated complexity and FP."""
    complexity = get_complexity_ilf_eif(det, ret)
    fp = get_fp_value("EIF", complexity)
    return {
        "name": name,
        "description": description,
        "det": det,
        "ret": ret,
        "complexity": complexity,
        "fp": fp,
        "remark": remark
    }


def create_ei_item(name, description, det, ftr, remark=""):
    """Create an EI item with calculated complexity and FP."""
    complexity = get_complexity_ei(det, ftr)
    fp = get_fp_value("EI", complexity)
    return {
        "name": name,
        "description": description,
        "det": det,
        "ftr": ftr,
        "complexity": complexity,
        "fp": fp,
        "remark": remark
    }


def create_eo_item(name, description, det, ftr, remark=""):
    """Create an EO item with calculated complexity and FP."""
    complexity = get_complexity_eo_eq(det, ftr)
    fp = get_fp_value("EO", complexity)
    return {
        "name": name,
        "description": description,
        "det": det,
        "ftr": ftr,
        "complexity": complexity,
        "fp": fp,
        "remark": remark
    }


def create_eq_item(name, description, det, ftr, remark=""):
    """Create an EQ item with calculated complexity and FP."""
    complexity = get_complexity_eo_eq(det, ftr)
    fp = get_fp_value("EQ", complexity)
    return {
        "name": name,
        "description": description,
        "det": det,
        "ftr": ftr,
        "complexity": complexity,
        "fp": fp,
        "remark": remark
    }


def create_gsc_item(id, name, score, rationale):
    """Create a GSC item."""
    return {
        "id": id,
        "name": name,
        "score": score,
        "rationale": rationale
    }


def analyze_report(filepath):
    """Analyze an existing FPA report and print summary."""
    try:
        wb = load_workbook(filepath)
        print(f"\n=== FPA Report Analysis ===")
        print(f"File: {filepath}")
        print(f"Sheets: {wb.sheetnames}")
        
        # Read effort sheet
        if '工作量估算报告' in wb.sheetnames:
            ws = wb['工作量估算报告']
            print("\n--- Effort Summary ---")
            for row in ws.iter_rows(min_row=20, max_row=40, min_col=2, max_col=4):
                values = [cell.value for cell in row if cell.value]
                if values:
                    print(" | ".join(str(v) for v in values))
        
        wb.close()
    except Exception as e:
        print(f"Error analyzing report: {e}")


def main():
    parser = argparse.ArgumentParser(
        description='FPA Analysis Helper - Utilities for FPA calculations'
    )
    
    subparsers = parser.add_subparsers(dest='command', help='Commands')
    
    # Analyze command
    analyze_parser = subparsers.add_parser('analyze', help='Analyze an existing FPA report')
    analyze_parser.add_argument('filepath', help='Path to FPA report Excel file')
    
    # Complexity calculation commands
    ilf_parser = subparsers.add_parser('calc_ilf', help='Calculate ILF complexity and FP')
    ilf_parser.add_argument('--det', type=int, required=True, help='DET count')
    ilf_parser.add_argument('--ret', type=int, required=True, help='RET count')
    
    ei_parser = subparsers.add_parser('calc_ei', help='Calculate EI complexity and FP')
    ei_parser.add_argument('--det', type=int, required=True, help='DET count')
    ei_parser.add_argument('--ftr', type=int, required=True, help='FTR count')
    
    eo_parser = subparsers.add_parser('calc_eo', help='Calculate EO/EQ complexity and FP')
    eo_parser.add_argument('--det', type=int, required=True, help='DET count')
    eo_parser.add_argument('--ftr', type=int, required=True, help='FTR count')
    
    # Show reference
    ref_parser = subparsers.add_parser('reference', help='Show FPA reference values')
    
    args = parser.parse_args()
    
    if args.command == 'analyze':
        analyze_report(args.filepath)
    elif args.command == 'calc_ilf':
        complexity = get_complexity_ilf_eif(args.det, args.ret)
        fp = get_fp_value("ILF", complexity)
        print(f"ILF: DET={args.det}, RET={args.ret} -> Complexity: {complexity}, FP: {fp}")
    elif args.command == 'calc_ei':
        complexity = get_complexity_ei(args.det, args.ftr)
        fp = get_fp_value("EI", complexity)
        print(f"EI: DET={args.det}, FTR={args.ftr} -> Complexity: {complexity}, FP: {fp}")
    elif args.command == 'calc_eo':
        complexity = get_complexity_eo_eq(args.det, args.ftr)
        fp = get_fp_value("EO", complexity)
        print(f"EO: DET={args.det}, FTR={args.ftr} -> Complexity: {complexity}, FP: {fp}")
    elif args.command == 'reference':
        print("\n=== FPA Reference Values ===\n")
        print("Function Point Values by Type and Complexity:")
        print("-" * 50)
        print(f"{'Type':<6} | {'Low':<6} | {'Medium':<8} | {'High':<6}")
        print("-" * 50)
        for fp_type, values in {"ILF": {"低": 7, "中": 10, "高": 15},
                                 "EIF": {"低": 5, "中": 7, "高": 10},
                                 "EI": {"低": 3, "中": 4, "高": 6},
                                 "EO": {"低": 4, "中": 5, "高": 7},
                                 "EQ": {"低": 3, "中": 4, "高": 6}}.items():
            print(f"{fp_type:<6} | {values['低']:<6} | {values['中']:<8} | {values['高']:<6}")
        print("\nVAF Formula: VAF = 0.65 + 0.01 × Σ(14 GSC scores)")
        print("AFP Formula: AFP = UFP × VAF")
        print("Effort Formula: Effort = AFP ÷ Productivity")
    else:
        parser.print_help()


if __name__ == '__main__':
    main()
