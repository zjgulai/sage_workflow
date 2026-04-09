#!/usr/bin/env python3
"""
数据验证脚本
检查CSV数据完整性和格式
"""

import argparse
import csv
import sys
from pathlib import Path


def validate_csv(input_file):
    """验证CSV文件"""
    errors = []
    warnings = []

    required_fields = ['asin', 'title', 'category', 'price', 'rating', 'review_count', 'bsr']

    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)

        # 检查必需字段
        missing_fields = set(required_fields) - set(reader.fieldnames)
        if missing_fields:
            errors.append(f"Missing required fields: {', '.join(missing_fields)}")

        # 检查数据
        for i, row in enumerate(reader, 1):
            # ASIN格式检查
            asin = row.get('asin', '')
            if not asin.startswith('B'):
                errors.append(f"Row {i}: Invalid ASIN format '{asin}'")

            # 价格检查
            try:
                price = float(row.get('price', 0))
                if price <= 0:
                    warnings.append(f"Row {i}: Price is zero or negative")
            except ValueError:
                errors.append(f"Row {i}: Invalid price value")

            # 评分检查
            try:
                rating = float(row.get('rating', 0))
                if not (1.0 <= rating <= 5.0):
                    warnings.append(f"Row {i}: Rating {rating} out of range")
            except ValueError:
                errors.append(f"Row {i}: Invalid rating value")

    return errors, warnings


def main():
    parser = argparse.ArgumentParser(description='Validate Amazon data CSV')
    parser.add_argument('--input', required=True, help='Input CSV file')
    parser.add_argument('--strict', action='store_true',
                        help='Treat warnings as errors')

    args = parser.parse_args()

    errors, warnings = validate_csv(args.input)

    print(f"\nValidation Results for: {args.input}")
    print("=" * 50)

    if errors:
        print(f"\n❌ Errors ({len(errors)}):")
        for error in errors:
            print(f"  - {error}")

    if warnings:
        print(f"\n⚠️  Warnings ({len(warnings)}):")
        for warning in warnings:
            print(f"  - {warning}")

    if not errors and not warnings:
        print("\n✅ All validations passed!")
        return 0

    if errors or (args.strict and warnings):
        return 1

    return 0


if __name__ == '__main__':
    sys.exit(main())
