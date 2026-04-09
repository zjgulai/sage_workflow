#!/usr/bin/env python3
"""
社媒数据格式转换器
支持: Brandwatch, Sprout Social, Hootsuite, Mention, Brand24
"""

import argparse
import csv
import sys


def convert_brandwatch(input_file):
    """转换Brandwatch格式"""
    results = []
    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            results.append({
                "platform": row.get("Platform", "").lower(),
                "date": row.get("Date", "")[:10],
                "mention": row.get("Author", ""),
                "author": row.get("Author", ""),
                "sentiment": row.get("Sentiment", "").lower(),
                "engagement": row.get("Engagement", "0"),
                "content": row.get("Title", row.get("Content", ""))[:200]
            })
    return results


def convert_sprout(input_file):
    """转换Sprout Social格式"""
    results = []
    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            results.append({
                "platform": row.get("Network", "").lower(),
                "date": row.get("Date", ""),
                "mention": row.get("Message ID", ""),
                "author": row.get("Author", ""),
                "sentiment": "",  # Sprout需要单独导出情感分析
                "engagement": int(row.get("Total Engagements", 0)),
                "content": row.get("Text", "")[:200]
            })
    return results


def convert_hootsuite(input_file):
    """转换Hootsuite格式"""
    results = []
    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            results.append({
                "platform": row.get("Network", "").lower(),
                "date": row.get("Date", ""),
                "mention": row.get("Post ID", ""),
                "author": row.get("Username", ""),
                "sentiment": "",
                "engagement": int(row.get("Engagements", 0)),
                "content": row.get("Message", "")[:200]
            })
    return results


def convert_mention(input_file):
    """转换Mention格式"""
    results = []
    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            sentiment = row.get("Sentiment", "").lower()
            if sentiment not in ["positive", "negative", "neutral"]:
                sentiment = ""

            results.append({
                "platform": row.get("Source", "").lower(),
                "date": row.get("Published At", ""),
                "mention": row.get("Title URL", ""),
                "author": row.get("Author Name", ""),
                "sentiment": sentiment,
                "engagement": 0,  # Mention不直接提供
                "content": row.get("Title", "")[:200]
            })
    return results


def convert_brand24(input_file):
    """转换Brand24格式"""
    results = []
    with open(input_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            results.append({
                "platform": row.get("Source", "").lower(),
                "date": row.get("Published", ""),
                "mention": row.get("Link", ""),
                "author": row.get("Author", ""),
                "sentiment": row.get("Sentiment", "").lower(),
                "engagement": row.get("Interactions", "0"),
                "content": row.get("Snippet", "")[:200]
            })
    return results


def save_to_csv(data, output_file):
    """保存为标准格式"""
    if not data:
        print("Warning: No data to save")
        return

    fieldnames = ["platform", "date", "mention", "author", "sentiment", "engagement", "content"]

    with open(output_file, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(data)

    print(f"Converted {len(data)} records to {output_file}")


def main():
    parser = argparse.ArgumentParser(description='Convert social media data formats')
    parser.add_argument('--input', required=True, help='Input CSV file')
    parser.add_argument('--format', required=True,
                        choices=['brandwatch', 'sprout', 'hootsuite', 'mention', 'brand24'],
                        help='Source format')
    parser.add_argument('--output', required=True, help='Output CSV file')

    args = parser.parse_args()

    converters = {
        'brandwatch': convert_brandwatch,
        'sprout': convert_sprout,
        'hootsuite': convert_hootsuite,
        'mention': convert_mention,
        'brand24': convert_brand24
    }

    print(f"Converting from {args.format} format...")

    try:
        data = converters[args.format](args.input)
        save_to_csv(data, args.output)
        print("Conversion complete!")
    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
