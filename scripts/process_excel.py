# -*- coding: utf-8 -*-
"""
Xiaohongshu Excel Data Processor
================================
Reads a Xiaohongshu creator center Excel export and outputs JSON for the dashboard.

Usage:
    python process_excel.py <path-to-excel-file>

Output:
    Prints JSON to stdout with structure:
    {
        "notes": [...],
        "months": [...],
        "highLikesKeywords": [...],
        "highFollowersKeywords": [...]
    }
"""

import sys
import os
import re
import json
from collections import Counter


def find_column(df_columns, possible_names):
    """Try to match a column name from a list of possible names."""
    columns_lower = {col.lower().strip(): col for col in df_columns}
    for name in possible_names:
        if name in df_columns:
            return name
        if name.lower() in columns_lower:
            return columns_lower[name.lower()]
        for col in df_columns:
            if name in col or name.lower() in col.lower():
                return col
    return None


def analyze_keywords(notes, metric, top_n=30):
    """Extract top keywords from titles of best-performing notes."""
    sorted_notes = sorted(notes, key=lambda x: x.get(metric, 0), reverse=True)[:20]
    titles = ' '.join(n.get('title', '') for n in sorted_notes)

    # Remove emoji and special characters
    titles = re.sub(
        r'[\U0001F600-\U0001F64F\U0001F300-\U0001F5FF'
        r'\U0001F680-\U0001F6FF\U0001F1E0-\U0001F1FF]', '', titles)
    titles = re.sub(r'[^\w\s\u4e00-\u9fff]', ' ', titles)

    words = []
    for word in titles.split():
        word = word.strip().lower()
        if len(word) >= 2:
            words.append(word)

    # Chinese n-gram tokenization (bigrams + trigrams)
    chinese_text = ''.join(re.findall(r'[\u4e00-\u9fff]+', titles))
    for i in range(len(chinese_text) - 1):
        words.append(chinese_text[i:i+2])
    for i in range(len(chinese_text) - 2):
        words.append(chinese_text[i:i+3])

    stopwords = {
        '\u7684', '\u4e86', '\u662f', '\u5728', '\u6211', '\u6709', '\u548c',
        '\u5c31', '\u4e0d', '\u4eba', '\u90fd', '\u4e00', '\u4e2a', '\u4e0a',
        '\u8fd9', '\u4e3a', '\u5417', '\u4f60', '\u5230', '\u8bf4', '\u8981',
        '\u4f1a', '\u6765', '\u5bf9', '\u53ef\u4ee5', '\u4ec0\u4e48',
        '\u6ca1\u6709', '\u600e\u4e48', '\u90a3\u4e48', '\u8fd9\u4e2a',
        '\u4e00\u4e2a'
    }

    word_counts = Counter(w for w in words if w not in stopwords and len(w) >= 2)
    return word_counts.most_common(top_n)


def process_excel(excel_path):
    """Read Excel and return dashboard data dict."""
    import pandas as pd

    df = pd.read_excel(excel_path)
    print(f"Read {len(df)} rows, columns: {list(df.columns)}", file=sys.stderr)

    # Column name mappings (flexible matching for different export versions)
    mappings = {
        'title': ['笔记标题', '标题', 'title', '内容标题'],
        'date': ['发布时间', '发布日期', 'date', '时间', '创建时间'],
        'type': ['笔记类型', '类型', 'type', '内容类型'],
        'impressions': ['曝光量', '曝光', 'impressions', '展现量', '展现'],
        'views': ['阅读量', '观看量', 'views', '播放量', '点击量'],
        'ctr': ['点击率', 'ctr', '点击转化率'],
        'likes': ['点赞数', '点赞', 'likes', '赞'],
        'comments': ['评论数', '评论', 'comments'],
        'collects': ['收藏数', '收藏', 'collects', '收藏量'],
        'followers': ['涨粉数', '涨粉', 'followers', '新增粉丝', '粉丝增长'],
        'shares': ['分享数', '分享', 'shares', '分享量'],
        'avgViewTime': ['平均阅读时长', '平均观看时长', 'avgViewTime', '平均时长']
    }

    actual = {}
    for key, names in mappings.items():
        col = find_column(df.columns, names)
        if col:
            actual[key] = col
    print(f"Mapped columns: {actual}", file=sys.stderr)

    # Process each row into a note dict
    notes = []
    for _, row in df.iterrows():
        note = {}

        # Title (required)
        if 'title' not in actual:
            continue
        title = str(row[actual['title']]).strip()
        if not title or title == 'nan':
            continue
        note['title'] = title

        # Date
        if 'date' in actual:
            date_val = row[actual['date']]
            if pd.notna(date_val):
                if hasattr(date_val, 'strftime'):
                    note['date'] = date_val.strftime('%Y-%m-%d')
                else:
                    try:
                        note['date'] = pd.to_datetime(str(date_val)).strftime('%Y-%m-%d')
                    except Exception:
                        note['date'] = str(date_val)[:10]
                note['month'] = note['date'][:7]

        # Type
        if 'type' in actual:
            type_val = str(row[actual['type']]).strip()
            note['type'] = '\u89c6\u9891' if '\u89c6\u9891' in type_val else '\u56fe\u6587'
        else:
            note['type'] = '\u56fe\u6587'

        # Numeric fields
        for field in ['impressions', 'views', 'likes', 'comments',
                      'collects', 'followers', 'shares', 'avgViewTime']:
            if field in actual:
                val = row[actual[field]]
                try:
                    if pd.isna(val):
                        note[field] = 0
                    else:
                        note[field] = int(float(
                            str(val).replace(',', '').replace('%', '')))
                except Exception:
                    note[field] = 0
            else:
                note[field] = 0

        # CTR (special handling for percentage format)
        if 'ctr' in actual:
            ctr_val = row[actual['ctr']]
            try:
                if pd.isna(ctr_val):
                    note['ctr'] = 0
                elif '%' in str(ctr_val):
                    note['ctr'] = float(str(ctr_val).replace('%', '')) / 100
                elif float(ctr_val) > 1:
                    note['ctr'] = float(ctr_val) / 100
                else:
                    note['ctr'] = float(ctr_val)
            except Exception:
                note['ctr'] = 0
        elif note.get('impressions', 0) > 0:
            note['ctr'] = round(note.get('views', 0) / note['impressions'], 3)
        else:
            note['ctr'] = 0

        notes.append(note)

    # Sort by date
    notes.sort(key=lambda n: n.get('date', ''))

    # Extract months
    months = sorted(set(n.get('month', '') for n in notes if n.get('month')))

    # Keyword analysis
    data = {
        'notes': notes,
        'months': months,
        'highLikesKeywords': analyze_keywords(notes, 'likes'),
        'highFollowersKeywords': analyze_keywords(notes, 'followers')
    }

    print(f"Processed {len(notes)} notes, {len(months)} months", file=sys.stderr)
    return data


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python process_excel.py <path-to-excel-file>", file=sys.stderr)
        sys.exit(1)

    excel_path = sys.argv[1]
    if not os.path.exists(excel_path):
        print(f"File not found: {excel_path}", file=sys.stderr)
        sys.exit(1)

    data = process_excel(excel_path)
    # Output JSON to stdout (for piping into template)
    print(json.dumps(data, ensure_ascii=False))
