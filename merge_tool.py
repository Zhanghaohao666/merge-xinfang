"""
信访记录合并与重复标注工具
功能：
1. 读取两个 .et/.xls 文件，纵向合并
2. 按姓名分组排序（同名相邻）
3. 同一姓名下，用 TF-IDF + 余弦相似度检测「诉求内容+概况」的重复
4. 匿名记录用「问题属地+内容分类+事项目的」辅助匹配 + 文本相似度
5. 输出两个 Sheet：
   - 标注版：疑似重复行相邻排列，红色底色标注
   - 合并版：重复记录合并为一条，诉求内容/概况取最长，其他不同字段逗号合并
"""

import pandas as pd
import numpy as np
import jieba
import re
import os
from collections import defaultdict
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
from itertools import combinations

# ============ 配置区 ============
FILE1 = r'c:\Users\zhh\Documents\WeChat Files\wxid_7jnit8wlwk2v22\FileStorage\File\2026-04\TEXT2(1).et'
FILE2 = r'c:\Users\zhh\Documents\WeChat Files\wxid_7jnit8wlwk2v22\FileStorage\File\2026-04\TEXT2.et'
OUTPUT = r'c:\Users\zhh\Desktop\合并结果.xlsx'

# 相似度阈值（0~1），越高越严格，建议先用0.5看效果再调整
SIMILARITY_THRESHOLD = 0.5

# 匿名记录额外匹配条件：登记时间相差天数上限
ANONYMOUS_TIME_WINDOW_DAYS = 30

# 诉求内容和概况列名（取字数最长的版本）
TEXT_COLUMNS = ['诉求内容', '概况']
# ================================


def load_data(f1, f2):
    """读取并纵向合并两个文件"""
    df1 = pd.read_excel(f1, engine='xlrd')
    df2 = pd.read_excel(f2, engine='xlrd')
    df1['来源文件'] = os.path.basename(f1)
    df2['来源文件'] = os.path.basename(f2)
    df = pd.concat([df1, df2], ignore_index=True)
    print(f"文件1: {len(df1)} 行, 文件2: {len(df2)} 行, 合并后: {len(df)} 行")
    return df


def preprocess_text(text):
    """中文分词预处理"""
    if pd.isna(text) or str(text).strip() == '':
        return ''
    text = str(text)
    # 去除标点和空白
    text = re.sub(r'[^\u4e00-\u9fff\w]', ' ', text)
    words = jieba.lcut(text)
    # 去停用词（简单版本）
    stopwords = {'的', '了', '在', '是', '我', '有', '和', '就', '不', '人', '都',
                 '一', '一个', '上', '也', '很', '到', '说', '要', '去', '你', '会',
                 '着', '没有', '看', '好', '自己', '这', '他', '她', '它', '们',
                 '那', '被', '从', '把', '其', '对', '与', '等', '该', '已', '为',
                 '及', '但', '并', '所', '之', '而', '于', '以', '可', '将', '中',
                 '反映', '请求', '诉求', '希望', '要求', '问题', '情况', '事项'}
    words = [w for w in words if w.strip() and len(w) > 1 and w not in stopwords]
    return ' '.join(words)


def combine_text_columns(row):
    """合并诉求内容和概况为一个文本"""
    parts = []
    for col in ['诉求内容', '概况']:
        val = row.get(col, '')
        if pd.notna(val) and str(val).strip():
            parts.append(str(val))
    return ' '.join(parts)


def compute_similarity_matrix(texts):
    """用 TF-IDF + 余弦相似度计算文本相似度矩阵"""
    processed = [preprocess_text(t) for t in texts]

    # 如果所有文本都为空，返回零矩阵
    if all(p == '' for p in processed):
        n = len(texts)
        return np.zeros((n, n))

    vectorizer = TfidfVectorizer()
    try:
        tfidf_matrix = vectorizer.fit_transform(processed)
        sim_matrix = cosine_similarity(tfidf_matrix)
    except ValueError:
        # 全是空文本或停用词
        n = len(texts)
        sim_matrix = np.zeros((n, n))

    return sim_matrix


def find_duplicates_in_group(group_df, threshold):
    """在同一姓名分组内找出疑似重复对"""
    if len(group_df) < 2:
        return []

    texts = [combine_text_columns(row) for _, row in group_df.iterrows()]
    indices = group_df.index.tolist()

    # 如果文本全为空，检查其他列是否相似（退化为结构化匹配）
    all_empty = all(t.strip() == '' for t in texts)

    duplicate_pairs = []

    if all_empty:
        # 文本全空时，用结构化字段匹配：事项编号相同 → 重复
        for i, j in combinations(range(len(indices)), 2):
            row_i = group_df.iloc[i]
            row_j = group_df.iloc[j]
            if row_i['事项编号'] == row_j['事项编号']:
                duplicate_pairs.append((indices[i], indices[j]))
    else:
        sim_matrix = compute_similarity_matrix(texts)
        for i, j in combinations(range(len(indices)), 2):
            if sim_matrix[i][j] >= threshold:
                duplicate_pairs.append((indices[i], indices[j]))

    return duplicate_pairs


def find_anonymous_duplicates(anon_df, threshold):
    """匿名记录：用结构化字段 + 文本相似度 + 时间窗口匹配"""
    if len(anon_df) < 2:
        return []

    duplicate_pairs = []
    texts = [combine_text_columns(row) for _, row in anon_df.iterrows()]
    indices = anon_df.index.tolist()

    all_empty = all(t.strip() == '' for t in texts)

    for i, j in combinations(range(len(indices)), 2):
        row_i = anon_df.iloc[i]
        row_j = anon_df.iloc[j]

        # 条件1: 问题属地或内容分类至少一个相同
        structural_match = False
        for col in ['问题属地', '内容分类', '事项目的']:
            vi = str(row_i.get(col, ''))
            vj = str(row_j.get(col, ''))
            if vi and vj and vi == vj:
                structural_match = True
                break

        # 条件1b: 或者事项编号相同
        if row_i['事项编号'] == row_j['事项编号']:
            structural_match = True

        if not structural_match:
            continue

        # 条件2: 时间窗口
        time_ok = True
        if '登记时间' in anon_df.columns:
            t_i = pd.to_datetime(row_i.get('登记时间'), errors='coerce')
            t_j = pd.to_datetime(row_j.get('登记时间'), errors='coerce')
            if pd.notna(t_i) and pd.notna(t_j):
                if abs((t_i - t_j).days) > ANONYMOUS_TIME_WINDOW_DAYS:
                    time_ok = False
        if not time_ok:
            continue

        # 条件3: 文本相似度（如有文本）
        if not all_empty:
            sim = compute_similarity_matrix([texts[i], texts[j]])
            if sim[0][1] < threshold:
                continue

        duplicate_pairs.append((indices[i], indices[j]))

    return duplicate_pairs


def build_dup_groups(all_dup_pairs):
    """用 union-find 把重复对归组，返回 {组根: [行索引列表]}"""
    parent = {}

    def find(x):
        while parent.get(x, x) != x:
            parent[x] = parent.get(parent[x], parent[x])
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[ra] = rb

    dup_rows = set()
    for i, j in all_dup_pairs:
        union(i, j)
        dup_rows.add(i)
        dup_rows.add(j)

    groups = defaultdict(list)
    for idx in dup_rows:
        groups[find(idx)].append(idx)

    return groups, dup_rows, find


def reorder_with_duplicates(df, all_dup_pairs):
    """重排行顺序：按姓名排序，重复对相邻"""
    _groups, dup_rows, find_root = build_dup_groups(all_dup_pairs)

    df['_is_dup'] = df.index.isin(dup_rows)
    df['_dup_group'] = df.index.map(lambda x: find_root(x) if x in dup_rows else -1)

    df_sorted = df.sort_values(by=['姓名', '_dup_group', '来源文件'],
                                ascending=[True, True, True])

    dup_indices_in_sorted = set()
    for i, row in df_sorted.iterrows():
        if row['_is_dup']:
            dup_indices_in_sorted.add(i)

    df_sorted = df_sorted.drop(columns=['_is_dup', '_dup_group'])

    return df_sorted, dup_indices_in_sorted


def merge_duplicate_groups(df, all_dup_pairs):
    """将重复组合并为一条记录，生成合并版 DataFrame"""
    groups, dup_rows, _find = build_dup_groups(all_dup_pairs)

    # 非重复行直接保留
    non_dup_indices = [i for i in df.index if i not in dup_rows]
    result_rows = [df.loc[i] for i in non_dup_indices]

    # 原始列（不含来源文件）
    original_cols = [c for c in df.columns if c != '来源文件']

    # 每组重复记录合并为一条
    for root, member_indices in groups.items():
        member_rows = df.loc[member_indices]
        merged = {}

        for col in original_cols:
            values = member_rows[col].tolist()

            if col in TEXT_COLUMNS:
                # 诉求内容/概况：取字数最长的
                best = ''
                for v in values:
                    s = str(v) if pd.notna(v) else ''
                    if len(s) > len(best):
                        best = s
                merged[col] = best if best else np.nan
            else:
                # 其他列：收集所有不同的非空值
                unique_vals = []
                seen = set()
                for v in values:
                    s = str(v).strip() if pd.notna(v) else ''
                    if s and s != 'nan' and s != 'NaT' and s not in seen:
                        unique_vals.append(s)
                        seen.add(s)
                if len(unique_vals) == 0:
                    merged[col] = np.nan
                elif len(unique_vals) == 1:
                    # 只有一个值，尝试保留原始类型
                    merged[col] = member_rows[col].dropna().iloc[0] if member_rows[col].notna().any() else unique_vals[0]
                else:
                    # 多个不同值，逗号合并
                    merged[col] = ','.join(unique_vals)

        # 来源文件也合并
        src_files = member_rows['来源文件'].dropna().unique().tolist()
        merged['来源文件'] = ','.join(src_files)

        result_rows.append(pd.Series(merged))

    df_merged = pd.DataFrame(result_rows, columns=df.columns)
    df_merged = df_merged.sort_values(by='姓名', ascending=True).reset_index(drop=True)

    return df_merged


def auto_adjust_sheet(ws):
    """自动调整列宽 + 全部左对齐"""
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=False)
    for col_cells in ws.columns:
        max_length = 0
        col_letter = col_cells[0].column_letter
        for cell in col_cells:
            cell.alignment = left_align
            val = str(cell.value) if cell.value is not None else ''
            # 中文字符按2个宽度算
            length = sum(2 if '\u4e00' <= c <= '\u9fff' else 1 for c in val)
            if length > max_length:
                max_length = length
        # 加一点余量，上限60防止太宽
        ws.column_dimensions[col_letter].width = min(max_length + 4, 60)


def save_results(df_tagged, dup_indices, df_merged, output_path):
    """保存为 Excel，两个 Sheet"""
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df_tagged.to_excel(writer, sheet_name='标注版', index=False)
        df_merged.to_excel(writer, sheet_name='合并版', index=False)

    wb = load_workbook(output_path)

    # 标注版：红色标注 + 列宽 + 左对齐
    ws_tag = wb['标注版']
    red_fill = PatternFill(start_color='FFCCCC', end_color='FFCCCC', fill_type='solid')
    sorted_indices = df_tagged.index.tolist()
    for pos, orig_idx in enumerate(sorted_indices):
        if orig_idx in dup_indices:
            excel_row = pos + 2
            for col in range(1, ws_tag.max_column + 1):
                ws_tag.cell(row=excel_row, column=col).fill = red_fill
    auto_adjust_sheet(ws_tag)

    # 合并版：列宽 + 左对齐
    ws_merge = wb['合并版']
    auto_adjust_sheet(ws_merge)

    wb.save(output_path)
    print(f"已保存到: {output_path}")


def main():
    print("=" * 50)
    print("信访记录合并与重复标注工具")
    print("=" * 50)

    # 1. 加载合并
    print("\n[1/5] 读取并合并文件...")
    df = load_data(FILE1, FILE2)

    # 2. 查找重复
    print("\n[2/5] 检测重复记录...")
    all_dup_pairs = []

    # 非匿名记录：按姓名分组
    non_anon = df[~df['姓名'].str.contains('匿名', na=False)]
    anon = df[df['姓名'].str.contains('匿名', na=False)]

    name_groups = non_anon.groupby('姓名')
    for name, group in name_groups:
        pairs = find_duplicates_in_group(group, SIMILARITY_THRESHOLD)
        if pairs:
            all_dup_pairs.extend(pairs)
            print(f"  姓名 [{name}]: 发现 {len(pairs)} 组疑似重复")

    # 匿名记录
    if len(anon) > 0:
        anon_pairs = find_anonymous_duplicates(anon, SIMILARITY_THRESHOLD)
        if anon_pairs:
            all_dup_pairs.extend(anon_pairs)
            print(f"  匿名记录: 发现 {len(anon_pairs)} 组疑似重复")

    dup_row_count = len(set(idx for pair in all_dup_pairs for idx in pair))
    print(f"\n  共发现 {len(all_dup_pairs)} 组疑似重复，涉及 {dup_row_count} 行")

    # 3. 标注版：重排
    print("\n[3/5] 生成标注版（重复对相邻+红色标注）...")
    df_sorted, dup_indices = reorder_with_duplicates(df, all_dup_pairs)

    # 4. 合并版：去重
    print("\n[4/5] 生成合并版（重复记录合并为一条）...")
    df_merged = merge_duplicate_groups(df, all_dup_pairs)

    # 5. 保存
    print("\n[5/5] 保存结果...")
    save_results(df_sorted, dup_indices, df_merged, OUTPUT)

    print(f"\n{'=' * 50}")
    print(f"完成！")
    print(f"  标注版: {len(df_sorted)} 行，其中 {len(dup_indices)} 行标红")
    print(f"  合并版: {len(df_merged)} 行（去重后）")
    print(f"  相似度阈值: {SIMILARITY_THRESHOLD}")
    print(f"  输出文件: {OUTPUT}")
    print(f"{'=' * 50}")


if __name__ == '__main__':
    main()
