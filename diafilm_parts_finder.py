import pandas as pd
import re
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
from rapidfuzz import fuzz
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import multiprocessing as mp
import time
import sys

PART_PATTERNS = [
    (r'[.\s,]?часть\s*(\d+)', 'часть'),
    (r'[.\s,]?часть\s*(первая|первый)', 'часть', 1),
    (r'[.\s,]?часть\s*(вторая|второй)', 'часть', 2),
    (r'[.\s,]?часть\s*(третья|третий)', 'часть', 3),
    (r'[.\s,]?часть\s*(четвертая|четвертый)', 'часть', 4),
    (r'[.\s,]?часть\s*(пятая|пятый)', 'часть', 5),
    (r'[.\s,]?ч\.?\s*(\d+)', 'ч'),
    (r'[.\s,]?выпуск\s*(\d+)', 'выпуск'),
    (r'[.\s,]?вып\.?\s*(\d+)', 'вып'),
    (r'(\d+)-й\s*выпуск', 'выпуск'),
    (r'(\d+)-ой\s*выпуск', 'выпуск'),
    (r'[.\s,]?серия\s*(\d+)', 'серия'),
    (r'[.\s,]?сер\.?\s*(\d+)', 'сер'),
    (r'[.\s,]?том\s*(\d+)', 'том'),
    (r'[.\s,]?книга\s*(\d+)', 'книга'),
    (r'[.\s,]\s*I\s*$', 'римск', 1),
    (r'[.\s,]\s*II\s*$', 'римск', 2),
    (r'[.\s,]\s*III\s*$', 'римск', 3),
    (r'[.\s,]\s*IV\s*$', 'римск', 4),
    (r'[.\s,]\s*V\s*$', 'римск', 5),
    (r'диафильм\s*(\d+)', 'диафильм'),
    (r'диафильм\s+I\b', 'диафильм', 1),
    (r'диафильм\s+II\b', 'диафильм', 2),
    (r'в\s*(\d+)\s*-?х?\s*част', 'всего_частей'),
    (r'в\s*(\d+)\s*ч[\.\s\)]', 'всего_частей'),
    (r'\((\d+)\s*ч\.?\)', 'всего_частей'),
    (r'[,\s](\d+)\s*ч\.?$', 'всего_частей'),
    (r'в\s*двух\s*част', 'всего_частей', 2),
    (r'в\s*трех\s*част', 'всего_частей', 3),
    (r'в\s*трёх\s*част', 'всего_частей', 3),
    (r'в\s*четырех\s*част', 'всего_частей', 4),
    (r'в\s*четырёх\s*част', 'всего_частей', 4),
    (r'\(две\s*част', 'всего_частей', 2),
    (r'\(три\s*част', 'всего_частей', 3),
    (r'диафильм\s*в\s*(\d+)', 'всего_частей'),
]

REMOVE_PATTERNS = [
    r'[.\s,]?часть\s*(?:первая|первый|вторая|второй|третья|третий|четвертая|четвертый|пятая|пятый|\d+)',
    r'[.\s,]?ч\.?\s*\d+',
    r'[.\s,]?выпуск\s*\d+',
    r'[.\s,]?вып\.?\s*\d+',
    r'\d+-[йо][йи]?\s*выпуск',
    r'[.\s,]?серия\s*\d+',
    r'[.\s,]?том\s*\d+',
    r'[.\s,]?книга\s*\d+',
    r'диафильм\s*(?:I{1,3}V?|V?I{0,3}|\d+)',
    r'в\s*\d+[- ]?х?\s*част[яиех]*',
    r'в\s*\d+\s*ч[\.\s\)]?',
    r'\(\d+\s*ч\.?\)',
    r'[,\s]\d+\s*ч\.?$',
    r'в\s*(?:двух|трех|трёх|четырех|четырёх)\s*част[яиех]*',
    r'\((?:две|три|четыре)\s*част[яиех]*\)',
    r'диафильм\s*в\s*\d+[- ]?х?\s*част[яиех]*',
    r'[.\s,]\s*I{1,3}V?\s*$',
    r'[:.\s,]+$',
]


def extract_part_number(title):
    title_lower = title.lower()
    for pattern_tuple in PART_PATTERNS:
        pattern = pattern_tuple[0]
        match = re.search(pattern, title_lower)
        if match:
            if len(pattern_tuple) > 2:
                return pattern_tuple[2], pattern_tuple[1]
            try:
                return int(match.group(1)), pattern_tuple[1]
            except (ValueError, IndexError):
                continue
    return None, None


def clean_title_for_comparison(title):
    title_clean = title
    for pattern in REMOVE_PATTERNS:
        title_clean = re.sub(pattern, '', title_clean, flags=re.IGNORECASE)
    return re.sub(r'\s+', ' ', title_clean).strip().rstrip('.:,')


def process_author_batch(author_data):
    author, items, explicit_threshold, fuzzy_threshold = author_data
    
    series_list = []
    series_ids = set()
    single_part_items = []  
    
    base_title_groups = defaultdict(list)
    items_without_part = []
    
    for item in items:
        if item['part_num'] is not None:
            base_title_groups[item['base_title'].lower()].append(item)
        else:
            items_without_part.append(item)
    
    processed_idxs = set()

    for base_title, group in base_title_groups.items():
        for item in items_without_part:
            if item['idx'] not in processed_idxs:
                if fuzz.ratio(base_title, item['base_title'].lower()) >= explicit_threshold:
                    group.append(item)
                    processed_idxs.add(item['idx'])
        
        unique_parts = {x['part_num'] for x in group if x['part_num']}
        if len(group) > 1:
            group_sorted = sorted(group, key=lambda x: (x['part_num'] or 999, x['title']))
            series_list.append({
                'author': author,
                'base_title': group_sorted[0]['base_title'],
                'items': group_sorted,
                'detection_method': 'explicit'
            })
            for item in group_sorted:
                series_ids.add(item['id'])
                processed_idxs.add(item['idx'])
        elif len(group) == 1:
            single_part_items.append({
                'author': author,
                'item': group[0]
            })
            processed_idxs.add(group[0]['idx'])

    remaining = [i for i in items_without_part if i['idx'] not in processed_idxs]
    if len(remaining) > 1:
        used = set()
        for i, item1 in enumerate(remaining):
            if i in used:
                continue
            group = [item1]
            used.add(i)
            for j in range(i + 1, len(remaining)):
                if j not in used and fuzz.ratio(item1['base_title'].lower(), remaining[j]['base_title'].lower()) >= fuzzy_threshold:
                    group.append(remaining[j])
                    used.add(j)
            
            if len(group) > 1:
                has_variation = len(set(item['title'] for item in group)) > 1
                group_sorted = sorted(group, key=lambda x: x['title'])
                series_list.append({
                    'author': author,
                    'base_title': group_sorted[0]['base_title'],
                    'items': group_sorted,
                    'detection_method': 'fuzzy' if has_variation else 'duplicate'
                })
                for item in group_sorted:
                    series_ids.add(item['id'])
    
    return series_list, series_ids, single_part_items


def find_all_series_parallel(df, explicit_threshold=75, fuzzy_threshold=80):
    n_workers = max(1, mp.cpu_count() - 1)
    author_items = defaultdict(list)
    for idx, row in df.iterrows():
        author = str(row['Автор']) if pd.notna(row['Автор']) else ''
        title = str(row['Название']) if pd.notna(row['Название']) else ''
        id_val = str(row['ID']) if pd.notna(row['ID']) else ''
        part_num, part_type = extract_part_number(title)
        author_items[author].append({
            'idx': idx,
            'title': title,
            'base_title': clean_title_for_comparison(title),
            'id': id_val,
            'part_num': part_num,
        })
    
    tasks = [(author, items, explicit_threshold, fuzzy_threshold) for author, items in author_items.items()]
    all_series, all_series_ids = [], set()
    all_single_parts = []

    with ProcessPoolExecutor(max_workers=n_workers) as executor:
        futures = {executor.submit(process_author_batch, task): task[0] for task in tasks}
        for future in as_completed(futures):
            series_list, series_ids, single_parts = future.result()
            all_series.extend(series_list)
            all_series_ids.update(series_ids)
            all_single_parts.extend(single_parts)
    
    for series in all_series:
        for item in series['items']:
            item['row'] = df.iloc[item['idx']]
    
    for sp in all_single_parts:
        sp['item']['row'] = df.iloc[sp['item']['idx']]
    
    return all_series, all_series_ids, all_single_parts


def create_output_excel(df, all_series, series_ids, single_parts, output_path):
    wb = Workbook()
    
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='4472C4')
    fills = {'explicit': PatternFill('solid', fgColor='E2EFDA'),
             'fuzzy': PatternFill('solid', fgColor='FFF2CC'),
             'duplicate': PatternFill('solid', fgColor='FCE4D6')}

    ws1 = wb.active
    ws1.title = "Экземпляры с частями"
    if all_series:
        series_data = []
        for s in all_series:
            for i in s['items']:
                series_data.append({
                    'sort_key': (str(s['author'] or ''), str(s['base_title'] or ''), str(i['title'] or '')),
                    'idx': i['idx'],
                    'method': s['detection_method']
                })
        series_data.sort(key=lambda x: x['sort_key'])
        
        series_df = df.iloc[[x['idx'] for x in series_data]].copy()
        series_df.insert(0, 'Метод', [x['method'] for x in series_data])
        ws1.append(list(series_df.columns))
        for cell in ws1[1]: cell.font, cell.fill = header_font, header_fill
        for row in series_df.itertuples(index=False):
            ws1.append(list(row))

    ws2 = wb.create_sheet("Список частей по сериям")
    max_parts = max((len(s['items']) for s in all_series), default=1)
    ws2.append(['Автор', 'Название серии', 'Метод'] + [f'Часть {i+1}' for i in range(max_parts)])
    for cell in ws2[1]: cell.font, cell.fill = header_font, header_fill

    for s in sorted(all_series, key=lambda x: ({'explicit':0,'fuzzy':1,'duplicate':2}.get(x['detection_method'],3), x['author'])):
        ws2.append([s['author'], s['base_title'], s['detection_method']] + [i['id'] for i in s['items']])
        for cell in ws2[ws2.max_row]: cell.fill = fills.get(s['detection_method'], fills['explicit'])

    ws3 = wb.create_sheet("Нормализация")
    ws3.append(['ID-diafilm', 'Автор', 'Название', 'Метод', 'previous', 'next'])
    for cell in ws3[1]: cell.font, cell.fill = header_font, header_fill
    for s in all_series:
        for i, item in enumerate(s['items']):
            ws3.append([item['id'], s['author'], item['title'], s['detection_method'], s['items'][i-1]['id'] if i > 0 else '', s['items'][i+1]['id'] if i < len(s['items'])-1 else ''])

    ws4 = wb.create_sheet("Одиночные экземпляры с частями")
    if single_parts:
        single_df = df.iloc[[sp['item']['idx'] for sp in sorted(single_parts, key=lambda x: (str(x['author'] or ''), str(x['item']['title'] or '')))]].copy()
        ws4.append(list(single_df.columns))
        for cell in ws4[1]: cell.font, cell.fill = header_font, header_fill
        for row in single_df.itertuples(index=False):
            ws4.append(list(row))

    ws5 = wb.create_sheet("Экземпляры без частей")
    single_ids = {sp['item']['id'] for sp in single_parts}
    all_with_parts_ids = series_ids | single_ids
    non_series = df[~df['ID'].isin(all_with_parts_ids)].copy()
    non_series['_sort_author'] = non_series['Автор'].fillna('').astype(str)
    non_series['_sort_title'] = non_series['Название'].fillna('').astype(str)
    non_series = non_series.sort_values(['_sort_author', '_sort_title']).drop(columns=['_sort_author', '_sort_title'])
    if len(non_series):
        ws5.append(list(non_series.columns))
        for cell in ws5[1]: cell.font, cell.fill = header_font, header_fill
        for row in non_series.itertuples(index=False):
            ws5.append(list(row))
    
    for ws in [ws1, ws2, ws3, ws4, ws5]:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 30
    
    wb.save(output_path)


def main():
    input_file = sys.argv[1] if len(sys.argv) > 1 else 'input.xlsx'
    output_file = sys.argv[2] if len(sys.argv) > 2 else 'diafilm_parts_result.xlsx'

    start = time.time()
    df = pd.read_excel(input_file)
    print(f"Записей: {len(df)}")

    all_series, series_ids, single_parts = find_all_series_parallel(df)

    counts = {m: sum(1 for s in all_series if s['detection_method'] == m) for m in ['explicit', 'fuzzy', 'duplicate']}
    print(f"Серий: {len(all_series)} (explicit: {counts['explicit']}, fuzzy: {counts['fuzzy']}, duplicate: {counts['duplicate']})")
    print(f"Одиночных с частью: {len(single_parts)}")
    print(f"Без частей: {len(df) - len(series_ids) - len(single_parts)}")

    create_output_excel(df, all_series, series_ids, single_parts, output_file)
    print(f"Готово за {time.time() - start:.1f}с → {output_file}")


if __name__ == '__main__':
    main()
