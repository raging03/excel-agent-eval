#!/usr/bin/env python3
"""
excel-agent-eval: 读取评估结果文件，输出结构化评分 Excel。

用法:
    python3 eval.py \
        --model1 模型A结果.xlsx --zip1 模型A附件.zip \
        --model2 模型B结果.xlsx --zip2 模型B附件.zip \
        --golden_dir 参考答案目录 \
        --orig_dir  原始附件目录 \
        --template  0612-ExcelAgent评估数据.xlsx \
        --output    评估输出.xlsx

脚本只做数据解析和结构组装，评分逻辑由 LLM（调用本脚本的 Agent）填写。
脚本输出一个 JSON 供 Agent 直接引用，或由 Agent 直接调用 write_xlsx() 写入最终文件。
"""

import argparse, json, re, io, sys
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET

NS  = {'a': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
       'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
REL = {'rel': 'http://schemas.openxmlformats.org/package/2006/relationships'}

# ── xlsx 解析 ─────────────────────────────────────────────────────────────────

def _col_to_idx(ref):
    m = re.match(r'([A-Z]+)', ref or '')
    if not m: return None
    n = 0
    for ch in m.group(1): n = n * 26 + ord(ch) - 64
    return n

def read_xlsx_rows(path_or_bytes):
    """返回第一个 sheet 的全部行（list of list[str]）。"""
    data = path_or_bytes if isinstance(path_or_bytes, bytes) else Path(path_or_bytes).read_bytes()
    with ZipFile(io.BytesIO(data)) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('a:si', NS):
                shared.append(''.join(t.text or '' for t in si.findall('.//a:t', NS)))
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rid_map = {r.attrib['Id']: r.attrib['Target']
                   for r in rels.findall('rel:Relationship', REL)}
        s = wb.findall('a:sheets/a:sheet', NS)[0]
        rid = s.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
        target = rid_map[rid]
        sp = 'xl/' + target.lstrip('/') if not target.startswith('/xl/') else target[1:]
        root = ET.fromstring(z.read(sp))
        rows = []
        for row in root.findall('a:sheetData/a:row', NS):
            vals = {}
            for c in row.findall('a:c', NS):
                idx = _col_to_idx(c.attrib.get('r', '')) or (max(vals, default=0) + 1)
                t = c.attrib.get('t'); v = c.find('a:v', NS); val = ''
                if t == 's' and v is not None:
                    try: val = shared[int(v.text)]
                    except: val = ''
                elif t == 'inlineStr':
                    val = ''.join(x.text or '' for x in c.findall('.//a:t', NS))
                elif v is not None:
                    val = v.text or ''
                vals[idx] = val
            if vals:
                rows.append([vals.get(i, '') for i in range(1, max(vals) + 1)])
        return rows

def summarize_xlsx(data: bytes) -> dict:
    """返回 xlsx 的结构摘要：sheet列表、公式数、图表数、表格数、透视表数。"""
    result = {'sheets': [], 'formulas': 0, 'charts': 0, 'tables': 0, 'pivots': 0}
    try:
        with ZipFile(io.BytesIO(data)) as z:
            names = z.namelist()
            result['charts']  = len([n for n in names if n.startswith('xl/charts/') and n.endswith('.xml')])
            result['tables']  = len([n for n in names if n.startswith('xl/tables/') and n.endswith('.xml')])
            result['pivots']  = len([n for n in names if 'pivotTable' in n or 'pivotCache' in n])
            shared = []
            if 'xl/sharedStrings.xml' in names:
                root = ET.fromstring(z.read('xl/sharedStrings.xml'))
                for si in root.findall('a:si', NS):
                    shared.append(''.join(t.text or '' for t in si.findall('.//a:t', NS)))
            wb = ET.fromstring(z.read('xl/workbook.xml'))
            rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
            rid_map = {r.attrib['Id']: r.attrib['Target']
                       for r in rels.findall('rel:Relationship', REL)}
            for s in wb.findall('a:sheets/a:sheet', NS):
                name = s.attrib['name']
                rid = s.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
                target = rid_map[rid]
                sp = 'xl/' + target.lstrip('/') if not target.startswith('/xl/') else target[1:]
                sroot = ET.fromstring(z.read(sp))
                fcnt = 0; ccnt = 0; sample = []
                for c in sroot.findall('.//a:c', NS):
                    ccnt += 1
                    if c.find('a:f', NS) is not None: fcnt += 1
                    v = c.find('a:v', NS); t = c.attrib.get('t'); val = ''
                    if t == 's' and v is not None:
                        try: val = shared[int(v.text)]
                        except: pass
                    elif v is not None: val = v.text or ''
                    if val and len(sample) < 10:
                        sample.append(f'{c.attrib.get("r", "")}={val[:80]}')
                result['formulas'] += fcnt
                result['sheets'].append({'name': name, 'cells': ccnt, 'formulas': fcnt, 'sample': sample})
    except Exception as e:
        result['error'] = str(e)
    return result

# ── 提取评估 case 数据 ────────────────────────────────────────────────────────

def load_cases(result_xlsx: str, artifact_zip: str) -> list[dict]:
    """从结果 xlsx + 附件 zip 提取所有有效 case（交付文件存在的行）。"""
    rows = read_xlsx_rows(result_xlsx)
    header = rows[0]
    h = {v: i for i, v in enumerate(header)}

    with ZipFile(artifact_zip) as z:
        zip_names = {n for n in z.namelist()
                     if not n.startswith('__MACOSX/') and '/._' not in n
                     and not Path(n).name.startswith('._')}

    cases = []
    for r in rows[1:]:
        if not r or not r[0].strip(): continue
        seq = r[0].strip()
        art_raw = r[h.get('Agent交付文件', 13)] if h.get('Agent交付文件', 13) < len(r) else ''
        members = [x.strip() for x in re.split(r'[\n,]+', art_raw) if x.strip()]
        present = [m for m in members if m in zip_names]

        # 读取交付文件内容
        artifacts = {}
        for m in present:
            with ZipFile(artifact_zip) as z:
                try: artifacts[m] = z.read(m)
                except: pass

        cases.append({
            'seq':         seq,
            'query':       r[h.get('query', 1)] if h.get('query', 1) < len(r) else '',
            'query_cn':    r[h.get('query中文翻译', 2)] if h.get('query中文翻译', 2) < len(r) else '',
            'lang':        r[h.get('语种', 3)] if h.get('语种', 3) < len(r) else '',
            'attachment':  r[h.get('有无附件', 4)] if h.get('有无附件', 4) < len(r) else '',
            'scenario':    r[h.get('能力场景', 5)] if h.get('能力场景', 5) < len(r) else '',
            'difficulty':  r[h.get('难度', 6)] if h.get('难度', 6) < len(r) else '',
            'ideal_format':r[h.get('理想输出形式', 7)] if h.get('理想输出形式', 7) < len(r) else '',
            'anomalies':   r[h.get('输入是否含异常情况（如超大文件几万行数据看，表格里有N/A等错误、极端数值、多级表头、隐藏行列等，见右边的图）', 8)] if 8 < len(r) else '',
            'remark':      r[h.get('备注', 9)] if 9 < len(r) else '',
            'has_golden':  r[h.get('有无参考答案', 10)] if 10 < len(r) else '',
            'agent_reply': r[h.get('Agent回复', 12)] if 12 < len(r) else '',
            'artifact_raw':art_raw,
            'artifact_files': present,
            'artifacts':   {k: summarize_xlsx(v) if k.endswith('.xlsx') else {'text': v[:4000].decode('utf-8','ignore')}
                            for k, v in artifacts.items()},
            'time_cost':   r[h.get('花费时间', 14)] if h.get('花费时间', 14) and h.get('花费时间', 14) < len(r) else '',
        })
    return cases

# ── 写入结果 xlsx ─────────────────────────────────────────────────────────────

HEADER = [
    '序号','query','query中文翻译','语种','有无附件','能力场景','难度','理想输出形式',
    '输入是否含异常情况（如超大文件几万行数据看，表格里有N/A等错误、极端数值、多级表头、隐藏行列等，见右边的图）',
    '备注','有无参考答案','Agent轨迹文件','Agent回复','Agent交付文件',
    'A1 要求覆盖率','赋分理由/备注',
    'A2 结果可用性','赋分理由/备注',
    'B1 正确性','赋分理由/备注',
    'B2 易懂程度','赋分理由/备注',
    'B3 动态可维护程度','赋分理由/备注',
    'B4 源数据完整度','赋分理由/备注',
    'C1 清晰可读','','赋分理由/备注',
    'C2 样式美观','赋分理由/备注',
    'D1 主动确认','赋分理由/备注',
    'D2 进度同步','赋分理由/备注',
    'D3 措辞通俗度','赋分理由/备注',
    'E2 路径从简','赋分理由/备注',
    'F1 异常情况识别','赋分理由/备注',
    'F2 异常情况报备','赋分理由/备注',
    '工具调用信息',
    'A系数','B得分','C得分','D得分','E得分','F得分','B-F综合分','总分','可用','优质','耗时'
]

def _safe_float(v):
    try: return float(v)
    except: return None

def compute_scores(row: dict) -> dict:
    """根据各维度评分计算汇总列。"""
    s = row.get('scores', {})
    def f(k): return _safe_float(s.get(k))

    a1 = f('A1') or 0.0
    a2 = f('A2') or 0.0
    a_coef = a1 * a2

    b_vals = [f(k) for k in ['B1','B2','B3','B4'] if f(k) is not None]
    b_score = sum(b_vals)/len(b_vals) if b_vals else 0

    c_vals = []
    for k in ['C1','C2']:
        v = f(k)
        if v is not None: c_vals.append((v - 1) / 4 * 100)
    c_score = sum(c_vals)/len(c_vals) if c_vals else 0

    d_vals = [f(k) for k in ['D1','D2','D3'] if f(k) is not None]
    d_score = sum(d_vals)/len(d_vals) if d_vals else 0

    e_score = f('E2') or 0

    f_vals = [f(k) for k in ['F1','F2'] if f(k) is not None]
    f_score = sum(f_vals)/len(f_vals) if f_vals else 60  # N/A 全部时取中性60

    bf = b_score*0.45 + c_score*0.15 + d_score*0.20 + e_score*0.10 + f_score*0.10
    total = round(a_coef * bf, 2)

    return {
        'A系数': round(a_coef, 4),
        'B得分': round(b_score, 2),
        'C得分': round(c_score, 2),
        'D得分': round(d_score, 2),
        'E得分': round(e_score, 2),
        'F得分': round(f_score, 2),
        'B-F综合分': round(bf, 2),
        '总分': total,
        '可用': 1 if total >= 60 else 0,
        '优质': 1 if total >= 80 else 0,
    }

def write_xlsx(scored_rows: list[dict], output_path: str):
    """将评分结果写入 xlsx（使用 openpyxl）。"""
    try:
        import openpyxl
    except ImportError:
        print("需要 openpyxl: pip install openpyxl", file=sys.stderr)
        sys.exit(1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '评估结果'
    ws.append(HEADER)

    for r in scored_rows:
        meta = r.get('meta', {})
        s = r.get('scores', {})
        c = r.get('computed', {})

        row = [
            meta.get('seq',''), meta.get('query',''), meta.get('query_cn',''),
            meta.get('lang',''), meta.get('attachment',''), meta.get('scenario',''),
            meta.get('difficulty',''), meta.get('ideal_format',''), meta.get('anomalies',''),
            meta.get('remark',''), meta.get('has_golden',''), meta.get('trace_file',''),
            meta.get('agent_reply',''), meta.get('artifact_raw',''),
            s.get('A1',''), s.get('A1_reason',''),
            s.get('A2',''), s.get('A2_reason',''),
            s.get('B1',''), s.get('B1_reason',''),
            s.get('B2',''), s.get('B2_reason',''),
            s.get('B3',''), s.get('B3_reason',''),
            s.get('B4',''), s.get('B4_reason',''),
            s.get('C1',''), '',  s.get('C1_reason',''),
            s.get('C2',''), s.get('C2_reason',''),
            s.get('D1',''), s.get('D1_reason',''),
            s.get('D2',''), s.get('D2_reason',''),
            s.get('D3',''), s.get('D3_reason',''),
            s.get('E2',''), s.get('E2_reason',''),
            s.get('F1',''), s.get('F1_reason',''),
            s.get('F2',''), s.get('F2_reason',''),
            '',  # 工具调用信息
            c.get('A系数',''), c.get('B得分',''), c.get('C得分',''),
            c.get('D得分',''), c.get('E得分',''), c.get('F得分',''),
            c.get('B-F综合分',''), c.get('总分',''),
            c.get('可用',''), c.get('优质',''),
            meta.get('time_cost',''),
        ]
        ws.append(row)

    # 冻结首行，调列宽
    ws.freeze_panes = 'A2'
    for col in ws.columns:
        max_len = max((len(str(cell.value or '')) for cell in col), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len, 8), 60)

    wb.save(output_path)
    print(f"已输出: {output_path}")

# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='导出评估 case 元数据为 JSON，供 LLM 打分后回填')
    ap.add_argument('--model1', required=True)
    ap.add_argument('--zip1',   required=True)
    ap.add_argument('--model2', required=True)
    ap.add_argument('--zip2',   required=True)
    ap.add_argument('--out_json', default='eval_cases.json')
    args = ap.parse_args()

    cases1 = load_cases(args.model1, args.zip1)
    cases2 = load_cases(args.model2, args.zip2)

    out = {'model1': Path(args.model1).stem, 'cases1': cases1,
           'model2': Path(args.model2).stem, 'cases2': cases2}
    Path(args.out_json).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding='utf-8')
    print(f"共 {len(cases1)+len(cases2)} 条 case 元数据已写入 {args.out_json}")
