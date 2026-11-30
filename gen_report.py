#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""gen_report.py — 评测表格 → 交互式网页报告生成器
用法：
  python3 gen_report.py <xlsx路径> [输出html路径] [标题]

配置见 CONFIG / category 定义区，可按需扩展维度（如虚化）与问题类别。
产出：
  1) 可直接打开的单文件 HTML（数据内嵌）
  2) 同名 .json 数据文件（供模板页 ?data= 动态加载）
"""
import sys
import os
import re
import json
import shutil
import zipfile
import datetime
from collections import Counter

# ---------------- 版本管理 ----------------
def backup_version(reason=''):
    """把当前模板与引擎快照到 versions/，保留最近 20 个。返回版本号或 None。"""
    base = os.path.dirname(os.path.abspath(__file__))
    vdir = os.path.join(base, 'versions')
    os.makedirs(vdir, exist_ok=True)
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    vt = os.path.join(vdir, f'tpl_{stamp}.html')
    ve = os.path.join(vdir, f'eng_{stamp}.py')
    tpl = os.path.join(base, 'report_template.html')
    eng = os.path.join(base, 'gen_report.py')
    if not (os.path.exists(tpl) and os.path.exists(eng)):
        return None
    shutil.copy2(tpl, vt)
    shutil.copy2(eng, ve)
    meta = {'version': stamp, 'reason': reason or 'auto', 'files': [vt, ve]}
    with open(os.path.join(vdir, 'history.json'), 'a', encoding='utf-8') as f:
        f.write(json.dumps(meta, ensure_ascii=False) + '\n')
    # 只留最近 20 份快照
    snaps = sorted([x for x in os.listdir(vdir) if x.startswith(('tpl_', 'eng_'))])
    while len([x for x in snaps if x.startswith('tpl_')]) > 20:
        old_t = [x for x in snaps if x.startswith('tpl_')][0]
        old_e = old_t.replace('tpl_', 'eng_')
        os.remove(os.path.join(vdir, old_t))
        os.path.exists(os.path.join(vdir, old_e)) and os.remove(os.path.join(vdir, old_e))
        snaps = sorted([x for x in os.listdir(vdir) if x.startswith(('tpl_', 'eng_'))])
    return stamp


def rollback(version):
    """回滚到指定版本（versions/ 中的时间戳）。"""
    base = os.path.dirname(os.path.abspath(__file__))
    vdir = os.path.join(base, 'versions')
    vt = os.path.join(vdir, f'tpl_{version}.html')
    ve = os.path.join(vdir, f'eng_{version}.py')
    if not (os.path.exists(vt) and os.path.exists(ve)):
        print('版本不存在:', version)
        return False
    backup_version('rollback-before')
    shutil.copy2(vt, os.path.join(base, 'report_template.html'))
    shutil.copy2(ve, os.path.join(base, 'gen_report.py'))
    print('已回滚到', version)
    return True


# ---------------- 配置 ----------------
CONFIG = {
    'hot_threshold': 10,      # 高频场景门槛（无达标问题时回退展示各维度TOP1）
}

THEMES = {
    'blue':   {'primary': '#2563eb', 'grad': 'linear-gradient(135deg,#1e3a8a,#3b82f6 55%,#60a5fa)'},
    'purple': {'primary': '#6d28d9', 'grad': 'linear-gradient(135deg,#4c1d95,#7c3aed 55%,#a78bfa)'},
}

DIMMAP = {'前置': '亮度', '色彩': '色彩', '清晰度': '清晰度', '虚化': '虚化'}

# 每个维度的问题类别（正则）；顺序即展示顺序，count 排序由生成器处理
CATEGORIES = {
    '色彩': [
        ('面部偏粉/偏红/偏紫（合并）', r'粉|红|紫'),
        ('面部偏冷', r'偏冷(?!粉)'),
        ('唇色异常', r'唇'),
        ('没气色', r'没气色'),
        ('面部偏黄', r'偏黄|发黄'),
        ('肤色还原偏浅', r'偏浅|还原'),
        ('偏白/偏绿', r'偏白|偏绿'),
    ],
    '亮度': [
        ('面部偏亮（含偏亮白）', r'偏亮'),
        ('面部偏暗', r'偏暗'),
        ('对比度轻', r'对比度轻'),
        ('对比度重', r'对比度重'),
        ('发蒙/平面感', r'发蒙|平面感|显平|眩'),
        ('立体感不足', r'立体感'),
        ('高光压制差', r'高光压制'),
    ],
    '清晰度': [
        ('伪纹理', r'伪纹理'),
        ('面部真实纹理少', r'真实纹理|纹理瑕疵少|纹理消失|纹理细节不足|纹理细节缺失'),
        ('磨皮（感）重', r'磨皮'),
        ('整体偏糊/抖糊', r'偏糊|抖糊|清晰度差'),
        ('纹理不自然', r'纹理不自然|纹理粗糙|纹理有磨皮感|毛孔不可见'),
        ('发虚', r'发虚'),
        ('五官轮廓模糊', r'轮廓模糊|轮廓发虚'),
        ('毛发纹理不真实/发丝粗硬', r'头发纹理不真实|发丝粗硬|毛发'),
        ('噪点/彩噪', r'噪点|彩噪'),
    ],
    '虚化': [
        ('虚化异常', r'虚|过渡|断层'),
    ],
}

# ---------------- 解析 xlsx ----------------
def read_sheet(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
    def unesc(s):
        for a, b in (('&amp;', '&'), ('&lt;', '<'), ('&gt;', '>'),
                     ('&quot;', '"'), ('&#10;', '\n'), ('&#13;', '\n')):
            s = s.replace(a, b)
        return s
    data = {}
    for m in re.finditer(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', xml, re.S):
        rn, rowxml = int(m.group(1)), m.group(2)
        cells = {}
        for c in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*?>(.*?)</c>', rowxml, re.S):
            ref, inner = c.group(1), c.group(2)
            vm = re.search(r'<v>(.*?)</v>', inner, re.S)
            tm = re.search(r'<t[^>]*>(.*?)</t>', inner, re.S)
            cells[ref] = unesc(vm.group(1) if vm else (tm.group(1) if tm else ''))
        data[rn] = cells
    return data


def guess_note_col(rows):
    """统计 M/N 两列的非空内容，备注特征：含中文问题描述；评分特征：只有 优秀/可接受/不可接受。"""
    def note_score(col):
        sc = 0
        for cells in rows.values():
            v = cells.get(col, '')
            if not v:
                continue
            if v.startswith('http'):
                sc -= 1  # 链接常出现在备注列
            if re.search(r'优秀|可接受|不可接受', v):
                sc -= 5  # 评分词
            if re.search(r'偏|糊|磨皮|纹理|紫|粉|红|冷|亮|暗|蒙|虚', v):
                sc += 2
        return sc
    return 'M' if note_score('M') >= note_score('N') else 'N'


def col_letter(idx):
    s = ''
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def read_csv(path):
    import csv
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    data = {}
    for i, row in enumerate(rows, start=1):
        cells = {}
        for j, val in enumerate(row):
            cells[col_letter(j)] = (val or '').strip()
        data[i] = cells
    return data


def load_data(path):
    if str(path).lower().endswith('.csv'):
        return read_csv(path)
    return read_sheet(path)


# ---------------- 按表头名定位关键列 ----------------
def find_cols(data):
    """用第 1 行的中文表头定位关键列。返回 dict：
       score / notes(备注列列表,可能多个) / priority / dim_a / dim_h / scene_seq / scene_cat / mode
       评价组评分可能出现多次（两个评价组），备注同理。"""
    header = data.get(1, {})
    cols = {'notes': [], 'extra_scores': []}
    for col, name in header.items():
        n = (name or '').strip()
        if not n:
            continue
        if n == '评价组评分':
            cols['score'] = col
        elif n == '评价组备注':
            cols['notes'].append(col)      # 可能有两个评价组备注列
        elif n == '优先级':
            cols['priority'] = col
        elif n == '类别':
            cols['dim_a'] = col
        elif n == '评价维度':
            cols['dim_h'] = col
        elif n == '序号-场景编号':
            cols['scene_seq'] = col
        elif n == '场景分类':
            cols['scene_cat'] = col
        elif n == '拍摄模式':
            cols['mode'] = col
        # 第二个评价组的评分列（如"评价组2评分"），也记录下来
        elif re.search(r'评价组.{0,3}评分', n):
            cols['extra_scores'].append((col, n))
        # 其它备注类列（"评价组2备注"等）
        elif re.search(r'评价组.{0,3}备注', n):
            cols['notes'].append(col)
    # 兜底：表头缺失时回落到固定字母
    cols.setdefault('score', 'J')
    if not cols['notes']:
        cols['notes'] = ['N']
    cols.setdefault('priority', 'O')
    cols.setdefault('dim_a', 'A')
    cols.setdefault('dim_h', 'H')
    cols.setdefault('scene_seq', 'D')
    cols.setdefault('scene_cat', 'C')
    cols.setdefault('mode', 'B')
    return cols


def guess_note_col(rows):
    """备用探测：按内容特征判断 M/N 哪列更像备注列。"""
    def note_score(col):
        sc = 0
        for cells in rows.values():
            v = cells.get(col, '')
            if not v:
                continue
            if v.startswith('http'):
                sc -= 1
            if re.search(r'优秀|可接受|不可接受', v):
                sc -= 5
            if re.search(r'偏|糊|磨皮|纹理|紫|粉|红|冷|亮|暗|蒙|虚', v):
                sc += 2
        return sc
    return 'M' if note_score('M') >= note_score('N') else 'N'


def build(path, out_html, title, report_id, theme, src_name=None):
    data = load_data(path)
    return build_from_data(data, out_html, title, report_id, theme, src_name or str(path))


def note_likeness(cells, col):
    """内容像不像备注列：中文问题描述加分，评分词/链接/纯人名减分。"""
    sc = 0
    for rn, c in cells.items():
        if rn == 1:
            continue
        v = c.get(col, '')
        if not v:
            continue
        if v.startswith('http'):
            sc -= 1
        if re.search(r'优秀|可接受|不可接受', v):
            sc -= 5
        if re.search(r'偏|糊|磨皮|纹理|紫|粉|红|冷|亮|暗|蒙|虚|唇|气色|对比度|立体感|伪', v):
            sc += 2
    return sc


def build_from_data(data, out_html, title, report_id, theme, src='(data)'):
    if isinstance(theme, str):
        theme = THEMES.get(theme, THEMES['blue'])
    cols = find_cols(data)
    score_col, pri_col = cols['score'], cols['priority']
    note_cols = list(cols['notes'])
    multi_group = len(note_cols) > 1
    # 内容校验：表头指定的备注列若几乎没有备注内容，而相邻 M/N 列内容更像备注，
    # 则说明导出工具表头与内容错位（2D 表即如此：表头 N=评价组备注，实际内容在 M）
    for nc in list(note_cols):
        if note_likeness(data, nc) <= 0:
            cand = 'M' if nc == 'N' else 'N'
            if note_likeness(data, cand) > 0 and cand not in note_cols:
                note_cols[note_cols.index(nc)] = cand
    if len(note_cols) > 1 and all(note_likeness(data, nc) <= 0 for nc in note_cols):
        note_cols = [guess_note_col(data)]
        multi_group = False

    URL = re.compile(r'https?://\S+')
    NAME = re.compile(r'^[a-zA-Z]{1,3}\d{3,}\s+\S+$')
    JUNK = re.compile(r'^\{.*\}$')

    def clean_note(s):
        s = s or ''
        if s.startswith('{'):  # JSON 原始串先提取 text
            m = re.search(r'"text"\s*:\s*"([^"]+)"', s)
            s = m.group(1) if m else ''
        s = URL.sub('', s).strip().strip('；;，, ')
        return s

    dims = {}
    cur = {'seq': '', 'scene': '', 'mode': ''}
    reviewer_in_score = 0

    for rn in sorted(data):
        if rn == 1:
            continue
        cells = data[rn]
        a = cells.get(cols['dim_a'], '')
        # 场景信息在"前置"主行上，forward-fill
        for key, col in (('seq', cols['scene_seq']), ('scene', cols['scene_cat']), ('mode', cols['mode'])):
            if cells.get(col):
                cur[key] = cells[col]
        dim = DIMMAP.get(a)
        if not dim:
            if a == '前置':   # 亮度行 A 列是"前置"，H 列是"亮度"
                dim = '亮度'
            else:
                continue
        d = dims.setdefault(dim, {'total': 0, 'scores': Counter(),
                                  'cats': {}, 'notes': Counter(), 'bad_blank': 0})
        d['total'] += 1
        sc = cells.get(score_col, '')
        if sc:
            if re.match(r'^[a-zA-Z]{1,3}\d{3,}', sc):  # 工号误填
                reviewer_in_score += 1
                sc = ''
        d['scores'][sc or '未填'] += 1
        # 合并所有评价组的备注（同一维度行上可能有两列备注）
        notes = [clean_note(cells.get(c, '')) for c in note_cols]
        notes = [n for n in notes if n and not NAME.match(n)]
        if sc == '不可接受' and not notes:
            d['bad_blank'] += 1
        pri_v = cells.get(pri_col, '') or ''
        stars = pri_v.count('★')
        if not stars and pri_v.startswith('{'):
            m = re.search(r'"priority"\s*:\s*(\d)', pri_v)
            stars = int(m.group(1)) if m and 1 <= int(m.group(1)) <= 5 else 0
        if not notes:
            continue
        note = ' ｜ '.join(dict.fromkeys(notes))  # 去重合并（不同评价组相同备注只算一次展示）
        multi = len(notes) > 1
        d['notes'][note] += 1
        for cat, pat in CATEGORIES.get(dim, []):
            if re.search(pat, note):
                st = d['cats'].setdefault(cat, {'count': 0, 'bad': 0, 'star': 0, 'starLv': {},
                                                'scenes': [], 'badScenes': [], 'starScenes': []})
                st['count'] += 1
                if sc == '不可接受':
                    st['bad'] += 1
                    if cur['seq'] not in st['badScenes']:
                        st['badScenes'].append(cur['seq'])
                if stars:
                    st['star'] += 1
                    st['starLv'][stars] = st['starLv'].get(stars, 0) + 1
                    # starScenes 记 [场景, 星数]，便于前端按星级排序
                    if not any(s[0] == cur['seq'] for s in st['starScenes']):
                        st['starScenes'].append([cur['seq'], stars])
                if cur['seq'] not in st['scenes']:
                    st['scenes'].append(cur['seq'])

    # 汇总
    mode_counter = Counter()
    scene_counter = Counter()
    for rn in sorted(data):
        if rn == 1:
            continue
        cells = data[rn]
        if cells.get(cols['mode']):
            mode_counter[cells[cols['mode']]] += 1
        if cells.get(cols['scene_cat']):
            scene_counter[cells[cols['scene_cat']]] += 1
    total_samples = sum(mode_counter.values())

    dims_out = []
    for name in ['色彩', '亮度', '清晰度', '虚化']:
        if name not in dims:
            continue
        d = dims[name]
        cats = sorted(d['cats'].items(), key=lambda x: -x[1]['count'])
        issues = [{
            'name': cat,
            'sub': sub or '',
            'count': st['count'], 'bad': st['bad'], 'star': st['star'],
            'starLv': {str(k): v for k, v in sorted(st['starLv'].items(), reverse=True)},
            'starTxt': '、'.join(f'{"★"*int(k)}×{v}' for k, v in sorted(st['starLv'].items(), reverse=True)),
            'scenes': st['scenes'], 'badScenes': st['badScenes'], 'starScenes': st['starScenes'],
        } for cat, st in cats for sub in ['']]
        # 每类给个副标题：频次说明
        for iss in issues:
            n = iss['count']
            iss['sub'] = f'提及 {n} 次' + (f" · 涉及 {len(iss['scenes'])} 个场景" if iss['scenes'] else '')
        dims_out.append({
            'name': name,
            'total': d['total'],
            'scores': dict(d['scores']),
            'issues': issues,
            'note': f"有效备注 {sum(d['notes'].values())} 条；不可接受但无备注 {d['bad_blank']} 条。",
        })

    # KPI：每维度 top1
    kpis = [
        {'num': total_samples, 'lbl': '评测样张总数', 'cls': 'blue'},
        {'num': sum(d['total'] for d in dims.values()), 'lbl': '评价记录条数', 'cls': ''},
        {'num': sum((d['scores'].get('不可接受') or 0) for d in dims.values()),
         'lbl': '不可接受总数', 'cls': 'red'},
    ]
    kpi_cls = {'色彩': 'pink', '亮度': 'orange', '清晰度': 'blue', '虚化': 'teal'}
    for name, d in dims.items():
        if d['cats']:
            top_cat = max(d['cats'].values(), key=lambda x: x['count'])
            top_name = [k for k, v in d['cats'].items() if v is top_cat][0]
            kpis.append({'num': top_cat['count'], 'lbl': f"{name} TOP1：{top_name[:14]}", 'cls': kpi_cls.get(name, '')})

    meta = [f'📷 拍摄模式：' + ' / '.join(f'{k} {v} 张' for k, v in mode_counter.items())]
    meta.append('👥 场景：' + ' / '.join(f'{k} {v}' for k, v in scene_counter.most_common(4)))
    meta.append(f'📊 {len(dims)} 维度 × {total_samples} 样张（备注列：{"、".join(note_cols)}，'
                + ('含多个评价组备注' if multi_group else '单个评价组') + '）')
    payload_meta_samples = total_samples

    quality = []
    if reviewer_in_score:
        quality.append(['评分列误填为评价人工号', f'{score_col} 列', f'{reviewer_in_score} 格', '评分缺失'])
    # 备注列里的链接：若几乎全部出现在"前置"主行上，则是导出工具的照片链接占位（非数据质量问题）
    n_link = 0
    n_link_main = 0
    for cells in data.values():
        for c in note_cols:
            v = cells.get(c, '')
            if v.startswith('http'):
                n_link += 1
                if cells.get(cols['dim_a']) == '前置':
                    n_link_main += 1
    if n_link and n_link_main < n_link:  # 有链接且不完全在主行 → 真正的误填
        quality.append(['备注列误填为工具链接', '、'.join(note_cols) + ' 列', f'{n_link - n_link_main} 格', '问题归因缺失'])
    n_link_o = 0
    n_link_o_main = 0
    for cells in data.values():
        v = cells.get(pri_col, '')
        if v.startswith('http'):
            n_link_o += 1
            if cells.get(cols['dim_a']) == '前置':
                n_link_o_main += 1
    if n_link_o and n_link_o_main < n_link_o:
        quality.append(['优先级列误填为工具链接', f'{pri_col} 列', f'{n_link_o - n_link_o_main} 格', '优先级统计缺失'])
    bad_blank = sum(d['bad_blank'] for d in dims.values())
    if bad_blank:
        quality.append(['评"不可接受"但备注为空', '—', f'{bad_blank} 条', '无法归因'])
    for name in ['虚化', '色彩', '亮度', '清晰度']:
        if name in dims and dims[name]['total'] > 0 and not any(
                dims[name]['scores'].get(k) for k in ('优秀', '可接受', '不可接受')):
            quality.append([f'{name}维度整列无评分', '—', f"{dims[name]['total']} 条", '维度缺失'])

    top_overall = ''
    flat = [(name, cat, st) for name, d in dims.items() for cat, st in d['cats'].items()]
    flat.sort(key=lambda x: -x[2]['count'])
    if flat:
        name, cat, st = flat[0]
        top_overall = (f'规律小结：本期最突出问题是【{name} · {cat}】共 {st["count"]} 次'
                       f'（其中不可接受 {st["bad"]} 次）；'
                       '点击问题条目右侧的数字或标签可展开对应场景明细，高频场景页支持一键复制去重名单。')

    payload = {
        'title': title,
        'reportId': report_id,
        'date': datetime.date.today().strftime('%Y-%m-%d'),
        'theme': theme,
        'scoreCol': score_col,
        'meta': meta,
        'kpis': kpis,
        'hotThreshold': CONFIG['hot_threshold'],
        'dims': dims_out,
        'overviewNote': f'备注列：{"、".join(note_cols)}（按表头"评价组备注"识别）'
                        + ('；两评价组备注已分开统计' if multi_group else '')
                        + f'；高频场景阈值 ≥{CONFIG["hot_threshold"]} 次。',
        'conclusion': top_overall,
        'quality': quality,
        'metaSamples': payload_meta_samples,
        'footer': f'数据来源：{src.split("/")[-1]} · {score_col}列评分 / {"、".join(note_cols)}列备注 / {pri_col}列优先级 · 静态单文件报告，可离线分享',
    }

    # 写 JSON
    out_json = re.sub(r'\.html$', '.json', out_html)
    with open(out_json, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    # 内嵌生成 HTML
    tpl_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'report_template.html')
    with open(tpl_path, encoding='utf-8') as f:
        tpl = f.read()
    blob = 'window.REPORT_DATA=' + json.dumps(payload, ensure_ascii=False) + ';'
    html = tpl.replace('/*__INJECT_DATA__*/', blob)
    with open(out_html, 'w', encoding='utf-8') as f:
        f.write(html)

    print(f'OK  html: {out_html}')
    print(f'     json: {out_json}')
    print(f'     dims: {[d["name"] for d in dims_out]}, samples: {total_samples}')
    for d in dims_out:
        print(f'     {d["name"]}: ' + ', '.join(f"{i['name']}×{i['count']}" for i in d['issues'][:5]))
    return payload


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    if sys.argv[1] == 'versions':
        vdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'versions')
        if os.path.exists(os.path.join(vdir, 'history.json')):
            lines = open(os.path.join(vdir, 'history.json'), encoding='utf-8').read().strip().split('\n')
            print('最近版本（新→旧）:')
            for ln in lines[-20:][::-1]:
                m = json.loads(ln)
                print(' ', m['version'], '-', m['reason'])
        else:
            print('暂无版本记录')
        sys.exit(0)
    if sys.argv[1] == 'rollback' and len(sys.argv) > 2:
        rollback(sys.argv[2])
        sys.exit(0)
    xlsx = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else '/home/ubuntu/Desktop/report_out.html'
    title = sys.argv[3] if len(sys.argv) > 3 else '评测报告'
    rid = sys.argv[4] if len(sys.argv) > 4 else ''
    theme = sys.argv[5] if len(sys.argv) > 5 else 'blue'
    build(xlsx, out, title, rid, theme)
