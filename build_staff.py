#!/usr/bin/env python3
"""教員用「時間割ナビ（教員）」のデータを作り、合言葉で暗号化して ../jikanwari-navi-staff/data.enc.js に書き出す。

  先生の時間割 … source/jikanwari.xlsx「職員版配布用」＋ source/tokubetsu/*.pdf（特別時間割・教員版）
  教室        … 「教室配当」で同じ表記の授業が使う教室
  予定        … 予定.csv（生徒用と同じ）＋ source/gyouji_MM.pdf（月間行事予定の全部の欄）
  合言葉      … source/staff_password.txt（公開しない）

先に build.py を動かして data.js を最新にしておくこと。
"""
import base64, csv, json, os, re, sys, datetime, pathlib
from collections import Counter
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

from tokubetsu import parse_pdf, src_label
from build import LHR_ROOM, BASE2_FROM, BASE2_DIR
from kakutei import parse_rooms
from invert import parse_label

# 中学校の授業（表記「(中学）」）の教室は、教室配当表の「国語／３－３」のような欄から引く（教科＝先生の教科）。
# 受け持ちのクラスと日ごとの変更は source/chugaku.csv（中学校の時間割から。先生の名前が入るので公開しない）
#   日付＝曜日（月〜金）… ふだんの受け持ち。表記に「中3-3」を足し、教室配当表で同じ教科が2クラスあるときの選び分けにも使う
#   日付＝YYYY-MM-DD … その日だけ。クラス＝なし で中学の授業を消す。教室を書けばその教室
#   高校の別の予定が入っているコマには足さず「要確認」と出す
from build import BLOCKS
import gyouji_pdf

ROOT = pathlib.Path(__file__).parent
OUT = ROOT.parent / 'jikanwari-navi-staff'
FW = str.maketrans('０１２３４５６７８９ＡＢＣＤＥＦＬＨＲ', '0123456789ABCDEFLHR')
# 名前の読みかえ（特別時間割の表記にそろえる）。名前が入るので source/ に置く（公開しない）
_rn = pathlib.Path(__file__).parent / 'source' / 'staff_rename.json'
RENAME = json.loads(_rn.read_text(encoding='utf-8')) if _rn.exists() else {}
ITER = 200_000


def norm(s):
    return re.sub(r'[\s①②③]', '', str(s)).translate(FW)


def filled(ws):
    g = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                g[(c.row, c.column)] = c.value
    for m in ws.merged_cells.ranges:
        v = g.get((m.min_row, m.min_col))
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                g[(r, c)] = v
    return g


def main():
    student = json.loads((ROOT / 'data.js').read_text(encoding='utf-8')[len('window.DATA = '):-2])
    wb = openpyxl.load_workbook(ROOT / 'source' / 'jikanwari.xlsx', data_only=True)

    # ---- 先生の一覧とふだんの時間割
    ws = wb['職員版配布用']
    teachers, base = [], {}
    kyoka = ''
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value:
            kyoka = str(ws.cell(r, 1).value).strip()
        name = ws.cell(r, 5).value
        if not name:
            continue
        name = RENAME.get(str(name).strip(), str(name).strip())
        teachers.append({'name': name, 'kyoka': kyoka,
                         'bunsho': str(ws.cell(r, 2).value or '').strip(),
                         'gakunen': str(ws.cell(r, 3).value or '').strip()})
        base[name] = [str(ws.cell(r, 6 + i).value).strip() if ws.cell(r, 6 + i).value else '' for i in range(35)]

    # ---- 教室配当: その時間にその表記の授業がどの教室か
    wr = wb['教室配当']
    g = filled(wr)
    rooms_list, floor = [], ''
    by_slot = {}       # slot -> {norm表記: [教室]}
    used = {}          # slot -> set(教室)
    for r in range(6, wr.max_row + 1):
        if g.get((r, 1)):
            floor = re.sub(r'\s', '', str(g[(r, 1)]))
        room = re.sub(r'\s', '', str(g.get((r, 2)) or '')).replace('Ｈ', 'H').replace('Ｂ', 'B')
        if not room:
            continue
        rooms_list.append({'room': room, 'floor': floor})
        for i in range(35):
            lab = g.get((r, 3 + i))
            if lab:
                by_slot.setdefault(i, {}).setdefault(norm(lab), []).append(room)
                used.setdefault(i, set()).add(room)
    any_slot = {}
    for i, d in by_slot.items():
        for k, v in d.items():
            any_slot.setdefault(k, Counter())[tuple(sorted(set(v)))] += 1

    def room_of(label, slot=None):
        if not label or '\n' not in label and not re.search(r'[１２３][Ａ-Ｆ]', label):
            return [], False
        k = norm(label)
        if slot is not None and k in by_slot.get(slot, {}):
            return sorted(set(by_slot[slot][k])), False
        if k in any_slot:
            return list(any_slot[k].most_common(1)[0][0]), True
        return [], False

    def from_class(label, slots_of):
        """生徒用データ（クラスごとの教室）から引く。slots_of(クラスid) → そのコマのエントリ"""
        out = []
        subj = norm(label.split('\n')[0]) if label else ''
        for cid, kind, val in parse_label(label):
            e = slots_of(cid)
            if not e:
                continue
            if 'block' in e:
                for o in BLOCKS.get(e['block'], {}).get('options', []):
                    k1, k2 = norm(o['key']), norm(o['name'])
                    if subj and (subj in k2 or k1 in subj or subj in k1):
                        out += [r for _, r in e['rooms'].get(o['name'], [])]
                        break
            else:
                out += [r if r != 'いつもの教室' else cid[:2] + ' HB' for _, r in e['rooms']]
        return sorted(set(out))

    def base_room(name, i):
        lab = base[name][i]
        r, _ = room_of(lab, i)
        return r or from_class(lab, lambda c: student['classes'][c]['slots'][i])

    def lhr_fix(label, rooms):
        m = re.fullmatch(r'LHR([123][A-F])', norm(label))
        return [LHR_ROOM[m.group(1)]] if m and m.group(1) in LHR_ROOM else rooms

    kyoka_of = {t['name']: t['kyoka'] for t in teachers}

    # ---- 中学校の授業（source/chugaku.csv）
    ch_week, ch_date, ch_week_room = {}, {}, {}
    _cf = ROOT / 'source' / 'chugaku.csv'
    if _cf.exists():
        with open(_cf, encoding='utf-8') as f:
            for row in csv.DictReader(f):
                d, n, p, c = row['日付'].strip(), row['先生'].strip(), int(row['時限']), row['クラス'].strip()
                if d in '月火水木金':
                    ch_week[(n, '月火水木金'.index(d), p)] = c.split('-')[-1]
                    if row.get('教室', '').strip():
                        ch_week_room[(n, '月火水木金'.index(d), p)] = row['教室'].strip()
                else:
                    ch_date[(d, n, p)] = (c, row.get('教室', '').strip())

    def chugaku_label(name, label, wd, p):
        c = ch_week.get((name, wd, p))
        return f'(中学）\n中3-{c}' if c and '中学' in (label or '') and '\n' not in label else label

    def chugaku_fix(name, label, wd, p, rooms, table):
        """table: その時限の {norm表記: [教室]}"""
        if '中学' not in (label or '') or rooms:
            return rooms
        k = kyoka_of.get(name, '')
        hits = {m.group(1): v for lab, v in table.items() if (m := re.fullmatch(re.escape(k) + r'3[－-]([123])', lab))}
        want = ch_week.get((name, wd, p))
        if len(hits) > 1 and want in hits:
            hits = {want: hits[want]}
        out = sorted({r for v in hits.values() for r in v})
        return out or ([ch_week_room[(name, wd, p)]] if (name, wd, p) in ch_week_room else [])

    # ふだんの時間割の中学のコマは中学校の時間割（chugaku.csv の曜日の行）に合わせる（本人 2026-10-19）
    for n in {k[0] for k in ch_week}:
        if n not in base:
            continue
        for i in range(35):
            mine = (n, i // 7, i % 7 + 1) in ch_week
            if mine and not base[n][i]:
                base[n][i] = '(中学）'
            elif mine and '中学' not in base[n][i]:
                print('  要確認: ふだんの時間割で中学のコマが高校の授業と重なる', n, '月火水木金'[i // 7], i % 7 + 1, base[n][i].replace('\n', ' '))
            elif not mine and '中学' in base[n][i]:
                base[n][i] = ''

    base_rooms = {n: [chugaku_fix(n, base[n][i], i // 7, i % 7 + 1, lhr_fix(base[n][i], base_room(n, i)), by_slot.get(i, {})) for i in range(35)] for n in base}
    base = {n: [chugaku_label(n, l, i // 7, i % 7 + 1) for i, l in enumerate(labs)] for n, labs in base.items()}

    # ---- 途中で変わったふだんの時間割（11/24〜。source/base2/ の教員版・教室配当。build.py の base2 と同じ資料）
    b2 = student.get('base2')
    base2 = base_rooms2 = None
    used2 = {}
    if b2 and (BASE2_DIR / '教員版.pdf').exists():
        week = parse_pdf(BASE2_DIR / '教員版.pdf', weekly=True)[0]
        rw = parse_rooms(BASE2_DIR / '教室配当.pdf', weekly=True) if (BASE2_DIR / '教室配当.pdf').exists() else {}
        by_slot2 = {}
        for di, dn in enumerate('月火水木金'):
            for p, lst in rw.get(dn, {}).items():
                for room, lab in lst:
                    by_slot2.setdefault(di * 7 + p - 1, {}).setdefault(norm(lab), []).append(room)
                    used2.setdefault(di * 7 + p - 1, set()).add(room)
        base2 = {n: [''] * 35 for n in base}
        for di, dn in enumerate('月火水木金'):
            for n, cells in week.get(dn, {}).get('teachers', {}).items():
                n = RENAME.get(n, n)
                if n not in base2:
                    print('  要確認: 11/24〜の時間割の名前が一覧にない', n)
                    continue
                for p, lab in cells.items():
                    base2[n][di * 7 + p - 1] = lab
        for n in {k[0] for k in ch_week}:
            if n not in base2:
                continue
            for i in range(35):
                mine = (n, i // 7, i % 7 + 1) in ch_week
                if mine and not base2[n][i]:
                    base2[n][i] = '(中学）'
                elif mine and '中学' not in base2[n][i]:
                    print('  要確認: 11/24〜の時間割で中学のコマが高校の授業と重なる', n, '月火水木金'[i // 7], i % 7 + 1, base2[n][i].replace('\n', ' '))
                elif not mine and '中学' in base2[n][i]:
                    base2[n][i] = ''

        def room2(n, i):
            lab = base2[n][i]
            r = sorted(set(by_slot2.get(i, {}).get(norm(lab), []))) if lab else []
            return r or from_class(lab, lambda c: b2['classes'][c][i])

        base_rooms2 = {n: [chugaku_fix(n, base2[n][i], i // 7, i % 7 + 1, lhr_fix(base2[n][i], room2(n, i)), by_slot2.get(i, {})) for i in range(35)] for n in base2}
        base2 = {n: [chugaku_label(n, l, i // 7, i % 7 + 1) for i, l in enumerate(labs)] for n, labs in base2.items()}

    def base_on(d):
        """その日のふだんの時間割（先生ごとの表記・教室）"""
        return (base2, base_rooms2) if base2 and d >= BASE2_FROM else (base, base_rooms)

    # ---- 特別時間割（教員版）
    special = {}
    names = {t['name'] for t in teachers}
    # 確定版の教室配当: {日付: {時限: {norm表記: [教室]}}}
    fixed = {}
    for f in sorted((ROOT / 'source' / 'kakutei').glob('*教室配当.pdf')):
        for d, per in parse_rooms(f).items():
            for p, lst in per.items():
                for room, lab in lst:
                    fixed.setdefault(d, {}).setdefault(p, {}).setdefault(norm(lab), []).append(room)
    for pdf in sorted((ROOT / 'source' / 'tokubetsu').glob('*.pdf')):
        for date, day in parse_pdf(pdf)[0].items():
            per = {}
            for n, cells in day['teachers'].items():
                n = RENAME.get(n, n)
                if n not in names:
                    print('  要確認: 特別時間割の名前が一覧にない', date, n)
                    continue
                labs = [cells.get(p, '') for p in range(1, day['periods'] + 1)]
                sc = student['special'].get(date, {}).get('classes', {})
                wd = datetime.date.fromisoformat(date).weekday()
                # 同じ曜日・時限のふだんの授業と同じ表記なら、その教室（確か）。ちがえばふだんの教室の目安
                fx = fixed.get(date, {})
                rs = [sorted(set(fx.get(p + 1, {}).get(norm(l), []))) or (room_of(l, wd * 7 + p)[0] if wd < 5 and norm(l) in by_slot.get(wd * 7 + p, {}) else [])
                      or room_of(l)[0] or from_class(l, lambda c, p=p: (sc.get(c) or [None] * 7)[p]) for p, l in enumerate(labs)]
                rs = [chugaku_fix(n, l, wd, p + 1, lhr_fix(l, r), fx.get(p + 1, {}) if fx else by_slot.get(wd * 7 + p, {})) for p, (l, r) in enumerate(zip(labs, rs))]
                labs = [chugaku_label(n, l, wd, p + 1) for p, l in enumerate(labs)]
                per[n] = {'l': labs, 'r': rs}
            special[date] = {'periods': day['periods'], 'note': day['note'], 'fixed': date in fixed, 't': per,
                             'src': src_label(pdf.stem, date in fixed)}

    # 特別時間割の日も、中学の授業は中学校の時間割（chugaku.csv の曜日の行）どおりに置く。
    # 模試などの裏でも中学の授業はあるので、高校の教員版の「(中学）」の有無には頼らない（本人 2026-10-30）
    ch_teachers = {k[0] for k in ch_week}
    for d, day in special.items():
        wd = datetime.date.fromisoformat(d).weekday()
        if wd > 4:
            continue
        fx = fixed.get(d, {})
        for n in ch_teachers:
            if n not in day['t']:
                if n not in names:
                    continue
                day['t'][n] = {'l': [''] * 7, 'r': [[] for _ in range(7)]}
            v = day['t'][n]
            for p in range(1, day['periods'] + 1):
                if (d, n, p) in ch_date:   # 日付の行（その日の変更）は下で入れる
                    continue
                lab, c = v['l'][p - 1], ch_week.get((n, wd, p))
                if not c:
                    if '中学' in lab:
                        v['l'][p - 1], v['r'][p - 1] = '', []
                    continue
                if '中学' in lab:
                    continue
                room = chugaku_fix(n, '(中学）', wd, p, [], fx.get(p, {}) if fx else by_slot.get(wd * 7 + p - 1, {}))
                if lab and not re.fullmatch(r'\([１２３]年\)|[①-⑨]', lab):
                    print('  要確認: 中学の授業が高校の予定と重なる（併記）', d, n, f'{p}限', '中3-' + c, '／', lab.replace('\n', ' '))
                    v['l'][p - 1] = lab.replace('\n', ' ') + '／(中学）\n中3-' + c + '（重なり）'
                    v['r'][p - 1] = sorted(set(v['r'][p - 1]) | set(room))
                else:
                    v['l'][p - 1], v['r'][p - 1] = '(中学）\n中3-' + c, room

    # 中学校の時間割で日ごとに変わったコマ
    #   特別時間割のない日は、ふだんの時間割を写した日を作って置く（定期考査の日も中学の授業はある。本人 2026-11-12）
    kousa_days = set()
    for e in student['events']:
        if e.get('種類') == '時程' and '考査' in e.get('内容', '') and '全員' in (e.get('対象') or '全員'):
            x, end = datetime.date.fromisoformat(e['日付']), datetime.date.fromisoformat(e.get('まで') or e['日付'])
            while x <= end:
                kousa_days.add(x.isoformat()); x += datetime.timedelta(days=1)
    for (d, n, p), (c, room) in sorted(ch_date.items()):
        if d not in special and datetime.date.fromisoformat(d).weekday() < 5:
            wd = datetime.date.fromisoformat(d).weekday()
            _b, _r = base_on(d)
            special[d] = {'periods': 7, 'note': '', 'fixed': True, 'src': 'ふだんの時間割',
                          't': {m: {'l': list(_b[m][wd * 7:wd * 7 + 7]), 'r': list(_r[m][wd * 7:wd * 7 + 7])} for m in _b}}
        day = special.get(d)
        if not day or n not in day['t'] or p > day['periods']:
            print('  要確認: chugaku.csv の行が特別時間割にない', d, n, p)
            continue
        v = day['t'][n]
        if c == 'なし':
            if '中学' in v['l'][p - 1]:
                v['l'][p - 1], v['r'][p - 1] = '', []
            continue
        if v['l'][p - 1] and '中学' not in v['l'][p - 1] and d not in kousa_days:
            # 高校の予定と重なるときは両方を並べて出す（本人 2026-10-19）。考査の日は高校の授業がないので中学で置きかえる
            print('  要確認: 中学の授業が高校の予定と重なる（併記）', d, n, f'{p}限', '中' + c, '／', v['l'][p - 1].replace('\n', ' '))
            v['l'][p - 1] = v['l'][p - 1].replace('\n', ' ') + '／(中学）\n中' + c + '（重なり）'
            if room:
                v['r'][p - 1] = sorted(set(v['r'][p - 1]) | {room})
            continue
        v['l'][p - 1] = '(中学）\n中' + c
        if room:
            v['r'][p - 1] = [room]

    # ---- 3年普通科（3C〜3F）は 11/24〜12/22 が共通テストプレの期間で、ふだんの授業（現代文実践・選択・総合など）はない（本人 2026-11-12）
    #   特別時間割のない日は、ふだんの時間割を写した日を作り、3C〜3F・ア〜テ選択・(進路実践)・総合３年 のコマを空ける
    #   （学年の印「(3年)」「③」は会議などなので残す）
    FW3 = str.maketrans('０１２３４５６７８９ＡＢＣＤＥＦ', '0123456789ABCDEF')
    KATA3 = set('アイウエオカキサシスセソタチツテ')

    def is_3futsu_class(label):
        t = re.sub(r'\s', '', label).translate(FW3)
        if t == '(進路実践)' or '総合3年' in t:
            return True
        m = re.search(r'([ア-ン]+)選択', t)
        if m and set(m.group(1)) & KATA3:
            return True
        return any(set(m.group(1)) & set('CDEF') for m in re.finditer(r'3([A-F]+)', t))

    x, end = datetime.date(2026, 11, 24), datetime.date(2026, 12, 22)
    while x <= end:
        d = x.isoformat()
        if x.weekday() < 5:
            if d not in special:
                wd = x.weekday()
                _b, _r = base_on(d)
                special[d] = {'periods': 7, 'note': '', 'fixed': True, 'src': 'ふだんの時間割',
                              't': {m: {'l': list(_b[m][wd * 7:wd * 7 + 7]), 'r': list(_r[m][wd * 7:wd * 7 + 7])} for m in _b}}
            if special[d].get('src') == 'ふだんの時間割':
                for v in special[d]['t'].values():
                    for i, lab in enumerate(v['l']):
                        if lab and '中学' not in lab and is_3futsu_class(lab):
                            v['l'][i], v['r'][i] = '', []
        x += datetime.timedelta(days=1)

    # ---- 日付つきの教室配当だけが来たとき（特別時間割ではなく、ふだんの時間割の教室だけが変わる日。2026-12-16）
    #   source/haitou_*.json: {days: {日付: {rooms: {時限: [[教室, 表記]]}, move: [{label, from, to}]}}}
    #   move は授業の時限の入れかえ。u はその時限に使う教室（先生の表に出ない分も「教室を探す」で使用中にする）
    for jf in sorted((ROOT / 'source').glob('haitou_*.json')):
        for d, hd in json.loads(jf.read_text(encoding='utf-8'))['days'].items():
            day = special.get(d)
            if not day:
                wd = datetime.date.fromisoformat(d).weekday()
                _b, _r = base_on(d)
                day = special[d] = {'periods': 7, 'note': '', 'fixed': True, 'src': 'ふだんの時間割',
                                    't': {m: {'l': list(_b[m][wd * 7:wd * 7 + 7]), 'r': list(_r[m][wd * 7:wd * 7 + 7])} for m in _b}}
            for v in day['t'].values():
                got = [(mv, v['l'][mv['from'] - 1]) for mv in hd['move'] if norm(v['l'][mv['from'] - 1]) == norm(mv['label'])]
                for mv, _ in got:
                    v['l'][mv['from'] - 1], v['r'][mv['from'] - 1] = '', []
                for mv, lab in got:
                    if v['l'][mv['to'] - 1]:
                        print('  要確認: 入れかえ先に予定がある', d, mv['to'], v['l'][mv['to'] - 1].replace('\n', ' '))
                    v['l'][mv['to'] - 1] = lab
            day['u'] = {}
            for p, lst in hd['rooms'].items():
                tbl = {}
                for room, lab in lst:
                    if not norm(lab).startswith('LHR'):   # LHR の 1C・1D は配当表が入れ違い（lhr_fix のまま）
                        tbl.setdefault(norm(lab), []).append(room)
                    day['u'].setdefault(p, []).extend(['大教室Ａ', '大教室B'] if room == '大教室' else [room])
                for n, v in day['t'].items():
                    lab = v['l'][int(p) - 1]
                    if norm(lab) in tbl:
                        v['r'][int(p) - 1] = sorted(set(tbl[norm(lab)]))
            for n, v in day['t'].items():
                for i, lab in enumerate(v['l']):
                    m = re.search(r'中3-([123])', lab)
                    if m:   # 中学の授業の教室も配当表から（見つからなければ空欄）。併記のコマは高校の教室に足す
                        hit = [r for r, x in hd['rooms'].get(str(i + 1), []) if norm(x) == norm(kyoka_of.get(n, '') + '3-' + m.group(1))]
                        v['r'][i] = sorted(set(hit) | (set(v['r'][i]) if '重なり' in lab else set()))

    # ---- 先生ごとの予定（教科会など）: source/staff_yotei.csv（先生の名前が入るので公開しない。本人 2026-10-29）
    #   列: 日付, 先生（空白区切りで複数）, 時限（2 や 5-7）, 内容, 場所
    #   特別時間割のない日は、ふだんの時間割を写した日を作って置きかえる
    _sf = ROOT / 'source' / 'staff_yotei.csv'
    if _sf.exists():
        with open(_sf, encoding='utf-8') as f:
            for row in csv.DictReader(f):
                # 共テプレの担当（メモが「共テプレ」で始まる行。~/kyotepure-jikanwari/navi.py が入れる）は、
                # 監督表を組み直すための書き出し（STAFF_DUMP）には入れない（自分の担当で「空いていない」にならないように。2026-11-19）
                if os.environ.get('STAFF_DUMP') and (row.get('メモ') or '').startswith('共テプレ'):
                    continue
                d = row['日付'].strip()
                wd = datetime.date.fromisoformat(d).weekday()
                # 時限は 2 や 5-7。「放課後」は7限のあとの欄に出す（模試の監督など。2026-10-30）
                after = row['時限'].strip() == '放課後'
                a, _, b = row['時限'].strip().partition('-')
                ps = [] if after else range(int(a), int(b or a) + 1)
                if d not in special:
                    if wd > 4:
                        print('  要確認: staff_yotei.csv の日が土日', d)
                        continue
                    _b, _r = base_on(d)
                    special[d] = {'periods': 7, 'note': '', 'fixed': True, 'src': 'ふだんの時間割',
                                  't': {n: {'l': _b[n][wd * 7:wd * 7 + 7], 'r': _r[n][wd * 7:wd * 7 + 7]} for n in _b}}
                day = special[d]
                for n in row['先生'].split():
                    n = RENAME.get(n, n)
                    if n not in day['t']:
                        if n not in names:
                            print('  要確認: staff_yotei.csv の先生が一覧にない', d, n)
                            continue
                        # 特別時間割（教員版）に行のない先生は空の行を作る
                        day['t'][n] = {'l': [''] * 7, 'r': [[] for _ in range(7)]}
                    v = day['t'][n]
                    if after:
                        v.setdefault('a', []).append(row['内容'].strip() + (f"（{row['場所'].strip()}）" if row.get('場所', '').strip() else ''))
                    for p in ps:
                        if p > day['periods']:
                            continue
                        if d in kousa_days and p <= 4:   # 定期考査の監督表：考査の時限は授業がないので置きかえる（中学の授業だけ併記）。index.html が k を見る
                            v.setdefault('k', []).append(p)
                        if v['l'][p - 1] and not re.fullmatch(r'\([１２３]年\)|[①-⑨]', v['l'][p - 1]) and not (d in kousa_days and p <= 4 and '中学' not in v['l'][p - 1]):  # 学年の印（(３年)・① など）は置きかえる
                            print('  要確認: 先生ごとの予定が授業と重なる（併記）', d, n, f'{p}限', v['l'][p - 1].replace('\n', ' '))
                            v['l'][p - 1] = v['l'][p - 1].replace('\n', ' ') + '／' + row['内容'].strip() + '（重なり）'
                        else:
                            v['l'][p - 1] = row['内容'].strip()
                        _rm = {row['場所'].strip()} if row.get('場所', '').strip() else set()
                        v['r'][p - 1] = sorted(_rm if d in kousa_days and p <= 4 and '重なり' not in v['l'][p - 1] else set(v['r'][p - 1]) | _rm)

    # ---- 月間行事予定（全部の欄）
    staff_events = {}
    for pdf in sorted((ROOT / 'source').glob('gyouji_*.pdf')):
        m = re.search(r'gyouji_(\d+)', pdf.stem)
        month = int(m.group(1))
        year = 2026 if month >= 4 else 2027
        staff_events.update(gyouji_pdf.parse(pdf, year, month))
    # 月間がまだ出ていない月は、年間行事予定（1〜3月・教員用）の案から（source/nenkan_*.pdf。月間を入れたらそちらが勝つ）
    import nenkan_pdf
    for pdf in sorted((ROOT / 'source').glob('nenkan_*.pdf')):
        for r in nenkan_pdf.parse(pdf):
            if r['d'] in staff_events or f"gyouji_{r['d'][5:7]}" in ' '.join(x.stem for x in (ROOT / 'source').glob('gyouji_*.pdf')):
                continue
            day = [['学校行事', t] for t in r['ev']] + [['諸会議・研修', gyouji_pdf.ABBR.get(a, a)] for a in r['ab']]
            if day:
                staff_events[r['d']] = day

    payload = {
        'year': student['year'], 'updated': datetime.date.today().isoformat(),
        'teachers': teachers, 'base': base, 'baseRooms': base_rooms,
        'used': {str(i): sorted(v) for i, v in used.items()},
        'rooms': rooms_list, 'special': special, 'staffEvents': staff_events,
        'events': student['events'], 'jitei': student['jitei'], 'ready': student.get('ready', []),
    }

    if base2:
        payload['base2'] = {'from': BASE2_FROM, 'base': base2, 'baseRooms': base_rooms2,
                            'used': {str(i): sorted(v) for i, v in used2.items()}}

    # 共テプレの「監督・空き一覧」（~/kyotepure-jikanwari/aki.py）用に、暗号化せずに書き出すだけ（公開しない場所へ）
    if os.environ.get('STAFF_DUMP'):
        pathlib.Path(os.environ['STAFF_DUMP']).write_text(json.dumps(payload, ensure_ascii=False), encoding='utf-8')
        print('書き出し:', os.environ['STAFF_DUMP'])
        return

    pw = (ROOT / 'source' / 'staff_password.txt').read_text(encoding='utf-8').strip()
    salt, iv = os.urandom(16), os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(pw.encode())
    ct = AESGCM(key).encrypt(iv, json.dumps(payload, ensure_ascii=False, separators=(',', ':')).encode(), None)
    b64 = lambda b: base64.b64encode(b).decode()
    OUT.mkdir(exist_ok=True)
    (OUT / 'data.enc.js').write_text('window.ENC = ' + json.dumps({'salt': b64(salt), 'iv': b64(iv), 'iter': ITER, 'ct': b64(ct)}) + ';\n', encoding='utf-8')
    # 更新がすぐ届くよう、読みこむ側の index.html に版の印をつける（キャッシュ対策）
    import hashlib
    v = hashlib.sha1(ct).hexdigest()[:10]
    ih = OUT / 'index.html'
    ih.write_text(re.sub(r'<script src="data\.enc\.js[^"]*">', f'<script src="data.enc.js?v={v}">', ih.read_text(encoding='utf-8')), encoding='utf-8')
    print(f'data.enc.js を書き出しました（先生 {len(teachers)}・特別時間割 {len(special)} 日・月間行事 {len(staff_events)} 日・{len(ct)//1024} KB）')


if __name__ == '__main__':
    main()
