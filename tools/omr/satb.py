"""Turns Audiveris's MusicXML (a part with two staves and numbered voices) into SongPoint's parts: Soprano and Alto from
the top staff, Tenor and Bass from the bottom one (only the printed parts: a single staff gives Soprano, and Alto if it
has two voices), one note at a time, with the words, chord symbols and section names, plus the layout the server needs
(the lines of music and their measures).

Usage: python3 satb.py <audiveris out dir> <result dir>
Writes <result>/score.musicxml and <result>/layout.json, and prints every part's notes per measure (for checking).
"""
import sys, os, glob, json, zipfile, io, copy
import xml.etree.ElementTree as ET

TYPES = [(4.0, 'whole'), (2.0, 'half'), (1.0, 'quarter'), (0.5, 'eighth'), (0.25, '16th'), (0.125, '32nd')]


def load(path):
    if path.endswith('.mxl'):
        z = zipfile.ZipFile(path)
        name = [n for n in z.namelist() if not n.startswith('META-INF') and n.endswith(('.xml', '.musicxml'))][0]
        return ET.fromstring(z.read(name))
    return ET.parse(path).getroot()


def midi(p):
    step = p.findtext('step'); alt = int(float(p.findtext('alter') or 0)); octv = int(p.findtext('octave'))
    return 12 * (octv + 1) + {'C': 0, 'D': 2, 'E': 4, 'F': 5, 'G': 7, 'A': 9, 'B': 11}[step] + alt


def pname(p):
    a = int(float(p.findtext('alter') or 0))
    return p.findtext('step') + {1: '#', -1: 'b', 2: '##', -2: 'bb'}.get(a, '') + p.findtext('octave')


def type_for(q):
    """A rest's look for q quarter notes (dotted if it fits)."""
    for v, t in TYPES:
        if abs(q - v) < 1e-6: return t, 0
        if abs(q - v * 1.5) < 1e-6: return t, 1
    return None, 0


def read_measure(m, divs, staff_of_part):
    """Events in a measure: onset/duration in divisions, staff, voice, the note elements (a chord's notes together)."""
    pos = 0; last = 0; ev = []; extras = []
    for e in m:
        tag = e.tag
        if tag == 'note':
            dur = int(float(e.findtext('duration') or 0))
            if e.find('grace') is not None or e.find('cue') is not None:
                continue
            st = int(e.findtext('staff') or staff_of_part); vo = e.findtext('voice') or '1'
            if e.find('chord') is not None and ev:
                ev[-1]['notes'].append(e)
                continue
            ev.append(dict(on=pos, dur=dur, staff=st, voice=vo, notes=[e], rest=e.find('rest') is not None))
            last = pos; pos += dur
        elif tag == 'backup':
            pos -= int(float(e.findtext('duration') or 0))
        elif tag == 'forward':
            pos += int(float(e.findtext('duration') or 0))
        elif tag in ('harmony', 'direction'):
            extras.append((pos, e))
    return ev, extras


def main(src, dst):
    files = sorted(glob.glob(os.path.join(src, '**', '*.mxl'), recursive=True))
    os.makedirs(dst, exist_ok=True)
    problems = []
    # Audiveris's own complaints (a picture too small, no staves found…)
    for lg in glob.glob(os.path.join(src, '**', '*.log'), recursive=True):
        for line in open(lg, errors='ignore'):
            if 'WARN' in line and any(w in line.lower() for w in ('interline', 'no staff', 'no system', 'too low', 'resolution', 'not a music')):
                msg = line.split('|', 1)[-1].strip()
                if msg not in problems: problems.append('Audiveris: ' + msg[:160])
    if not files:
        json.dump(dict(lines=[], pickup=False, parts=[], problems=problems or ['Audiveris found no music in the picture'], tempo=0, reader='audiveris'), open(os.path.join(dst, 'layout.json'), 'w'))
        print('NO MUSICXML from Audiveris', problems); sys.exit(0)
    # every page in turn (Audiveris writes one file per picture)
    pages = []
    for f in files:
        root = load(f)
        parts = root.findall('part')
        pl = {sp.get('id'): (sp.findtext('part-name') or '').strip() for sp in root.iter('score-part')}
        pages.append((f, root, parts, pl))
    # the staves: (part index, staff number) in order, top to bottom
    root0, parts0 = pages[0][1], pages[0][2]
    staffs = []
    for pi, p in enumerate(parts0):
        n = 1
        for a in p.iter('staves'):
            n = max(n, int(a.text)); break
        staffs += [(pi, s) for s in range(1, n + 1)]
    if len(staffs) > 2:
        problems.append(f'{len(staffs)} staves per line: only the top two are used')
        staffs = staffs[:2]
    # measures, page after page
    out_measures = []   # per measure: dict(attrs, key, time, divs, events per staff, extras, newline, page)
    page_no = 0
    for f, root, parts, pl in pages:
        page_no += 1
        mlists = [p.findall('measure') for p in parts]
        nmeas = min(len(x) for x in mlists)
        divs = {}; first_line = True
        for mi in range(nmeas):
            rec = dict(page=page_no, newline=False, staves={}, extras=[], attrs=[], implicit=False)
            for pi, p in enumerate(parts):
                m = mlists[pi][mi]
                if pi == 0:
                    pr = m.find('print')
                    if mi == 0 or (pr is not None and (pr.get('new-system') == 'yes' or pr.get('new-page') == 'yes')):
                        rec['newline'] = True
                    rec['implicit'] = m.get('implicit') == 'yes'
                at = m.find('attributes')
                if at is not None:
                    if at.find('divisions') is not None: divs[pi] = int(at.findtext('divisions'))
                    rec['attrs'].append((pi, at))
                d = divs.get(pi, 1)
                ev, ex = read_measure(m, d, 1)
                for e in ev:
                    e['q_on'] = e['on'] / d; e['q_dur'] = e['dur'] / d
                    key = (pi, e['staff'])
                    rec['staves'].setdefault(key, []).append(e)
                if pi == 0:
                    rec['extras'] += [(pos / d, x) for pos, x in ex]
            out_measures.append(rec)
    # a staff whose measure doesn't add up (a missed dot or flag) takes the rhythm of the other staff, when they have the
    # same number of chords and that one fills the bar (they move together); anything still off is listed for review
    def tot(evs): return sum(e['q_dur'] for e in evs)
    def one_voice(evs): return len({e['voice'] for e in evs}) <= 1
    for rec in out_measures:
        rec['_fix'] = []
    # a real pickup is balanced by a short last measure: with a full last measure, a short first one was misread
    if out_measures and out_measures[0]['implicit'] and len(out_measures) > 1:
        lst = out_measures[-1]; tl = max((tot(lst['staves'][k]) for k in staffs if k in lst['staves']), default=0)
        tm0 = next((at.find('time') for pi, at in out_measures[0]['attrs'] if at.find('time') is not None), None)
        L0 = (int(tm0.findtext('beats')) * 4 / int(tm0.findtext('beat-type'))) if tm0 is not None else 4.0
        if abs(tl - L0) < 1e-6: out_measures[0]['implicit'] = False
    beats = 4.0; tm = None
    for rec in out_measures:
        for pi, at in rec['attrs']:
            t = at.find('time')
            if t is not None and pi == 0: tm = t
        L = (int(tm.findtext('beats')) * 4 / int(tm.findtext('beat-type'))) if tm is not None else 4.0
        keys = [k for k in staffs if k in rec['staves']]
        if rec['implicit']:
            # Audiveris calls a measure a pickup when it comes out short: if a staff fills the bar, it isn't one
            if any(abs(tot(rec['staves'][k]) - L) < 1e-6 for k in keys): rec['implicit'] = False
            else: continue
        for k in keys:
            evs = sorted(rec['staves'][k], key=lambda e: e['q_on'])
            if not one_voice(evs) or abs(tot(evs) - L) < 1e-6:
                continue
            for o in keys:
                if o == k: continue
                oevs = sorted(rec['staves'][o], key=lambda e: e['q_on'])
                if one_voice(oevs) and len(oevs) == len(evs) and abs(tot(oevs) - L) < 1e-6:
                    for e, oe in zip(evs, oevs):
                        e['q_on'], e['q_dur'] = oe['q_on'], oe['q_dur']
                        for n in e['notes']:
                            for tg in ('type', 'dot', 'time-modification'):
                                for x in n.findall(tg): n.remove(x)
                            for tg in ('type', 'dot', 'time-modification'):
                                for x in oe['notes'][0].findall(tg): n.append(copy.deepcopy(x))
                    rec['_fix'].append(k)
                    break
    for i, rec in enumerate(out_measures):
        if rec['_fix']:
            problems.append(f'measure {i + 1}: the {"top" if rec["_fix"][0] == staffs[0] else "bottom"} staff\'s rhythm didn\'t add up (a missed dot?): it was lined up with the other staff')
    # key, time and clefs as they change
    key = None; time = None; clefs = {}
    for rec in out_measures:
        rec['key'] = None; rec['time'] = None; rec['clefs'] = {}
        for pi, at in rec['attrs']:
            k = at.find('key'); t = at.find('time')
            if k is not None and pi == 0: rec['key'] = k
            if t is not None and pi == 0: rec['time'] = t
            for c in at.findall('clef'):
                rec['clefs'][(pi, int(c.get('number') or 1))] = c
        if rec['time'] is not None:
            time = rec['time']
        rec['beats'] = (int(time.findtext('beats')) * 4 / int(time.findtext('beat-type'))) if time is not None else 4.0
    # roles: each staff's voices -> upper part and lower part
    names = []
    roles = []   # (part name, staff key, 'hi'|'lo', clef sign)
    for si, sk in enumerate(staffs):
        voices = {}
        for rec in out_measures:
            for e in rec['staves'].get(sk, []):
                if not e['rest']:
                    voices.setdefault(e['voice'], []).append(sum(midi(n.find('pitch')) for n in e['notes'] if n.find('pitch') is not None) / max(1, len(e['notes'])))
        two = len(voices) >= 2 or any(len(e['notes']) > 1 for rec in out_measures for e in rec['staves'].get(sk, []))
        hi, lo = ('Soprano', 'Alto') if si == 0 else ('Tenor', 'Bass')
        if len(staffs) == 1 and not two:
            roles.append(('Soprano', sk, 'hi'))
        elif si == 1 and not two:
            roles.append(('Bass', sk, 'lo'))
        else:
            roles.append((hi, sk, 'hi')); roles.append((lo, sk, 'lo'))
    vorder = {}
    for name, sk, side in roles:
        voices = {}
        for rec in out_measures:
            for e in rec['staves'].get(sk, []):
                if not e['rest']:
                    for n in e['notes']:
                        if n.find('pitch') is not None: voices.setdefault(e['voice'], []).append(midi(n.find('pitch')))
        vorder[sk] = sorted(voices, key=lambda v: -sum(voices[v]) / len(voices[v]))
    # build the parts
    score = ET.Element('score-partwise', version='3.1')
    plist = ET.SubElement(score, 'part-list')
    for i, (name, sk, side) in enumerate(roles):
        sp = ET.SubElement(plist, 'score-part', id=f'P{i+1}'); ET.SubElement(sp, 'part-name').text = name
    lines = []; mno = 0 if out_measures and out_measures[0]['implicit'] else 1; first_no = mno
    line_no = 0; cur_page = 0
    for rec in out_measures:
        rec['no'] = mno; mno += 1
        if rec['newline']:
            if rec['page'] != cur_page: cur_page = rec['page']; line_no = 0
            line_no += 1
            lines.append(dict(page=rec['page'], line=line_no, **{'from': rec['no'], 'to': rec['no']}))
        else:
            lines[-1]['to'] = rec['no']
    printout = {}
    sop_events = {}   # measure no -> [(onset, lyric elements)]
    for i, (name, sk, side) in enumerate(roles):
        part = ET.SubElement(score, 'part', id=f'P{i+1}')
        divs = 1; vo = vorder.get(sk, [])
        for rec in out_measures:
            m = ET.SubElement(part, 'measure', number=str(rec['no']))
            if rec['implicit']: m.set('implicit', 'yes')
            # attributes
            src_at = [at for pi, at in rec['attrs'] if pi == sk[0]]
            if src_at or rec['key'] is not None or rec['time'] is not None or rec['no'] == first_no:
                at = ET.SubElement(m, 'attributes')
                for a in src_at:
                    if a.find('divisions') is not None: divs = int(a.findtext('divisions'))
                if rec['no'] == first_no or any(a.find('divisions') is not None for a in src_at):
                    ET.SubElement(at, 'divisions').text = str(divs)
                if rec['key'] is not None: at.append(copy.deepcopy(rec['key']))
                if rec['time'] is not None: at.append(copy.deepcopy(rec['time']))
                c = rec['clefs'].get(sk)
                if c is None and len(staffs) > 1 and sk[1] == 1: c = rec['clefs'].get((sk[0], 1))
                if c is not None or rec['no'] == first_no:
                    cl = ET.SubElement(at, 'clef')
                    if c is not None and c.findtext('sign'):
                        ET.SubElement(cl, 'sign').text = c.findtext('sign'); ET.SubElement(cl, 'line').text = c.findtext('line') or ('2' if c.findtext('sign') == 'G' else '4')
                        if c.find('clef-octave-change') is not None: ET.SubElement(cl, 'clef-octave-change').text = c.findtext('clef-octave-change')
                    else:
                        ET.SubElement(cl, 'sign').text = 'G' if name in ('Soprano', 'Alto') else 'F'; ET.SubElement(cl, 'line').text = '2' if name in ('Soprano', 'Alto') else '4'
                if not len(at): m.remove(at)
            # the voice this part sings on this staff: upper = highest voice, lower = lowest; with one voice, both
            evs = [e for e in rec['staves'].get(sk, [])]
            # which voice is higher is decided in this measure (Audiveris's voice numbers aren't the same from measure to measure)
            def avg(v):
                ps = [midi(n.find('pitch')) for e in evs if e['voice'] == v and not e['rest'] for n in e['notes'] if n.find('pitch') is not None]
                return sum(ps) / len(ps) if ps else 0
            here = sorted({e['voice'] for e in evs if not e['rest']}, key=lambda v: -avg(v))
            if not here:
                use = []
            elif len(here) == 1:
                use = [e for e in evs if e['voice'] == here[0]]
            else:
                want = here[0] if side == 'hi' else here[-1]
                use = [e for e in evs if e['voice'] == want]
                # a rest in that voice while the other voice sings alone: both parts sing it
                other = [e for e in evs if e['voice'] != want and not e['rest']]
                for e in list(use):
                    if e['rest']:
                        cover = [o for o in other if abs(o['q_on'] - e['q_on']) < 1e-6 and abs(o['q_dur'] - e['q_dur']) < 1e-6]
                        if cover: use[use.index(e)] = cover[0]
            use.sort(key=lambda e: e['q_on'])
            # extras (chord symbols, words above, tempo, section names) go in the Soprano
            extras = sorted(rec['extras'], key=lambda x: x[0]) if name == 'Soprano' else []
            t = 0.0; seq = []
            L = rec['beats'] if not rec['implicit'] else max([e['q_on'] + e['q_dur'] for e in evs] + [0])
            for e in use:
                if e['q_on'] < t - 1e-6:
                    continue   # overlapping (another voice's leftovers)
                while extras and extras[0][0] <= e['q_on'] + 1e-6:
                    m.append(copy.deepcopy(extras.pop(0)[1]))
                if e['q_on'] > t + 1e-6:
                    add_rest(m, e['q_on'] - t, divs); seq.append('r:%g' % (e['q_on'] - t))
                notes = [n for n in e['notes'] if n.find('pitch') is not None]
                if e['rest'] or not notes:
                    add_rest(m, e['q_dur'], divs); seq.append('r:%g' % e['q_dur'])
                else:
                    n = max(notes, key=lambda n: midi(n.find('pitch'))) if side == 'hi' else min(notes, key=lambda n: midi(n.find('pitch')))
                    nn = ET.SubElement(m, 'note')
                    nn.append(copy.deepcopy(n.find('pitch')))
                    ET.SubElement(nn, 'duration').text = str(round(e['q_dur'] * divs))
                    for tg in n.findall('tie'): nn.append(copy.deepcopy(tg))
                    ET.SubElement(nn, 'voice').text = '1'
                    for tag in ('type',):
                        if n.find(tag) is not None: nn.append(copy.deepcopy(n.find(tag)))
                    for d_ in n.findall('dot'): nn.append(copy.deepcopy(d_))
                    if n.find('accidental') is not None: nn.append(copy.deepcopy(n.find('accidental')))
                    if n.find('time-modification') is not None: nn.append(copy.deepcopy(n.find('time-modification')))
                    nt = ET.SubElement(nn, 'notations')
                    src_no = n.find('notations')
                    if src_no is not None:
                        for c in src_no:
                            if c.tag in ('tied', 'slur', 'fermata', 'tuplet'): nt.append(copy.deepcopy(c))
                    if not len(nt): nn.remove(nt)
                    lyr = [l for x in e['notes'] for l in x.findall('lyric')]
                    if name == 'Soprano':
                        for l in lyr: nn.append(copy.deepcopy(l))
                        if lyr: sop_events.setdefault(rec['no'], []).append((e['q_on'], lyr))
                    else:
                        own = lyr if e['staff'] == sk[1] and lyr and not any(abs(o - e['q_on']) < 1e-6 for o, _ in sop_events.get(rec['no'], [])) else None
                        share = own or next((ly for o, ly in sop_events.get(rec['no'], []) if abs(o - e['q_on']) < 1e-6), None)
                        for l in share or []: nn.append(copy.deepcopy(l))
                    seq.append(pname(n.find('pitch')) + ':%g' % e['q_dur'] + ('~' if any(tg.get('type') == 'start' for tg in n.findall('tie')) else ''))
                t = e['q_on'] + e['q_dur']
            while extras:
                m.append(copy.deepcopy(extras.pop(0)[1]))
            if t < L - 1e-6:
                last_short = rec is out_measures[-1] and first_no == 0   # a song with a pickup ends on a short bar
                if not rec['implicit'] and not last_short and any(not e['rest'] for e in use) and name in ('Soprano', 'Bass'):
                    problems.append(f'measure {rec["no"]}: the {name} adds up to {t:g} of {L:g} beats (filled with a rest): check its rhythm')
                add_rest(m, L - t, divs); seq.append('r:%g' % (L - t))
            printout.setdefault(rec['no'], {})[name] = ' '.join(seq)
    # work out what's printed: measures whose parts don't fill the bar
    tree = ET.ElementTree(score)
    with open(os.path.join(dst, 'score.musicxml'), 'wb') as fh:
        fh.write(b'<?xml version="1.0" encoding="UTF-8"?>\n'); tree.write(fh, encoding='utf-8')
    layout = dict(lines=lines, pickup=first_no == 0, parts=[r[0] for r in roles], problems=sorted(set(problems), key=problems.index), tempo=0, reader='audiveris')
    json.dump(layout, open(os.path.join(dst, 'layout.json'), 'w'))
    print('LAYOUT', json.dumps(layout))
    for no in sorted(printout):
        print('M', no, ' | '.join(f'{k}: {v}' for k, v in printout[no].items()))


def add_rest(m, q, divs):
    if q <= 1e-6: return
    n = ET.SubElement(m, 'note'); ET.SubElement(n, 'rest')
    ET.SubElement(n, 'duration').text = str(round(q * divs)); ET.SubElement(n, 'voice').text = '1'
    t, dots = type_for(q)
    if t: ET.SubElement(n, 'type').text = t
    for _ in range(dots): ET.SubElement(n, 'dot')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
