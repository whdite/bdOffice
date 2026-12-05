"""Import the pinned PPT Master presentation assets, without executing upstream code.

Usage: python tools/import-ppt-master-resources.py ../reference/ppt-master
The compact gzip packs are loaded lazily by the same browser/Node catalogue.
"""
import base64
import collections
import gzip
import json
import math
from pathlib import Path
import re
import subprocess
import sys
import urllib.parse
import xml.etree.ElementTree as ET


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'packages/pipelines/src/slides/vendor/ppt-master'
if len(sys.argv) != 2:
    raise SystemExit('Usage: python tools/import-ppt-master-resources.py <ppt-master-checkout>')
UPSTREAM = Path(sys.argv[1]).resolve()
SOURCE = UPSTREAM / 'skills/ppt-master/templates'
COMMIT = subprocess.check_output(['git', '-C', str(UPSTREAM), 'rev-parse', 'HEAD'], text=True).strip()
if not re.fullmatch(r'[0-9a-f]{40}', COMMIT) or not SOURCE.is_dir():
    raise SystemExit('A checked out PPT Master repository is required.')
if subprocess.check_output(['git','-C',str(UPSTREAM),'status','--porcelain','--untracked-files=all','--','skills/ppt-master/templates','LICENSE']).strip():
    raise SystemExit('The upstream resource directory must match the pinned commit.')
ET.register_namespace('', 'http://www.w3.org/2000/svg')
ET.register_namespace('xlink', 'http://www.w3.org/1999/xlink')
entries = {}
icons = {}
assets = {}


def read(path):
    return path.read_text(encoding='utf-8-sig')


def json_file(path):
    return json.loads(read(path))


def rid(kind, name):
    return f'pm:{kind}/{name}'


def url(identifier):
    return 'ppt-master://asset/' + urllib.parse.quote(identifier, safe='')


def tag(node):
    return node.tag.split('}')[-1]


def label(s):
    return re.sub(r'^\d+_', '', s).replace('_', ' ').replace('-', ' ')


def num(value, default=0):
    try:
        n = float(str(value).removesuffix('px'))
        return n if math.isfinite(n) else default
    except (ValueError, TypeError):
        return default


def values(value):
    return [float(x) for x in re.split(r'[\s,]+', value.strip())] if value else []


def color(value):
    if not value or value == 'none':
        return None
    if re.fullmatch(r'#[0-9a-fA-F]{6}', value):
        return value.upper()
    if re.fullmatch(r'#[0-9a-fA-F]{3}', value):
        return '#' + ''.join(c * 2 for c in value[1:].upper())
    return {'white': '#FFFFFF', 'black': '#000000', 'currentColor': '#334155'}.get(value)


def element_text(node):
    return ''.join(node.itertext()).strip()


def metadata(node):
    for el in node.iter():
        if tag(el) == 'metadata':
            try:
                data = json.loads(el.text or '')
                if isinstance(data, dict):
                    return data
            except (ValueError, TypeError):
                pass
    return {}


SAFE_TAGS = {'svg', 'g', 'path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon', 'title', 'desc', 'defs', 'clipPath', 'mask', 'linearGradient', 'radialGradient', 'stop', 'use'}
SAFE_ATTRS = {'id', 'viewBox', 'width', 'height', 'x', 'y', 'x1', 'x2', 'y1', 'y2', 'cx', 'cy', 'r', 'rx', 'ry', 'd', 'points', 'fill', 'fill-rule', 'fill-opacity', 'stroke', 'stroke-width', 'stroke-linecap', 'stroke-linejoin', 'stroke-miterlimit', 'stroke-dasharray', 'stroke-dashoffset', 'stroke-opacity', 'clip-path', 'clip-rule', 'mask', 'opacity', 'transform', 'gradientUnits', 'gradientTransform', 'offset', 'stop-color', 'stop-opacity', 'fx', 'fy', 'fr', 'preserveAspectRatio', 'color', 'href'}


def safe_svg(source, credit=''):
    # SVG is data from a pinned repository, not executable markup. Only embed a
    # static drawing; prohibit active content and every external reference.
    if re.search(r'<!DOCTYPE|<!ENTITY', source, re.I):
        return None
    try:
        root = ET.fromstring(source)
    except ET.ParseError:
        return None
    if tag(root) != 'svg':
        return None
    for el in root.iter():
        if tag(el) not in SAFE_TAGS:
            return None
        for key, value in list(el.attrib.items()):
            local = key.split('}')[-1]
            if local not in SAFE_ATTRS:
                del el.attrib[key]
                continue
            if local == 'href' and not re.fullmatch(r'#[\w.:-]+', value):
                return None
            if 'url(' in value.lower() and not re.fullmatch(r'url\(#[\w.:-]+\)', value):
                return None
            if re.search(r'javascript:|https?:|data:', value, re.I):
                return None
            if value == 'currentColor':
                el.set(key, '#334155')
    if credit:
        desc = ET.Element('{http://www.w3.org/2000/svg}desc')
        desc.text = credit
        root.insert(0, desc)
    return ET.tostring(root, encoding='unicode')


def add_asset(path):
    relative = path.relative_to(SOURCE).as_posix()
    identifier = rid('asset', relative)
    if identifier in assets:
        return identifier
    if path.suffix.lower() == '.svg':
        svg = safe_svg(read(path))
        if svg is None:
            return None
        raw = svg.encode('utf-8')
    else:
        raw = path.read_bytes()
    assets[identifier] = {'id': identifier, 'kind': 'asset', 'name': path.stem, 'path': relative, 'ext': path.suffix[1:].lower(), 'bytes': base64.b64encode(raw).decode('ascii')}
    return identifier


def static_asset(page, href):
    if not href or href.startswith(('http:', 'https:', 'data:')):
        return None
    path = (page.parent / urllib.parse.unquote(href)).resolve()
    if not path.is_relative_to(SOURCE.resolve()) or not path.is_file() or path.suffix.lower() not in {'.png', '.jpg', '.jpeg', '.svg'}:
        return None
    return add_asset(path)


def chart_style(meta):
    st = meta.get('style') if isinstance(meta.get('style'), dict) else {}
    colors = [c for c in (color(v) for v in st.get('colors', [])) if c]
    return {'chartType': meta.get('type', ''), 'colors': colors, 'legend': meta.get('show_legend', True), 'legendPosition': meta.get('legend_position', 'bottom')}


def table_style(meta):
    st = meta.get('style') if isinstance(meta.get('style'), dict) else {}
    return {'columnWidths': meta.get('column_widths', []), 'headerFill': color(st.get('header_fill')), 'headerText': color(st.get('header_text')), 'bodyText': color(st.get('body_text')), 'font': st.get('font_family', 'Arial'), 'fontSize': num(st.get('font_size'), 15)}


def blueprint(path):
    source = read(path)
    root = ET.fromstring(source)
    view = values(root.get('viewBox', '')) or [0, 0, num(root.get('width'), 1280), num(root.get('height'), 720)]
    vx, vy, w, h = view
    scale = min(1280 / w, 720 / h)
    dx, dy = (1280 - w * scale) / 2, (720 - h * scale) / 2
    fixed, slots, warnings = [], [], []
    gradients = {}
    for el in root.iter():
        if tag(el) in {'linearGradient', 'radialGradient'} and el.get('id'):
            stops = [color(s.get('stop-color')) for s in el if tag(s) == 'stop']
            if stops and stops[0]:
                gradients['url(#' + el.get('id') + ')'] = stops[0]

    def box(x, y, width, height):
        return {'x': round(dx + (x - vx) * scale, 2), 'y': round(dy + (y - vy) * scale, 2), 'w': round(max(1, width * scale), 2), 'h': round(max(1, height * scale), 2)}

    def paint(v):
        if v in gradients:
            if 'Gradient fills are adapted to their first solid color.' not in warnings:
                warnings.append('Gradient fills are adapted to their first solid color.')
            return gradients[v]
        return color(v)

    def font(node):
        family = node.get('font-family', 'Arial').split(',')[0].strip(' \'"')
        return {'font': family or 'Arial', 'sizePt': round(max(8, num(node.get('font-size'), 22) * scale * .75), 2), 'color': paint(node.get('fill')) or '#334155', 'bold': node.get('font-weight', '') in {'bold', '600', '700', '800', '900'}, 'align': {'middle': 'center', 'end': 'right'}.get(node.get('text-anchor'), 'left')}

    for el in root:
        kind = tag(el)
        placeholder = el.get('data-pptx-placeholder')
        if placeholder:
            bounds = values(el.get('data-pptx-bounds', ''))
            if len(bounds) != 4:
                warnings.append('Missing source slot bounds: ' + (el.get('id') or placeholder))
                continue
            name = el.get('id') or placeholder
            carrier = next((c for c in el.iter() if c.get('data-pptx-carrier') == 'true'), el)
            texts = [c for c in carrier.iter() if tag(c) == 'text']
            raw_text = ' '.join(element_text(t) for t in texts)
            tokens = re.findall(r'\{\{\s*([^{}]+?)\s*\}\}', raw_text)
            key = tokens[0] if len(tokens) == 1 else name
            if any(s['id'] == key for s in slots):
                key = name
            slot_kind = {'picture': 'image', 'chart': 'chart', 'table': 'table'}.get(placeholder, 'text')
            replacement = carrier.get('data-pptx-replace-with')
            if replacement in {'chart', 'table'}:
                slot_kind = replacement
            style = font(texts[0] if texts else el)
            m = metadata(carrier)
            s = {'id': key, 'sourceId': name, 'kind': slot_kind, 'placeholder': placeholder, 'box': box(*bounds), 'style': style, 'required': placeholder not in {'footer', 'date', 'slide-number', 'subtitle'}}
            if slot_kind == 'chart':
                s['chartStyle'] = chart_style(m)
            if slot_kind == 'table':
                s['tableStyle'] = table_style(m)
            slots.append(s)
            continue
        if kind in {'defs', 'metadata', 'title', 'desc'}:
            continue
        if kind == 'rect':
            b = box(num(el.get('x')), num(el.get('y')), num(el.get('width')), num(el.get('height')))
            f, st = paint(el.get('fill')), paint(el.get('stroke'))
            if not f and not st:
                continue
            item = {'type': 'shape', 'shape': 'roundRect' if num(el.get('rx')) > 0 else 'rect', **b}
            if item['shape'] == 'roundRect':
                radius = min(num(el.get('rx')), num(el.get('ry', el.get('rx'))))
                shortest = max(1, min(num(el.get('width')), num(el.get('height'))))
                item['adjustments'] = {'adj': round(min(0.5, radius / shortest) * 100000)}
            if f:
                item['fill'] = f
            if st:
                item['stroke'] = {'color': st, 'widthPt': max(.25, num(el.get('stroke-width'), 1) * scale * .75)}
            fixed.append(item)
        elif kind in {'ellipse', 'circle'}:
            rx, ry = num(el.get('rx', el.get('r'))), num(el.get('ry', el.get('r')))
            item = {'type': 'shape', 'shape': 'ellipse', **box(num(el.get('cx')) - rx, num(el.get('cy')) - ry, 2 * rx, 2 * ry)}
            f, st = paint(el.get('fill')), paint(el.get('stroke'))
            if f:
                item['fill'] = f
            if st:
                item['stroke'] = {'color': st, 'widthPt': max(.25, num(el.get('stroke-width'), 1) * scale * .75)}
            if f or st:
                fixed.append(item)
        elif kind == 'line':
            x1,y1,x2,y2 = [num(el.get(k)) for k in ('x1','y1','x2','y2')]
            st = paint(el.get('stroke'))
            if st:
                fixed.append({'type': 'shape', 'shape': 'line', **box(min(x1,x2),min(y1,y2),abs(x2-x1),abs(y2-y1)), 'stroke': {'color': st, 'widthPt': max(.25, num(el.get('stroke-width'),1) * scale * .75)}, 'flipH': x1>x2, 'flipV': y1>y2})
        elif kind == 'image':
            href = el.get('href') or el.get('{http://www.w3.org/1999/xlink}href')
            identifier = static_asset(path, href)
            if identifier:
                fixed.append({'type':'image','url':url(identifier), **box(num(el.get('x')),num(el.get('y')),num(el.get('width')),num(el.get('height')))})
            else:
                warnings.append('An external or unsupported fixed image was not embedded.')
        elif kind == 'text':
            # Static chrome is allowed; never keep placeholder/example copy.
            text = element_text(el)
            if not text or '{{' in text:
                continue
            st = font(el); size = num(el.get('font-size'), 18); x = num(el.get('x')); y = num(el.get('y')) - size
            width = min(max(size * len(text) * .8, 60), w)
            if st['align'] == 'center': x -= width / 2
            if st['align'] == 'right': x -= width
            x = max(vx, min(x, vx+w-width)); y = max(vy, y)
            fixed.append({'type':'text', **box(x,y,width,min(size*1.55,vy+h-y)), 'paragraphs':[{'align':st['align'], 'runs':[{'text':text, **{k:v for k,v in st.items() if k!='align'}}]}]})
        else:
            warnings.append('Unsupported fixed drawing: ' + kind)
    return {'canvas': {'width':w,'height':h}, 'master':root.get('data-pptx-master'), 'layout':root.get('data-pptx-layout'), 'name':root.get('data-pptx-layout-name',label(path.stem)), 'fixed':fixed, 'slots':slots, 'warnings':warnings, 'fit':'native-16:9' if abs(w/h-16/9)<.01 else 'contain-on-16:9'}


def new_entry(kind, name, path, description='', keywords=None, **extra):
    identifier = rid(kind, name)
    item = {'id':identifier,'kind':kind,'name':label(name.rsplit('/',1)[-1]),'description':description,'keywords':keywords or [],'path':path.relative_to(SOURCE).as_posix(),**extra}
    entries[identifier] = item
    return item


for category in ('brands','styles','layouts','decks'):
    kind = {'brands':'brand','styles':'style','layouts':'layout','decks':'deck'}[category]
    index = json_file(SOURCE/category/f'{category}_index.json')
    for name, info in sorted(index.items()):
        folder = SOURCE/category/name
        design = folder/'templates/design_spec.md'
        if not design.is_file():
            raise SystemExit(f'Missing resource: {design}')
        asset_ids = [a for p in sorted((folder/'images').glob('*')) if p.is_file() and p.suffix.lower() in {'.png','.jpg','.jpeg','.svg'} and (a:=add_asset(p))]
        item = new_entry(kind, name, design, info.get('summary',''), info.get('keywords',[]), mode='design' if kind in {'brand','style'} else 'collection', design=read(design), assets=asset_ids)
        if kind in {'layout','deck'}:
            pages=[]
            for p in sorted((folder/'templates').glob('*.svg')):
                bp=blueprint(p)
                page=new_entry(kind,name+'/'+p.stem,p,bp['name']+': '+info.get('summary',''),[name,p.stem,bp['name'],*[s['id'] for s in bp['slots']]],mode='page',collection=item['id'],blueprint=bp,svg=read(p))
                page['name']=bp['name']; pages.append(page['id'])
            item['pages']=pages


for plural in ('charts','tables'):
    kind=plural[:-1]; index=json_file(SOURCE/plural/f'{plural}_index.json')
    for name,info in sorted(index[plural].items()):
        p=SOURCE/plural/(name+'.svg'); source=read(p); m=metadata(ET.fromstring(source))
        style=chart_style(m) if kind=='chart' else table_style(m)
        b={k:num(m.get(src),default) for k,src,default in [('x','x',80),('y','y',150),('w','width',1120),('h','height',480)]}
        aliases=[k for k,v in index.get('aliases',{}).items() if v==name]
        new_entry(kind,name,p,info.get('summary',''),[name,*aliases],mode=kind,style=style,box=b,svg=source)


credits={
    'chunk-filled':'CHUNK Icons by Noah Jacobus (CC BY 4.0), adapted by PPT Master.',
    'simple-icons':'Simple Icons (CC0 1.0); third-party trademarks are subject to their owners’ rights.',
    'tabler-outline':'Tabler Icons (MIT).',
    'phosphor-fill':'Phosphor Icons (MIT).',
    'phosphor-regular':'Phosphor Icons (MIT).',
}
for p in sorted((SOURCE/'icons').glob('*/*.svg')):
    family=p.parent.name; identifier=rid('icon',family+'/'+p.stem)
    credit=credits.get(family,f'{family} icon; see the included third-party notices.')
    orig=read(p); svg=safe_svg(orig,credit)
    icons[identifier]={'id':identifier,'kind':'icon','name':label(p.stem),'description':f'{label(p.stem)} · {family}','keywords':[p.stem,family],'path':p.relative_to(SOURCE).as_posix(),'mode':'image' if svg else 'reference','svg':svg or orig,'attribution':credit}


def save_pack(name, data):
    raw=json.dumps(data,ensure_ascii=False,separators=(',',':')).encode('utf-8')
    packed=base64.b64encode(gzip.compress(raw,compresslevel=9,mtime=0)).decode('ascii')
    (OUT/name).write_text(json.dumps({'gzipBase64':packed},indent=2)+'\n',encoding='utf-8')


OUT.mkdir(parents=True,exist_ok=True)
counts=collections.Counter(r['kind'] for r in entries.values() if r['mode']!='page')
counts.update({'layoutPages':sum(r['kind']=='layout' and r['mode']=='page' for r in entries.values()),'deckPages':sum(r['kind']=='deck' and r['mode']=='page' for r in entries.values()),'icon':len(icons),'usableIcons':sum(r['mode']=='image' for r in icons.values()),'assets':len(assets)})
manifest={'format':1,'repository':'https://github.com/hugohe3/ppt-master','commit':COMMIT,'license':'MIT; icons retain their original licenses and attribution','counts':dict(counts),'pageIds':[r['id'] for r in entries.values() if r['mode']=='page']}
(OUT/'manifest.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
(OUT/'LICENSE.txt').write_text(read(UPSTREAM/'LICENSE'),encoding='utf-8')
(OUT/'ICON-NOTICES.md').write_text(read(SOURCE/'icons/THIRD_PARTY_NOTICES.md'),encoding='utf-8')
save_pack('core.json',{'entries':entries,'assets':assets})
save_pack('icons.json',icons)
print(json.dumps(manifest,ensure_ascii=False,indent=2))
