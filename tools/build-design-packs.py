#!/usr/bin/env python3
"""design-diversity의 PPT 60팩 → AI TEAM COMMAND 디자인 데이터(js/design-packs.js) 생성.

입력: design-src/manifest.json (catalog.json 의 ppt 60팩), design-src/packs/<slug>/{tokens.json,meta.yaml},
      design-src/thumbs/<slug>.webp
출력: js/design-packs.js  (window.ATC_DESIGN_PACKS)
      assets/packs/<slug>.webp (640px 썸네일)

팩마다 색 키 이름이 제각각이므로 resolve() 가 역할별 후보 키 → 명암비 보정 순으로 정규화한다.
사용: python3 tools/build-design-packs.py
"""
import json
import os
import re
import sys

from PIL import Image
import yaml

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(HERE, 'design-src')
OUT_JS = os.path.join(HERE, 'js', 'design-packs.js')
OUT_THUMB = os.path.join(HERE, 'assets', 'packs')
THUMB_W = 640

SOURCE = {
    'repo': 'https://github.com/epoko77-ai/design-diversity',
    'catalog': 'v2 · 2026-11-29',
    'license': 'MIT (design specifications·tokens). 원자산·상표는 각 출처 라이선스.',
    'scope': 'catalog.json track=ppt 60팩',
}

GROUPS = [
    ('exec', '경영·전략'),
    ('consult', '컨설팅·IB'),
    ('ir', 'IR·재무공시'),
    ('editorial', '에디토리얼·세리프'),
    ('minimal', '미니멀·키노트'),
    ('data', '데이터·인포그래픽'),
    ('dark', '다크·테크'),
    ('vivid', '컬러풀·익스프레시브'),
    ('public', '공공·정책'),
]

# 팩 성격에 맞춘 분류 (catalog 의 family·axes 를 보고 사람이 한 번 정리)
GROUP_OF = {
    'ppt-consulting-precision-grid': 'consult',
    'ppt-keynote-minimal-fullbleed': 'minimal',
    'ppt-editorial-magazine': 'editorial',
    'ppt-neo-brutalism': 'vivid',
    'ppt-glassmorphism': 'vivid',
    'ppt-korea-policy-navy': 'public',
    'ppt-dark-tech': 'dark',
    'ppt-hand-drawn-sketch': 'editorial',
    'ppt-data-infographic-heavy': 'data',
    'ppt-monochrome-risk': 'consult',
    'ppt-memphis-retro-90s': 'vivid',
    'ppt-minimal-mono-note': 'minimal',
    'ppt-botanical-organic': 'editorial',
    'ppt-vivid-gradient-future': 'vivid',
    'ppt-print-first-newspaper': 'editorial',
    'ppt-swiss-editorial-bold': 'vivid',
    'ppt-bauhaus-geometric': 'vivid',
    'ppt-expressive-material': 'data',
    'ppt-luxury-editorial-serif': 'editorial',
    'ppt-startup-pitch-colorful': 'vivid',
    'ppt-precision-fintech-deck': 'minimal',
    'ppt-engineered-dark-deck': 'dark',
    'ppt-warm-hospitality-deck': 'vivid',
    'ppt-monochrome-infrastructure-deck': 'exec',
    'ppt-expressive-soundwave-deck': 'vivid',
    'ppt-editorial-product-deck': 'editorial',
    'ppt-cinematic-keynote-deck': 'dark',
    'ppt-confident-color-block-deck': 'vivid',
    'ppt-strategy-navy-deck': 'exec',
    'ppt-heritage-luxury-deck': 'editorial',
    'ppt-isometric-platform-deck': 'minimal',
    'ppt-mckinsey-ghost-deck': 'consult',
    'ppt-blueprint-schematic-deck': 'dark',
    'ppt-editorial-infographic-deck': 'editorial',
    'ppt-vivid-gradient-infographic-deck': 'data',
    'ppt-bold-block-infographic-deck': 'data',
    'ppt-prismatic-dark-deck': 'dark',
    'ppt-soft-pastel-system-deck': 'minimal',
    'ppt-archival-index-deck': 'editorial',
    'ppt-warm-minimal-diagram-deck': 'minimal',
    'ppt-bcg-exhibit-deck': 'consult',
    'ppt-bain-results-deck': 'consult',
    'ppt-goldman-ir-deck': 'consult',
    'ppt-every-golden-grid-keynote': 'exec',
    'ppt-pattern-bold-poster-keynote': 'vivid',
    'ppt-altezza-ultramodern-keynote': 'dark',
    'ppt-kula-minimalist-keynote': 'minimal',
    'ppt-epoch-premium-keynote': 'exec',
    'ppt-folio-portfolio-keynote': 'vivid',
    'ppt-dark-luxury-keynote': 'dark',
    'ppt-samsung-ir-restrained': 'ir',
    'ppt-skt-interactive-ai-pyramid': 'ir',
    'ppt-hyundai-cinematic-investor-day': 'ir',
    'ppt-naver-integrated-report-award': 'ir',
    'ppt-kakao-friendly-card-news': 'ir',
    'ppt-motie-slogan-infographic': 'public',
    'ppt-msit-ai-three-powers': 'public',
    'ppt-moef-fiscal-blue': 'public',
    'ppt-mcst-k-culture': 'public',
    'ppt-unikorea-peace-coexistence': 'public',
}

RECOMMENDED = [
    'ppt-consulting-precision-grid',
    'ppt-samsung-ir-restrained',
    'ppt-editorial-magazine',
    'ppt-dark-tech',
    'ppt-data-infographic-heavy',
    'ppt-minimal-mono-note',
]
DEFAULT_PACK = 'ppt-consulting-precision-grid'


# ----------------------------------------------------------------- 색 계산
HEX_RE = re.compile(r'^#?([0-9A-Fa-f]{3,8})$')


def normHex(v):
    if not isinstance(v, str):
        return None
    s = v.strip()
    if s.lower().startswith(('rgb(', 'rgba(', 'hsl(', 'linear-gradient', 'radial-gradient', 'url(')):
        return None
    m = HEX_RE.match(s)
    if not m:
        return None
    h = m.group(1).upper()
    if len(h) == 8:
        h = h[:6]
    if len(h) == 3:
        h = ''.join(c + c for c in h)
    return h if len(h) == 6 else None


def hexesIn(v):
    out = []
    if isinstance(v, str):
        s = v.strip()
        for m in re.finditer(r'(?<![0-9A-Za-z])#([0-9A-Fa-f]{6})(?![0-9A-Za-z])', s):
            h = normHex(m.group(1))
            if h:
                out.append(h)
        if not out:
            h = normHex(s)
            if h:
                out.append(h)
    elif isinstance(v, list):
        for x in v:
            out += hexesIn(x)
    elif isinstance(v, dict):
        for k in ('value', 'hex', 'color', 'fill', 'base', 'primary', 'main'):
            if k in v:
                out += hexesIn(v[k])
    return out


def rgb(h):
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def lum(h):
    def ch(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = rgb(h)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a, b):
    la, lb = lum(a), lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def mix(a, b, t):
    ra, ga, ba = rgb(a)
    rb, gb, bb = rgb(b)
    return '%02X%02X%02X' % (round(ra + (rb - ra) * t), round(ga + (gb - ga) * t), round(ba + (bb - ba) * t))


def sat(h):
    r, g, b = rgb(h)
    mx, mn = max(r, g, b), min(r, g, b)
    return 0 if mx == 0 else (mx - mn) / mx


def readable(c, bg, target=3.2):
    if contrast(c, bg) >= target:
        return c
    to = 'FFFFFF' if lum(bg) < 0.45 else '000000'
    cur = c
    for i in range(1, 21):
        cur = mix(c, to, i / 20.0)
        if contrast(cur, bg) >= target:
            return cur
    return to


def collect(node, depth=0, flat=None):
    if flat is None:
        flat = {}
    if isinstance(node, dict):
        for k, v in node.items():
            flat.setdefault(str(k), []).append(v)
            if isinstance(v, (dict, list)) and depth < 3:
                collect(v, depth + 1, flat)
    return flat


def firstColor(flat, keys):
    for k in keys:
        for v in flat.get(k, []):
            cs = hexesIn(v)
            if cs:
                return cs[0]
    return None


def allColors(flat):
    seen = []
    for k, vs in flat.items():
        for v in vs:
            for c in hexesIn(v):
                if c not in seen:
                    seen.append(c)
    return seen


def stringsIn(v):
    if isinstance(v, str):
        return [v]
    if isinstance(v, list):
        return [x for it in v for x in stringsIn(it)]
    if isinstance(v, dict):
        return [x for it in v.values() for x in stringsIn(it)]
    return []


def fontPrimary(tokens):
    fams = (tokens.get('type') or {}).get('families')
    if isinstance(fams, dict):
        for k, v in fams.items():
            if 'substitution' in k.lower() or 'note' in k.lower():
                continue
            if isinstance(v, str):
                return v.split('(')[0].strip()
    return ''


BG_KEYS = ['bg', 'page_bg_main', 'bg_white_body', 'bg_body_plate', 'background', 'paper', 'bg_white',
           'bg_off_white_mean', 'light_base', 'bg_light_gray', 'bg_body', 'canvas', 'bg_pale',
           'base_bg', 'bg_card', 'surface_page', 'page', 'stage', 'bg_softer']
BG_DARK_KEYS = ['bg_dark', 'dark_page', 'bg_dark_fullscreen', 'night', 'night_deep', 'bg_dark_navy_flat',
                'bg_closing_black', 'bg_dark_signature', 'bg_dark_navy_photo', 'dark_bg']
INK_KEYS = ['text', 'ink', 'text_title_on_white', 'navy_text_900', 'text_strong', 'text_body',
            'text_deep_ink', 'text_primary', 'headline', 'text_on_light', 'body_text']
INK_LIGHT_KEYS = ['text_white', 'text_on_dark', 'text_on_dark_secondary', 'text_inverse',
                  'text_offwhite', 'text_on_navy', 'caption_on_dark']
MUTED_KEYS = ['text_muted', 'text_secondary', 'text_muted_body', 'text_section_label', 'text_table_header',
              'text_axis_caption_muted', 'text_tertiary', 'text_breadcrumb', 'body_muted', 'text_muted_alt',
              'text_faint', 'text_caption', 'caption']
SURFACE_KEYS = ['surface', 'surface_card_white', 'surface_box', 'surface_box_white', 'bg_card', 'panel',
                'sheet', 'card_fill', 'surface_card', 'surface_box_off_white', 'memo_paper_cream',
                'surface_alt', 'surface_shade', 'surface_zebra']
BORDER_KEYS = ['border', 'border_hairline', 'border_gray', 'border_gridline', 'rule', 'rule_line',
               'table_row_hairline', 'grid', 'hairline', 'line', 'rule_light', 'border_strong']
ACCENT_KEYS = ['accent', 'accent_primary', 'accent_samsung_blue', 'accent_primary_blue', 'brand_royal',
               'brand_sky', 'accent_navy_hairline_commentary', 'point', 'accent_saturated']
ACCENT2_KEYS = ['accent2', 'accent_secondary_blue', 'brand_teal', 'support_cyan', 'chart_coral',
                'brand_purple', 'accent_teal', 'support_green', 'accent_shade']

SERIF_WORDS = ('serif', 'playfair', 'bodoni', 'cormorant', 'spectral', 'georgia', 'garamond',
               'times', 'didot', 'caslon', 'baskerville', 'pt serif', 'noto serif')
MONO_WORDS = ('mono', 'plex mono', 'geist mono', 'jetbrains', 'consolas', 'd2coding')


def resolve(tokens, meta):
    color = tokens.get('color') or {}
    flat = collect(color)
    flatAll = collect(tokens)
    axes = meta.get('axes') or {}
    colorAxis = str(axes.get('color', ''))
    typeAxis = str(axes.get('type', ''))
    layout = str(axes.get('layout', ''))
    space = str(axes.get('space', ''))

    bgRaw = None
    for k in ('bg', 'background', 'page_bg_main', 'bg_body_plate', 'bg_white_body'):
        if k in color:
            bgRaw = color[k]
            break
    isGrad = isinstance(bgRaw, str) and 'gradient' in bgRaw.lower()
    bg = None if isGrad else (hexesIn(bgRaw) or [None])[0]

    grad = []
    for k in ('bg_gradient_body', 'bg_gradient_cover', 'bg_gradient', 'cover_bg_gradient', 'bg', 'background'):
        for v in flat.get(k, []):
            cs = hexesIn(v)
            if len(cs) >= 2:
                grad = cs[:2]
                break
        if grad:
            break

    if bg is None:
        lightBase = firstColor(flat, ['light_base', 'bg_alt', 'bg_white', 'paper'])
        darkBase = firstColor(flat, BG_DARK_KEYS)
        declaredText = firstColor(flat, ['text', 'ink', 'text_title_on_white']) or firstColor(flatAll, ['text', 'ink'])
        if isGrad and declaredText and lum(declaredText) > 0.75:
            darkBase = darkBase or min(allColors(flat) or ['0B0E1A'], key=lum)
            lightBase = None
        if colorAxis == 'dark' and darkBase:
            bg = darkBase
        elif lightBase:
            bg = lightBase
        elif darkBase:
            bg = darkBase
        else:
            cols = allColors(flat)
            bg = (max if colorAxis != 'dark' else min)(cols, key=lum) if cols else 'FFFFFF'

    ink = firstColor(flat, INK_KEYS) or firstColor(flatAll, INK_KEYS) or ('FFFFFF' if lum(bg) < 0.4 else '111111')
    if contrast(ink, bg) < 3.0:
        lightInk = firstColor(flat, INK_LIGHT_KEYS) or firstColor(flatAll, INK_LIGHT_KEYS)
        if lightInk and contrast(lightInk, bg) > contrast(ink, bg):
            ink = lightInk
    if contrast(ink, bg) < 4.0:
        ink = readable(ink, bg, 4.5)

    muted = firstColor(flat, MUTED_KEYS) or firstColor(flatAll, MUTED_KEYS)
    if muted is None or contrast(muted, bg) < 2.4 or contrast(muted, bg) >= contrast(ink, bg):
        muted = mix(ink, bg, 0.42)
    muted = readable(muted, bg, 2.6)

    surface = firstColor(flat, SURFACE_KEYS) or firstColor(flatAll, SURFACE_KEYS)
    if surface is None or contrast(surface, ink) < 4.5 or abs(lum(surface) - lum(bg)) < 0.01:
        surface = mix(bg, ink, 0.06 if lum(bg) > 0.45 else 0.09)
    band = surface if contrast(surface, ink) >= 4.5 else mix(bg, ink, 0.05)

    border = firstColor(flat, BORDER_KEYS) or firstColor(flatAll, BORDER_KEYS)
    if border is None or contrast(border, bg) < 1.18:
        border = mix(bg, ink, 0.2)
    if contrast(border, bg) < 1.18:
        border = mix(bg, ink, 0.3)

    accent = firstColor(flat, ACCENT_KEYS) or firstColor(flatAll, ACCENT_KEYS)
    if accent is None:
        pool = [c for c in allColors(flat) if contrast(c, bg) >= 2.6 and c not in (bg, ink)]
        pool.sort(key=lambda c: -sat(c))
        accent = pool[0] if pool else ink
    if accent == bg or (contrast(accent, bg) < 1.5 and sat(accent) < 0.2) or (contrast(accent, ink) < 1.25 and sat(accent) < 0.25):
        pool = [c for c in allColors(flat)
                if contrast(c, bg) >= 2.6 and contrast(c, ink) >= 1.35 and sat(c) > 0.15]
        pool.sort(key=lambda c: -(sat(c) * 2 + min(contrast(c, bg), 6) / 6.0))
        if pool:
            accent = pool[0]
    if accent == bg:
        accent = ink

    accent2 = firstColor(flat, ACCENT2_KEYS) or firstColor(flatAll, ACCENT2_KEYS)
    if accent2 is None or accent2 == accent:
        pool = [c for c in allColors(flat) if c not in (accent, bg, ink) and contrast(c, bg) >= 2.6]
        pool.sort(key=lambda c: -(sat(c) + min(contrast(c, bg), 6) / 6.0))
        accent2 = pool[0] if pool else mix(accent, ink, 0.3)

    onAccent = 'FFFFFF' if contrast('FFFFFF', accent) >= contrast('111111', accent) else '111111'
    accentText = readable(accent, bg, 3.2)
    accentSoft = mix(accent, bg, 0.86) if lum(bg) > 0.45 else mix(accent, bg, 0.8)

    primary = fontPrimary(tokens).lower()
    headKind = 'sans'
    hasSerif = typeAxis == 'serif-editorial' or any(w in primary for w in SERIF_WORDS)
    hasMono = typeAxis == 'mono' or any(w in primary for w in MONO_WORDS)
    if hasMono:
        headKind = 'mono'
    if hasSerif:
        headKind = 'serif'
    if typeAxis in ('heavy-display', 'giant-display-sans', 'slogan-calligraphy-driven', 'display') and not hasSerif:
        headKind = 'display'
    if typeAxis in ('minimal-sans', 'thin-display', 'humanist-sans', 'pretendard-balanced') and not hasSerif:
        headKind = 'sans'
    bodyKind = 'mono' if typeAxis == 'mono' else ('serif' if headKind == 'serif' else 'sans')

    radius = 0.0
    shape = tokens.get('shape') or {}
    rv = shape.get('radius')
    if isinstance(rv, (int, float)):
        radius = float(rv)
    elif isinstance(rv, str):
        m = re.search(r'([0-9]*\.?[0-9]+)', rv)
        if m:
            radius = float(m.group(1))
    if radius <= 0:
        for extra in ('card', 'panel', 'card_radius', 'panel_radius', 'radius_card', 'container_radius'):
            sub = shape.get(extra)
            if isinstance(sub, dict):
                for k in ('radius_in', 'radius', 'adj', 'value'):
                    if isinstance(sub.get(k), (int, float)):
                        radius = float(sub[k])
                        break
            elif isinstance(sub, str):
                m = re.search(r'([0-9]*\.?[0-9]+)', sub)
                if m:
                    radius = float(m.group(1))
            if radius:
                break
    if radius > 0.5:
        radius = radius / 10.0
    rounded = radius >= 0.05

    dark = lum(bg) < 0.42
    accentLum = lum(accent)

    if dark:
        cover = 'ink'
    elif colorAxis == 'gradient':
        cover = 'grad' if grad else 'block'
    elif 'full-bleed' in layout and colorAxis in ('vivid-primary', 'gradient'):
        cover = 'block'
    elif colorAxis in ('vivid-primary', 'earth') and headKind == 'display':
        cover = 'block'
    elif 'centered' in layout and 'airy' in space:
        cover = 'paper'
    else:
        cover = 'rule'

    if 'strict-grid' in layout or 'data-card-grid' in layout:
        chrome = 'hairline'
    elif 'centered' in layout:
        chrome = 'minimal'
    elif headKind == 'serif':
        chrome = 'masthead'
    elif dark:
        chrome = 'bar'
    else:
        chrome = 'rule'

    if accentLum > 0.62:
        tableHead = 'ink' if dark else 'tint'
    elif dark:
        tableHead = 'ink'
    elif headKind == 'serif':
        tableHead = 'tint'
    else:
        tableHead = 'accent'

    return {
        'bg': bg, 'bgGrad': grad if len(grad) == 2 else None,
        'ink': ink, 'inkSoft': muted, 'surface': surface, 'band': band, 'border': border,
        'accent': accent, 'accent2': accent2, 'accentText': accentText, 'accentSoft': accentSoft,
        'onAccent': onAccent, 'onDark': 'FFFFFF' if dark else ink,
        'dark': dark, 'fontHead': headKind, 'fontBody': bodyKind,
        'rounded': rounded, 'radius': round(min(radius, 0.2), 3),
        'cover': cover, 'chrome': chrome, 'tableHead': tableHead,
    }


def fontLabel(tokens, meta):
    """카드에 보여 줄 원래 서체 이름."""
    ty = tokens.get('type') or {}
    fams = ty.get('families')
    names = []
    if isinstance(fams, dict):
        for k, v in fams.items():
            if 'substitution' in k.lower():
                continue
            if isinstance(v, str):
                names.append(v.split('(')[0].strip())
            elif isinstance(v, dict) and isinstance(v.get('family'), str):
                names.append(v['family'])
    for f in (meta.get('fonts') or []):
        if isinstance(f, dict) and f.get('name'):
            names.append(f['name'])
    uniq = []
    for n in names:
        if n and n not in uniq:
            uniq.append(n)
    return ' · '.join(uniq[:3])


def main():
    manifest = json.load(open(os.path.join(SRC, 'manifest.json'), encoding='utf-8'))
    os.makedirs(OUT_THUMB, exist_ok=True)
    packs = []
    missing = []
    for entry in manifest:
        slug = entry['slug']
        pdir = os.path.join(SRC, 'packs', slug)
        tokens = json.load(open(os.path.join(pdir, 'tokens.json'), encoding='utf-8'))
        meta = yaml.safe_load(open(os.path.join(pdir, 'meta.yaml'), encoding='utf-8'))
        th = resolve(tokens, meta)
        group = GROUP_OF.get(slug)
        if not group:
            missing.append(slug)
            group = 'exec'
        # 썸네일 640px
        src = os.path.join(SRC, 'thumbs', slug + '.webp')
        dst = os.path.join(OUT_THUMB, slug + '.webp')
        if os.path.exists(src):
            im = Image.open(src).convert('RGB')
            w, h = im.size
            im = im.resize((THUMB_W, round(THUMB_W * h / w)), Image.LANCZOS)
            im.save(dst, 'WEBP', quality=74, method=5)
        elif not os.path.exists(dst):
            missing.append(slug + ' (thumb)')
        name = entry.get('display_name') or meta.get('display_name') or slug
        packs.append({
            'id': slug,
            'name': name,
            'family': entry.get('family') or meta.get('family'),
            'group': group,
            'summary': entry.get('summary') or meta.get('summary') or '',
            'axes': entry.get('axes') or {},
            'slides': entry.get('slide_count') or meta.get('template_slides') or 20,
            'mode': 'dark' if th['dark'] else 'light',
            'palette': {
                'bg': th['bg'], 'bgGrad': th['bgGrad'], 'ink': th['ink'], 'inkSoft': th['inkSoft'],
                'surface': th['surface'], 'band': th['band'], 'border': th['border'],
                'accent': th['accent'], 'accent2': th['accent2'], 'accentText': th['accentText'],
                'accentSoft': th['accentSoft'], 'onAccent': th['onAccent'], 'onDark': th['onDark'],
            },
            'font': {
                'head': th['fontHead'], 'body': th['fontBody'],
                'label': fontLabel(tokens, meta),
            },
            'style': {
                'cover': th['cover'], 'chrome': th['chrome'], 'tableHead': th['tableHead'],
                'rounded': th['rounded'], 'radius': th['radius'],
            },
            'thumb': 'assets/packs/' + slug + '.webp',
            'recommended': slug in RECOMMENDED,
            'tier': entry.get('category') or 'standard',
        })

    assert len(packs) == 60, 'PPT 팩은 60개여야 합니다: %d' % len(packs)
    if missing:
        print('!! 누락:', missing, file=sys.stderr)

    data = {
        'version': 'design-diversity catalog v2 (2026-11-29)',
        'source': SOURCE,
        'groups': [{'id': g, 'label': l} for g, l in GROUPS],
        'default': DEFAULT_PACK,
        'count': len(packs),
        'packs': packs,
    }
    body = json.dumps(data, ensure_ascii=False, indent=1, separators=(',', ': '))
    header = (
        '/* ==========================================================================\n'
        '   AI TEAM COMMAND · design-packs.js  (자동 생성 — 직접 고치지 말 것)\n'
        '   60종 PPT 디자인 팩 = epoko77-ai/design-diversity catalog v2 의 track=ppt 전체\n'
        '   원본: https://github.com/epoko77-ai/design-diversity (MIT — 명세·토큰)\n'
        '   생성: python3 tools/build-design-packs.py\n'
        '   ========================================================================== */\n'
    )
    with open(OUT_JS, 'w', encoding='utf-8') as f:
        f.write(header + 'window.ATC_DESIGN_PACKS = ' + body + ';\n')
    groups = {}
    for p in packs:
        groups[p['group']] = groups.get(p['group'], 0) + 1
    print('packs:', len(packs))
    print('groups:', groups)
    print('thumb bytes:', sum(os.path.getsize(os.path.join(OUT_THUMB, f)) for f in os.listdir(OUT_THUMB)))


if __name__ == '__main__':
    main()
