# -*- coding: utf-8 -*-
"""Renderizador procedural do vídeo de abertura — Premiação Anual PLIN 2026.
Gera quadros 1920x1080 @30fps em numpy/PIL e envia ao ffmpeg."""
import numpy as np, math, json, sys, os, subprocess
from PIL import Image, ImageDraw, ImageFont, ImageFilter

W, H = 1920, 1080
FPS = 30
DUR = 189.0
ASSETS = os.environ.get('PLIN_ASSETS', 'assets')
FD = '/usr/share/fonts/opentype/inter/'

# ---------------------------------------------------------------- utilidades
def clamp(x, a=0.0, b=1.0):
    return a if x < a else b if x > b else x
def sm(x):
    x = clamp(x); return x * x * (3 - 2 * x)
def eoc(x):
    x = clamp(x); return 1 - (1 - x) ** 3
def eio(x):
    x = clamp(x); return 4 * x ** 3 if x < .5 else 1 - (-2 * x + 2) ** 3 / 2
def lerp(a, b, k):
    return a + (b - a) * k
def win(t, a, b, fi=0.7, fo=0.7):
    if t < a or t > b: return 0.0
    i = sm((t - a) / fi) if fi > 0 else 1.0
    o = sm((b - t) / fo) if fo > 0 else 1.0
    return min(i, o)

NAVY = np.array([0.012, 0.025, 0.085], np.float32)
ELEC = (0.16, 0.50, 1.00)
CYAN = (0.40, 0.82, 1.00)
PURP = (0.58, 0.28, 1.00)
WHITE = (1.0, 1.0, 1.0)
GOLD = (1.0, 0.80, 0.42)

def c255(col, op=1.0):
    return tuple(int(clamp(c * op) * 255) for c in col)

_fonts = {}
def F(name, size):
    k = (name, size)
    if k not in _fonts: _fonts[k] = ImageFont.truetype(FD + name + '.otf', size)
    return _fonts[k]

# ---------------------------------------------------------------- narração
VO_START = {'s01': 1.6, 's02': 13.6, 's03': 30.6, 's04': 47.8, 's05': 62.5, 's06': 76.0,
            's07': 93.0, 's08': 107.8, 's09': 114.0, 's10a': 134.6, 's10b': 147.9,
            's10c': 155.9, 's11': 164.6, 's12': 176.0}
META = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'vo', 'meta.json')))
def cue(k, i=0):
    return VO_START[k] + META[k]['parts'][i]

# ---------------------------------------------------------------- fundo
yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
NX = (xx - W / 2) / (W / 2); NY = (yy - H / 2) / (H / 2)
R = np.sqrt(NX ** 2 * 0.75 + NY ** 2)
BASE = (NAVY[None, None, :] * (1.15 - 0.55 * R[..., None]).clip(0.25, 1.2)
        + np.array([0.025, 0.005, 0.05], np.float32) * (0.5 + 0.5 * NY[..., None]).clip(0, 1) * (0.5 + 0.5 * NX[..., None]).clip(0, 1))
VIG = (1.0 - 0.42 * (R ** 2.4)).clip(0.18, 1.0)[..., None].astype(np.float32)
del yy, xx
LW, LH = 240, 135
ly, lx = np.mgrid[0:LH, 0:LW].astype(np.float32)
lx /= LW; ly /= LH
_rng_g = np.random.default_rng(11)
GRAIN = [(_rng_g.standard_normal((H, W, 1)).astype(np.float32) * 0.010) for _ in range(4)]

def up(arr):
    """upscale de camada baixa-resolução float (LH,LW,3) -> (H,W,3)"""
    out = np.empty((H, W, 3), np.float32)
    for c in range(3):
        out[..., c] = np.asarray(Image.fromarray(arr[..., c]).resize((W, H), Image.BILINEAR))
    return out

def glow_layer(t, inten, extra=None):
    L = np.zeros((LH, LW, 3), np.float32)
    blobs = [
        (0.30 + 0.08 * math.sin(t * 0.11), 0.35 + 0.06 * math.cos(t * 0.13), 0.22, ELEC, 0.55),
        (0.74 + 0.07 * math.cos(t * 0.09), 0.62 + 0.07 * math.sin(t * 0.12), 0.25, PURP, 0.50),
        (0.52 + 0.05 * math.sin(t * 0.07 + 1), 0.95, 0.30, PURP, 0.35),
    ]
    if extra: blobs += extra
    for cx, cy, s, col, a in blobs:
        g = np.exp(-(((lx - cx) * 1.78) ** 2 + (ly - cy) ** 2) / (2 * s * s))
        L += g[..., None] * np.array(col, np.float32) * a
    # feixes volumétricos diagonais
    for k, (x0, ang, col) in enumerate([(0.25, 0.35, ELEC), (0.62, -0.30, PURP), (0.85, 0.22, CYAN)]):
        d = (lx - x0 - 0.04 * math.sin(t * 0.2 + k)) * math.cos(ang) + (ly) * math.sin(ang) * 0.6
        beam = np.exp(-(d ** 2) / (2 * 0.018 ** 2)) * (1 - ly) ** 1.5
        L += beam[..., None] * np.array(col, np.float32) * 0.22
    return L * inten

# ---------------------------------------------------------------- partículas
rng = np.random.default_rng(7)
NP = 520
PX = rng.uniform(-1.9, 1.9, NP).astype(np.float32)
PY = rng.uniform(-1.15, 1.15, NP).astype(np.float32)
PZ = rng.uniform(0.0, 1.5, NP).astype(np.float32)
PCI = rng.choice(4, NP, p=[0.38, 0.30, 0.22, 0.10])
PCOL = np.array([ELEC, CYAN, PURP, WHITE], np.float32)[PCI]
PBR = rng.uniform(0.35, 1.0, NP).astype(np.float32)
PPH = rng.uniform(0, 6.28, NP).astype(np.float32)

SPR = {}
def sprite(r):
    r = max(1, int(r))
    if r not in SPR:
        n = r * 4 + 1
        y, x = np.mgrid[-2 * r:2 * r + 1, -2 * r:2 * r + 1].astype(np.float32)
        d2 = x * x + y * y
        g = np.exp(-d2 / (2 * (r * 0.55) ** 2)) + 0.35 * np.exp(-d2 / (2 * (r * 1.2) ** 2))
        SPR[r] = g.astype(np.float32)
    return SPR[r]

def splat(C, x, y, r, col, a):
    if a <= 0.003 or C is None: return
    s = sprite(r); h = s.shape[0] // 2
    xi, yi = int(x), int(y)
    x0, y0, x1, y1 = xi - h, yi - h, xi + h + 1, yi + h + 1
    if x1 <= 0 or y1 <= 0 or x0 >= W or y0 >= H: return
    sx0, sy0 = max(0, -x0), max(0, -y0)
    sx1, sy1 = s.shape[1] - max(0, x1 - W), s.shape[0] - max(0, y1 - H)
    C[max(0, y0):min(H, y1), max(0, x0):min(W, x1)] += s[sy0:sy1, sx0:sx1, None] * (np.array(col, np.float32) * a)

# deslocamento de câmera (integral da velocidade)
def speed(t):
    if t < 9: return 0.03 + 0.05 * sm((t - 3) / 6)
    if t < 113: return 0.07
    if t < 134: return 0.10
    if t < 175: return 0.09
    if t < 181.8: return 0.04
    return 0.16 * math.exp(-(t - 181.8) * 0.6) + 0.04
_ts = np.arange(0, DUR + 1, 1 / FPS)
_cz = np.cumsum([speed(x) / FPS for x in _ts])
def camz(t):
    return float(np.interp(t, _ts, _cz))

def particles(C, t, count=1.0, bright=1.0, attract=0.0, gold=0.0):
    n = int(NP * clamp(count))
    if n <= 0: return
    z = (PZ[:n] - camz(t)) % 1.5 + 0.12
    f = W * 0.32
    sx = W / 2 + PX[:n] / z * f
    sy = H / 2 + PY[:n] / z * f
    if attract > 0:
        k = eio(attract)
        sx = lerp(sx, W / 2, k); sy = lerp(sy, H / 2, k)
    r = np.clip(2.4 / z, 1, 11)
    fade = np.clip((z - 0.12) / 0.25, 0, 1) * np.clip((1.62 - z) / 0.5, 0, 1)
    tw = 0.75 + 0.25 * np.sin(t * 2.2 + PPH[:n])
    a = PBR[:n] * fade * tw * bright * 0.55
    for i in range(n):
        col = PCOL[i]
        if gold > 0 and i % 3 == 0: col = np.array(GOLD, np.float32) * gold + col * (1 - gold)
        splat(C, sx[i], sy[i], r[i], col, float(a[i]))

# ---------------------------------------------------------------- texto
_tcache = {}
class Txt:
    def __init__(self, text, font='InterDisplay-Bold', size=60, col=WHITE, track=0, glow=0.55, gcol=ELEC):
        f = F(font, size)
        widths = [f.getlength(ch) for ch in text]
        tw = int(sum(widths) + track * max(0, len(text) - 1))
        asc, desc = f.getmetrics()
        pad = int(size * 0.6)
        w, h = tw + 2 * pad, asc + desc + 2 * pad
        im = Image.new('L', (w, h), 0)
        d = ImageDraw.Draw(im)
        x = pad
        for ch, cw in zip(text, widths):
            d.text((x, pad), ch, font=f, fill=255)
            x += cw + track
        a = np.asarray(im, np.float32) / 255
        g = np.asarray(im.filter(ImageFilter.GaussianBlur(size * 0.28)), np.float32) / 255
        self.a = a; self.w = w; self.h = h
        self.col = np.array(col, np.float32)
        self.glow = (g[..., None] * np.array(gcol, np.float32) * glow * 1.6).astype(np.float32)
        self.cy_off = (asc - desc) / 2 + pad - (asc + desc) / 2  # centro óptico aproximado

    def draw(self, C, cx, cy, op=1.0, reveal=1.0, anchor='c'):
        if op <= 0.003 or C is None: return
        x0 = int(cx - self.w / 2)
        y0 = int(cy - self.h / 2)
        a = self.a; g = self.glow
        if reveal < 1.0:
            ramp = np.clip((np.arange(self.w, dtype=np.float32) / self.w - reveal * 1.25 + 0.25) / -0.25, 0, 1)
            a = a * ramp[None, :]; g = g * ramp[None, :, None]
        X0, Y0 = max(0, x0), max(0, y0)
        X1, Y1 = min(W, x0 + self.w), min(H, y0 + self.h)
        if X1 <= X0 or Y1 <= Y0: return
        aa = a[Y0 - y0:Y1 - y0, X0 - x0:X1 - x0, None] * op
        reg = C[Y0:Y1, X0:X1]
        reg *= (1 - aa)
        reg += aa * self.col + g[Y0 - y0:Y1 - y0, X0 - x0:X1 - x0] * op

def T(text, font='InterDisplay-Bold', size=60, col=WHITE, track=0, glow=0.55, gcol=ELEC):
    k = (text, font, size, tuple(col), track, glow, tuple(gcol))
    if k not in _tcache: _tcache[k] = Txt(text, font, size, col, track, glow, gcol)
    return _tcache[k]

def title(C, text, cx, cy, t, a, b, size=60, font='InterDisplay-Bold', col=WHITE, track=2, rise=18, glow=0.55, gcol=ELEC, fo=0.6):
    op = win(t, a, b, 0.6, fo)
    if op <= 0: return
    rv = eoc((t - a) / 0.9)
    T(text, font, size, col, track, glow, gcol).draw(C, cx, cy + rise * (1 - eoc((t - a) / 0.9)), op, rv)

def shade(C, y0, y1, op):
    """faixa escura suave para leitura de textos"""
    if op <= 0 or C is None: return
    y = np.arange(y0, y1, dtype=np.float32)
    k = np.sin(np.pi * (y - y0) / (y1 - y0)) ** 0.6
    C[int(y0):int(y1)] *= (1 - 0.55 * op * k)[:, None, None]

# ---------------------------------------------------------------- fotos
_pcache = {}; _pres = {}
def photo_img(name):
    if name not in _pcache:
        _pcache[name] = Image.open(os.path.join(ASSETS, name)).convert('RGB')
    return _pcache[name]

def photo(C, LD, name, cx, cy, bw, bh, op, zoom=1.0, frame=True, fcol=CYAN):
    if op <= 0.003: return
    im = photo_img(name)
    s = min(bw / im.width, bh / im.height) * zoom
    w, h = max(2, int(im.width * s)), max(2, int(im.height * s))
    x0, y0 = int(cx - w / 2), int(cy - h / 2)
    if C is None:
        if frame and LD is not None:
            m = 7; c = c255(fcol, 0.75 * op); L = 46
            bx0, by0, bx1, by1 = x0 - m, y0 - m, x0 + w + m, y0 + h + m
            LD.rectangle([bx0, by0, bx1, by1], outline=c255(fcol, 0.28 * op), width=1)
            for (px, py, dx, dy) in [(bx0, by0, 1, 1), (bx1, by0, -1, 1), (bx0, by1, 1, -1), (bx1, by1, -1, -1)]:
                LD.line([(px, py), (px + dx * L, py)], fill=c, width=3)
                LD.line([(px, py), (px, py + dy * L)], fill=c, width=3)
        return
    k = (name, w, h)
    if k not in _pres:
        if len(_pres) > 40: _pres.clear()
        _pres[k] = np.asarray(im.resize((w, h), Image.LANCZOS), np.float32) / 255
    P = _pres[k]
    X0, Y0, X1, Y1 = max(0, x0), max(0, y0), min(W, x0 + w), min(H, y0 + h)
    if X1 <= X0 or Y1 <= Y0: return
    reg = C[Y0:Y1, X0:X1]
    reg *= (1 - op)
    reg += P[Y0 - y0:Y1 - y0, X0 - x0:X1 - x0] * op

# ---------------------------------------------------------------- formas
def bulb(LD, cx, cy, s, op, col=CYAN, fil=1.0):
    """lâmpada estilizada em traço (ícone conceitual)"""
    if op <= 0: return
    c = c255(col, op); w = max(2, int(s * 0.07))
    r = s * 0.42
    LD.arc([cx - r, cy - r - s * 0.15, cx + r, cy + r - s * 0.15], 140, 400, fill=c, width=w)
    a1 = math.radians(140); a2 = math.radians(40)
    p1 = (cx + r * math.cos(a1), cy - s * 0.15 + r * math.sin(a1))
    p2 = (cx + r * math.cos(a2), cy - s * 0.15 + r * math.sin(a2))
    LD.line([p1, (cx - s * 0.17, cy + s * 0.42)], fill=c, width=w)
    LD.line([p2, (cx + s * 0.17, cy + s * 0.42)], fill=c, width=w)
    for k in range(3):
        yk = cy + s * (0.47 + 0.1 * k); wk = s * (0.17 - 0.03 * k)
        LD.line([(cx - wk, yk), (cx + wk, yk)], fill=c, width=w)
    if fil > 0:
        cf = c255(WHITE, op * fil)
        LD.line([(cx - s * 0.12, cy + s * 0.05), (cx - s * 0.06, cy - s * 0.12), (cx, cy + s * 0.02),
                 (cx + s * 0.06, cy - s * 0.12), (cx + s * 0.12, cy + s * 0.05)], fill=cf, width=max(2, w - 1))

def ring(LD, cx, cy, r, op, col=CYAN, width=2, start=0, extent=360):
    if op <= 0 or r <= 1: return
    LD.arc([cx - r, cy - r, cx + r, cy + r], start, start + extent, fill=c255(col, op), width=width)

def node(C, LD, x, y, op, r=6, col=CYAN, halo=True):
    if op <= 0: return
    splat(C, x, y, r * 2.2, col, 0.9 * op)
    splat(C, x, y, max(1, r * 0.8), WHITE, 0.7 * op)
    if halo: ring(LD, x, y, r * 2.6, 0.35 * op, col, 1)

def link(LD, p, q, op, col=ELEC, w=1, prog=1.0):
    if op <= 0 or prog <= 0: return
    q2 = (lerp(p[0], q[0], prog), lerp(p[1], q[1], prog))
    LD.line([p, q2], fill=c255(col, op), width=w)

def waves(LD, t, op, y0=820, amp=40, rows=9, col=ELEC, spread=1.0):
    if op <= 0: return
    for j in range(rows):
        k = j / max(1, rows - 1)
        yb = y0 + k * 220 * spread
        a = amp * (0.35 + 0.65 * k)
        pts = []
        for i in range(0, W + 40, 24):
            x = i
            y = yb + a * math.sin(i * 0.0042 + t * 0.9 + j * 0.55) + a * 0.5 * math.sin(i * 0.011 - t * 0.6 + j)
            pts.append((x, y))
        cc = tuple(lerp(c, p, k) for c, p in zip(col, PURP))
        LD.line(pts, fill=c255(cc, op * (0.20 + 0.45 * (1 - k))), width=2 if k < 0.5 else 1)

def icon(LD, kind, cx, cy, s, op, col=CYAN):
    if op <= 0: return
    c = c255(col, op); w = 3
    if kind == 'gear':
        ring(LD, cx, cy, s * 0.32, op, col, w)
        ring(LD, cx, cy, s * 0.12, op, col, w)
        for k in range(8):
            a = k * math.pi / 4
            LD.line([(cx + s * 0.32 * math.cos(a), cy + s * 0.32 * math.sin(a)), (cx + s * 0.46 * math.cos(a), cy + s * 0.46 * math.sin(a))], fill=c, width=w + 3)
    elif kind == 'flask':
        LD.line([(cx - s * .12, cy - s * .42), (cx - s * .12, cy - s * .1), (cx - s * .38, cy + s * .4), (cx + s * .38, cy + s * .4), (cx + s * .12, cy - s * .1), (cx + s * .12, cy - s * .42)], fill=c, width=w)
        LD.line([(cx - s * .2, cy - s * .42), (cx + s * .2, cy - s * .42)], fill=c, width=w)
        LD.line([(cx - s * .26, cy + s * .2), (cx + s * .26, cy + s * .2)], fill=c, width=w)
    elif kind == 'check':
        ring(LD, cx, cy, s * 0.4, op, col, w)
        LD.line([(cx - s * .2, cy), (cx - s * .05, cy + s * .16), (cx + s * .22, cy - s * .15)], fill=c, width=w + 2)
    elif kind == 'chip':
        LD.rectangle([cx - s * .26, cy - s * .26, cx + s * .26, cy + s * .26], outline=c, width=w)
        LD.rectangle([cx - s * .1, cy - s * .1, cx + s * .1, cy + s * .1], outline=c, width=w)
        for k in (-0.14, 0, 0.14):
            for (dx, dy) in [(0, -1), (0, 1)]:
                LD.line([(cx + k * s, cy + dy * s * .26), (cx + k * s, cy + dy * s * .4)], fill=c, width=w)
            LD.line([(cx - s * .26, cy + k * s), (cx - s * .4, cy + k * s)], fill=c, width=w)
            LD.line([(cx + s * .26, cy + k * s), (cx + s * .4, cy + k * s)], fill=c, width=w)
    elif kind == 'doc':
        LD.rectangle([cx - s * .28, cy - s * .38, cx + s * .28, cy + s * .38], outline=c, width=w)
        for k in range(4):
            LD.line([(cx - s * .16, cy - s * .2 + k * s * .13), (cx + s * .16, cy - s * .2 + k * s * .13)], fill=c, width=w - 1)
    elif kind == 'chart':
        for k, hh in enumerate([.2, .35, .5, .7]):
            x = cx - s * .3 + k * s * .2
            LD.rectangle([x - s * .06, cy + s * .38 - hh * s, x + s * .06, cy + s * .38], outline=c, width=w - 1)
        LD.line([(cx - s * .38, cy + s * .05), (cx - s * .1, cy - s * .1), (cx + s * .05, cy - s * .02), (cx + s * .36, cy - s * .38)], fill=c, width=w)
    elif kind == 'mic':
        LD.rounded_rectangle([cx - s * .14, cy - s * .42, cx + s * .14, cy + s * .08], radius=int(s * .14), outline=c, width=w)
        LD.arc([cx - s * .26, cy - s * .3, cx + s * .26, cy + s * .22], 0, 180, fill=c, width=w)
        LD.line([(cx, cy + s * .22), (cx, cy + s * .4)], fill=c, width=w)
        LD.line([(cx - s * .16, cy + s * .4), (cx + s * .16, cy + s * .4)], fill=c, width=w)

def logo(C, LD, cx, cy, op, t, scale=1.0):
    """Marca PLIN — versão provisória (substituir pela logomarca oficial)."""
    if op <= 0: return
    bulb(LD, cx - 250 * scale, cy - 8 * scale, 150 * scale, op, CYAN, 1.0)
    splat(C, cx - 250 * scale, cy - 30 * scale, 26 * scale, ELEC, 0.55 * op)
    T('PLIN', 'InterDisplay-Black', int(170 * scale), WHITE, int(14 * scale), 0.8, ELEC).draw(C, cx + 70 * scale, cy, op)

# ---------------------------------------------------------------- cenas
def S01(C, LD, t):
    # 0–13 nascimento de uma ideia
    k = sm((t - 0.3) / 1.6)
    pulse = 1 + 0.25 * math.sin(t * 3.0)
    splat(C, W / 2, H / 2, 6 + 3 * pulse + 10 * sm((t - 1) / 4), CYAN, 0.9 * k * (1 - sm((t - 8.6) / 0.8)))
    splat(C, W / 2, H / 2, 3, WHITE, 0.9 * k * (1 - sm((t - 8.6) / 0.8)))
    # rede crescendo a partir do centro
    nodes = NET1
    grow = sm((t - 2.2) / 5.5)
    op_net = win(t, 2.0, 13.2, 1.0, 1.2)
    for i, (x, y, d) in enumerate(nodes):
        if d / 1.0 > grow: continue
        local = clamp((grow - d) / 0.12)
        px = W / 2 + (x - W / 2) * (1 + 0.15 * sm((t - 6) / 7)); py = H / 2 + (y - H / 2) * (1 + 0.15 * sm((t - 6) / 7))
        link(LD, (W / 2, H / 2) if i < 6 else NET1P[NET1PAR[i]](t), (px, py), 0.35 * op_net * local, ELEC if i % 2 else PURP, 1, local)
        node(C, LD, px, py, op_net * local, 3 + (i % 3), CYAN if i % 2 else PURP, False)
    waves(LD, t, win(t, 5.5, 13.5, 2.0, 1.0) * 0.9, 820, 38)
    title(C, 'QUANDO A INOVAÇÃO GANHA FORÇA,', W / 2, 470, t, 1.9, 7.4, 58, track=3)
    title(C, 'A TRANSFORMAÇÃO ACONTECE.', W / 2, 550, t, 2.6, 7.4, 58, track=3, gcol=PURP)
    # revelação da marca
    if t > 8.6:
        lop = win(t, 8.9, 13.3, 0.9, 0.6)
        flash = math.exp(-max(0, t - 8.9) * 3.0) * 0.6
        splat(C, W / 2, H / 2, 60, ELEC, flash)
        logo(C, LD, W / 2, 470, lop, t)
        title(C, 'PREMIAÇÃO ANUAL PLIN 2026', W / 2, 640, t, 10.0, 13.3, 40, 'InterDisplay-SemiBold', CYAN, 10, 10)

def _net1():
    r = np.random.default_rng(3); pts = []
    for i in range(60):
        a = r.uniform(0, 6.283); rr = r.uniform(90, 820) * (1 if i >= 6 else 0.35)
        pts.append((W / 2 + rr * math.cos(a) * 1.15, H / 2 + rr * math.sin(a) * 0.62, rr / 900))
    pts.sort(key=lambda p: p[2])
    return pts
NET1 = _net1()
NET1PAR = {}
for i in range(len(NET1)):
    if i >= 6:
        best = min(range(i), key=lambda j: (NET1[j][0] - NET1[i][0]) ** 2 + (NET1[j][1] - NET1[i][1]) ** 2)
        NET1PAR[i] = best
def _mk(j):
    def f(t):
        x, y, d = NET1[j]
        g = 1 + 0.15 * sm((t - 6) / 7)
        return (W / 2 + (x - W / 2) * g, H / 2 + (y - H / 2) * g)
    return f
NET1P = {j: _mk(j) for j in range(len(NET1))}

SECT = [('gear', 'INDÚSTRIA', -0.82, -0.52), ('flask', 'PESQUISA', 0.0, -0.78), ('check', 'QUALIDADE', 0.82, -0.52),
        ('chip', 'TECNOLOGIA', 0.84, 0.50), ('doc', 'ADMINISTRATIVO', 0.0, 0.80), ('chart', 'COMERCIAL', -0.84, 0.50)]
def S02(C, LD, t):
    # 13–30 propósito: setores conectados
    u = t - 13
    op = win(t, 13.0, 30.4, 0.8, 0.9)
    center = (W / 2, H / 2)
    pos = []
    for i, (ic, lab, x, y) in enumerate(SECT):
        a = 0.04 * math.sin(u * 0.4 + i)
        px = W / 2 + x * 760 + 18 * math.sin(u * 0.5 + i); py = H / 2 + y * 380 + 12 * math.cos(u * 0.45 + i)
        pos.append((px, py))
        k = sm((t - (16.5 + i * 0.9)) / 0.8) * op
        link(LD, center, (px, py), 0.35 * k, ELEC if i % 2 else PURP, 2, sm((t - (16.5 + i * 0.9)) / 1.0))
        ring(LD, px, py, 58, 0.6 * k, CYAN, 2)
        ring(LD, px, py, 70, 0.3 * k, PURP, 1, (u * 40 + i * 60) % 360, 230)
        icon(LD, ic, px, py, 70, 0.95 * k)
        splat(C, px, py, 40, ELEC, 0.18 * k)
        T(lab, 'Inter-SemiBold', 22, (0.75, 0.85, 1.0), 4, 0.3).draw(C, px, py + 100, k * 0.9)
    for i in range(6):
        link(LD, pos[i], pos[(i + 1) % 6], 0.18 * sm((t - 22) / 2) * op, CYAN, 1)
    # pulsos viajando nas conexões
    for i in range(6):
        ph = ((u * 0.45 + i * 0.37) % 1.0)
        if t > 18 + i:
            splat(C, lerp(center[0], pos[i][0], ph), lerp(center[1], pos[i][1], ph), 5, WHITE, 0.6 * op)
    title(C, 'TUDO COMEÇA COM UMA IDEIA.', W / 2, 540, t, 13.0, cue('s02', 1) - 0.1, 58, track=3)
    title(C, 'PLIN — PROGRAMA LIVRE PARA NOVAS IDEIAS', W / 2, 500, t, cue('s02', 1), 30.0, 54, track=3)
    title(C, 'INOVAÇÃO  |  MELHORIA CONTÍNUA  |  TRANSFORMAÇÃO', W / 2, 590, t, cue('s02', 2) + 0.4, 30.0, 34, 'InterDisplay-SemiBold', CYAN, 5, gcol=PURP)

ROLES = ['AUTORES', 'AVALIADORES', 'IMPLANTADORES', 'GUARDIÕES E EMBAIXADORES', 'GESTORES E LIDERANÇAS', 'EQUIPES']
ROLE_T = [cue('s03', 1), cue('s03', 2), cue('s03', 3), cue('s03', 4), cue('s03', 4) + 1.1, cue('s03', 4) + 2.2]
HUBX = [260 + i * 280 for i in range(6)]
def hub_y(i, u): return 470 + 60 * math.sin(i * 1.1 + 0.6) + 6 * math.sin(u * 0.8 + i)
_r3 = np.random.default_rng(5)
CLUST = [[(_r3.uniform(-110, 110), _r3.uniform(-140, 140)) for _ in range(9)] for _ in range(6)]
def S03(C, LD, t):
    u = t - 30
    op = win(t, 30.0, 47.4, 0.8, 0.8)
    hubs = [(HUBX[i], hub_y(i, u)) for i in range(6)]
    # caminho da jornada
    prog = sm((t - 31.0) / (ROLE_T[5] + 1.0 - 31.0))
    for i in range(5):
        k = clamp(prog * 5 - i)
        link(LD, hubs[i], hubs[i + 1], 0.5 * op, ELEC, 2, k)
    # ideia percorrendo
    seg = prog * 5; i0 = min(4, int(seg)); f = seg - i0
    ix, iy = lerp(hubs[i0][0], hubs[i0 + 1][0], f), lerp(hubs[i0][1], hubs[i0 + 1][1], f)
    splat(C, ix, iy, 14, CYAN, 0.9 * op * (1 - sm((t - 43) / 1)))
    splat(C, ix, iy, 4, WHITE, 1.0 * op * (1 - sm((t - 43) / 1)))
    final = sm((t - cue('s03', 5)) / 1.2)
    for i in range(6):
        on = sm((t - ROLE_T[i] + 0.2) / 0.6)
        hx, hy = hubs[i]
        lvl = (0.25 + 0.75 * on) * op
        node(C, LD, hx, hy, lvl, 9, CYAN if i % 2 == 0 else PURP)
        ring(LD, hx, hy, 34 + 6 * math.sin(u * 2 + i), 0.5 * on * op, CYAN, 2, (u * 50 + i * 40) % 360, 260)
        for j, (dx, dy) in enumerate(CLUST[i]):
            px, py = hx + dx * 0.9, hy + dy * 0.75 + 30
            kk = clamp(on * 9 - j) * op
            link(LD, (hx, hy), (px, py), 0.22 * kk + 0.12 * final * op, ELEC, 1)
            node(C, None, px, py, 0.55 * kk + 0.25 * final * op, 3, PURP if j % 2 else CYAN, False)
        lab = ROLES[i].replace(' E ', ' E\n')
        for li, ln in enumerate(lab.split('\n')):
            T(ln, 'Inter-SemiBold', 21, (0.8, 0.88, 1.0), 3, 0.25).draw(C, hx, hy + 150 + li * 28, on * op * (1 - 0.4 * final))
    # cruzamentos (todas as contribuições conectadas)
    if final > 0:
        for i in range(6):
            for j in range(i + 2, 6, 2):
                LD.line([hubs[i], hubs[j]], fill=c255(PURP, 0.22 * final * op), width=1)
    # papel atual em destaque
    for i in range(6):
        b = ROLE_T[i + 1] if i < 5 else cue('s03', 5)
        title(C, ROLES[i], W / 2, 880, t, ROLE_T[i] - 0.1, b - 0.05, 60, track=6, rise=12, fo=0.3)
    title(C, 'PESSOAS QUE TRANSFORMAM.', W / 2, 880, t, cue('s03', 5) + 0.2, 47.3, 70, 'InterDisplay-ExtraBold', track=5, gcol=PURP)

PILL = [('OPERAÇÕES',), ('P&D & QUALIDADE', 'CORPORATIVO | MARKETING'), ('P&D HYNOVA',), ('COMERCIAL',)]
PILX = [330, 750, 1170, 1590]
def S04(C, LD, t):
    # 47–62 Guardiões — composição conceitual (reservada para a imagem oficial)
    op = win(t, 47.0, 62.6, 0.8, 0.8)
    u = t - 47
    mv = sm((t - 61.6) / 1.4)  # pilares sobem para a cena seguinte
    title(C, 'GUARDIÕES DO PLIN', W / 2, 160, t, 47.3, 62.0, 64, 'InterDisplay-ExtraBold', track=8)
    band = sm((t - 51.5) / 1.5) * op
    by = 820
    LD.line([(PILX[0] - 140, by), (PILX[-1] + 140, by)], fill=c255(CYAN, 0.65 * band), width=3)
    LD.line([(PILX[0] - 140, by + 10), (PILX[-1] + 140, by + 10)], fill=c255(PURP, 0.35 * band), width=1)
    T('EQUIPE TRANSVERSAL', 'Inter-SemiBold', 26, CYAN, 8, 0.4).draw(C, W / 2, by + 48, band)
    for i, x in enumerate(PILX):
        k = sm((t - (48.6 + i * 0.6)) / 0.8) * op
        y = 470
        ring(LD, x, y, 92, 0.65 * k, CYAN, 3)
        ring(LD, x, y, 108, 0.35 * k, PURP, 2, (u * 35 + i * 90) % 360, 200)
        splat(C, x, y, 70, ELEC, 0.25 * k)
        for j in range(8):
            a = j / 8 * 6.283 + u * 0.25 + i
            node(C, None, x + 60 * math.cos(a), y + 60 * math.sin(a), 0.6 * k, 3, CYAN if j % 2 else PURP, False)
        node(C, LD, x, y, k, 8, WHITE)
        link(LD, (x, y + 108), (x, by), 0.4 * band, ELEC, 2)
        for li, ln in enumerate(PILL[i]):
            T(ln, 'InterDisplay-Bold' if li == 0 else 'Inter-Medium', 30 if li == 0 else 22, WHITE if li == 0 else (0.75, 0.85, 1.0), 3, 0.4).draw(C, x, 625 + li * 36, k)

def S05(C, LD, t):
    # 62–75.5 Embaixadores: dos pilares para as equipes
    op = win(t, 62.0, 75.8, 0.8, 0.8)
    u = t - 62
    hl = sm((t - cue('s05', 1)) / 0.8)
    title(C, 'EMBAIXADORES PLIN', W / 2, 130, t, 62.4, 75.4, 64, 'InterDisplay-ExtraBold', track=8)
    title(C, 'P&D E QUALIDADE', W / 2, 205, t, cue('s05', 1), 75.4, 34, 'InterDisplay-SemiBold', CYAN, 10, gcol=PURP)
    title(C, 'MAIS PROXIMIDADE. MAIS PARTICIPAÇÃO.', W / 2, 975, t, 65.0, 75.4, 46, track=4)
    for i, x in enumerate(PILX):
        y = 340
        dim = 1 - 0.65 * hl if i != 1 else 1 + 0.3 * hl
        k = sm((t - 62.2) / 0.8) * op * dim
        ring(LD, x, y, 46, 0.6 * k, CYAN, 2)
        node(C, LD, x, y, min(1, k), 7, CYAN)
        T(PILL[i][0], 'Inter-SemiBold', 20, (0.75, 0.85, 1.0), 3, 0.3).draw(C, x, y - 78, min(1, k) * 0.9)
        for c in range(3):
            cx = x + (c - 1) * 130; cy = 690 + 40 * ((c + i) % 2)
            g = sm((t - (63.5 + i * 0.35 + c * 0.25)) / 0.8) * op * dim
            amb = (cx, cy - 70)
            link(LD, (x, y + 46), amb, 0.45 * g, ELEC, 2, sm((t - (63.3 + i * 0.35 + c * 0.25)) / 0.6))
            node(C, LD, amb[0], amb[1], min(1, g), 6, PURP if i != 1 else CYAN)
            for j in range(6):
                a = j / 6 * 6.283 + u * 0.4 + c
                px, py = cx + 48 * math.cos(a), cy + 30 + 34 * math.sin(a)
                link(LD, amb, (px, py), 0.18 * g, CYAN, 1)
                node(C, None, px, py, 0.5 * min(1, g), 3, CYAN if j % 2 else WHITE, False)
            if i == 1 and hl > 0:
                ring(LD, cx, cy + 30, 70 + 6 * math.sin(u * 3 + c), 0.5 * hl * op, CYAN, 2)

JOR = [  # (inicio, fim, [fotos])
    (75.5, 79.3, ['img08.jpg']),
    (79.0, 82.3, ['img06.jpg']),
    (82.0, 85.3, ['img15.jpg', 'img16.jpg']),
    (85.0, 88.3, ['img11.jpg']),
    (88.0, 92.6, ['img13.jpg', 'img17.jpg']),
]
def S06(C, LD, t):
    for a, b, ph in JOR:
        op = win(t, a, b, 0.5, 0.5)
        if op <= 0: continue
        p = (t - a) / (b - a)
        dx = 30 * (p - 0.5)
        if len(ph) == 1:
            photo(C, LD, ph[0], W / 2 + dx, 455, 1400, 790, op, 1.0 + 0.035 * p)
        else:
            photo(C, LD, ph[0], W / 2 - 330 + dx, 455, 620, 790, op, 1.0 + 0.035 * p)
            photo(C, LD, ph[1], W / 2 + 330 - dx, 455, 620, 790, op, 1.0 + 0.035 * (1 - p))
        splat(C, W / 2 + (p - 0.5) * 1600, 80, 40, CYAN, 0.25 * op)
    title(C, 'JORNADA DA INOVAÇÃO', W / 2, 965, t, 75.7, 82.2, 58, 'InterDisplay-ExtraBold', track=8)
    title(C, 'INOVAÇÃO QUE INSPIRA', W / 2, 965, t, 82.3, 87.9, 54, track=6, gcol=PURP)
    title(C, 'CONECTAR. EXPERIMENTAR. TRANSFORMAR.', W / 2, 965, t, 88.0, 92.4, 48, track=4)

def S07(C, LD, t):
    # 92.5–107.5 campanhas (animações conceituais)
    # 1) Onde o custo se esconde
    a, b = 92.5, 97.3
    op = win(t, a, b, 0.6, 0.5)
    if op > 0:
        u = t - a
        title(C, 'ONDE O CUSTO SE ESCONDE', W / 2, 175, t, a + 0.1, b, 62, 'InterDisplay-ExtraBold', track=5)
        title(C, 'Identificando oportunidades.', W / 2, 250, t, a + 0.5, b, 34, 'Inter-Medium', CYAN, 2)
        scan = 220 + (u / 3.6) * 900
        for gx in range(7):
            for gy in range(4):
                x = 220 + gx * 130; y = 420 + gy * 130
                LD.rectangle([x - 50, y - 40, x + 50, y + 40], outline=c255(ELEC, 0.28 * op), width=1)
                hidden = (gx * 3 + gy * 5) % 4 == 0
                if hidden:
                    rv = sm((scan - x) / 60)
                    ring(LD, x, y, 22, 0.9 * rv * op, GOLD, 2)
                    splat(C, x, y, 16, GOLD, 0.45 * rv * op)
                    splat(C, x, y, 3, WHITE, 0.8 * rv * op)
        if scan < 1150:
            LD.line([(scan, 360), (scan, 900)], fill=c255(CYAN, 0.9 * op), width=3)
            splat(C, scan, 630, 60, CYAN, 0.25 * op)
        # gráfico: despesas caem, eficiência sobe
        gx0, gy0 = 1240, 880
        for k in range(5):
            hb = 360 * (1 - 0.15 * k) * sm((u - 0.8 - k * 0.25) / 0.6)
            LD.rectangle([gx0 + k * 100, gy0 - hb, gx0 + k * 100 + 60, gy0], outline=c255(PURP, 0.8 * op), width=2)
        pts = [(gx0 + 30 + k * 100, gy0 - 120 - k * 60) for k in range(5)]
        pr = sm((u - 2.0) / 1.4)
        if pr > 0:
            n = 1 + pr * 4; i0 = int(min(3, n - 1)); f = n - 1 - i0
            seg = pts[:i0 + 1] + [(lerp(pts[i0][0], pts[min(4, i0 + 1)][0], f), lerp(pts[i0][1], pts[min(4, i0 + 1)][1], f))]
            LD.line(seg, fill=c255(CYAN, op), width=4)
            splat(C, seg[-1][0], seg[-1][1], 12, CYAN, 0.8 * op)
        LD.line([(gx0 - 20, gy0), (gx0 + 500, gy0)], fill=c255(WHITE, 0.4 * op), width=2)
    # 2) Replique uma ideia
    a, b = 97.0, 101.8
    op = win(t, a, b, 0.6, 0.5)
    if op > 0:
        u = t - a
        title(C, 'REPLIQUE UMA IDEIA', W / 2, 175, t, a + 0.1, b, 62, 'InterDisplay-ExtraBold', track=5)
        title(C, 'Multiplicando boas práticas.', W / 2, 250, t, a + 0.5, b, 34, 'Inter-Medium', CYAN, 2)
        cx, cy = W / 2, 620
        bulb(LD, cx, cy, 150, op, CYAN, 1)
        splat(C, cx, cy - 25, 50, ELEC, 0.5 * op)
        for i in range(8):
            ang = i / 8 * 6.283 - 1.57
            k = sm((u - 0.8 - i * 0.12) / 0.7)
            px, py = cx + 430 * math.cos(ang) * k, cy + 270 * math.sin(ang) * k
            link(LD, (cx, cy), (px, py), 0.35 * op * k, ELEC, 2)
            bulb(LD, px, py, 64, op * k, CYAN if i % 2 else PURP, 1)
            splat(C, px, py - 10, 22, ELEC if i % 2 else PURP, 0.4 * op * k)
            for j in (-1, 1):
                k2 = sm((u - 2.2 - i * 0.08) / 0.6)
                qx = px + (px - cx) * 0.35 * k2 + j * 50 * k2 * math.sin(ang)
                qy = py + (py - cy) * 0.35 * k2 - j * 50 * k2 * math.cos(ang)
                if k2 > 0:
                    link(LD, (px, py), (qx, qy), 0.25 * op * k2, PURP, 1)
                    bulb(LD, qx, qy, 30, op * k2 * 0.9, CYAN, 0)
    # 3) Ideias livres
    a, b = 101.5, 107.7
    op = win(t, a, b, 0.6, 0.6)
    if op > 0:
        u = t - a
        title(C, 'IDEIAS LIVRES', W / 2, 175, t, a + 0.1, b, 62, 'InterDisplay-ExtraBold', track=5)
        title(C, 'Transformando possibilidades em soluções.', W / 2, 250, t, a + 0.5, b, 34, 'Inter-Medium', CYAN, 2)
        cx, cy = W / 2, 640
        conv = sm((u - 0.3) / 3.0)
        r7 = np.random.default_rng(9)
        for i in range(70):
            ang = r7.uniform(0, 6.283); dist = r7.uniform(300, 900)
            sp = r7.uniform(0.8, 1.2)
            k = clamp(conv * sp)
            d = dist * (1 - k) + 18
            px, py = cx + d * math.cos(ang + u * 0.15), cy + d * 0.55 * math.sin(ang + u * 0.15)
            col = (CYAN, PURP, ELEC, WHITE)[i % 4]
            splat(C, px, py, 4, col, 0.7 * op)
            if k < 0.98:
                d2 = d + 60
                LD.line([(px, py), (cx + d2 * math.cos(ang + u * 0.15), cy + d2 * 0.55 * math.sin(ang + u * 0.15))], fill=c255(col, 0.3 * op), width=1)
        core = sm((u - 2.8) / 0.8)
        splat(C, cx, cy, 30 + 20 * core, CYAN, (0.3 + 0.6 * core) * op)
        if core > 0:
            for k in range(3):
                rr = ((u - 3.2) * 260 + k * 110) % 420
                ring(LD, cx, cy, rr, op * 0.6 * (1 - rr / 420) * core, CYAN if k % 2 else PURP, 2)

def S08(C, LD, t):
    a, b = 107.5, 113.2
    op = win(t, a, b, 0.5, 0.6)
    if op <= 0: return
    u = t - a
    photo(C, LD, 'img00.jpg', 1240, 540, 1020, 640, op, 1.0 + 0.03 * u / 5.7)
    icon(LD, 'mic', 330, 330, 120, op, CYAN)
    for i in range(26):
        x = 160 + i * 22
        h = (18 + 70 * abs(math.sin(u * 5.3 + i * 0.7) * math.sin(u * 2.1 + i * 0.31))) * op
        LD.line([(x, 640 - h), (x, 640 + h)], fill=c255(CYAN if i % 2 else PURP, 0.85 * op), width=6)
    title(C, 'POD PLIN', 375, 800, t, a + 0.2, b, 76, 'InterDisplay-ExtraBold', track=8)
    title(C, 'HISTÓRIAS QUE INSPIRAM.', 375, 875, t, a + 0.7, b, 32, 'InterDisplay-SemiBold', CYAN, 5)

def S09(C, LD, t):
    # 113–134 Prêmio FIEG — revelação progressiva
    c1, c2, c3 = cue('s09', 1), cue('s09', 2), cue('s09', 3)
    # fase 1: cerimônia
    op = win(t, 113.0, c1 + 0.3, 0.6, 0.6)
    if op > 0:
        p = (t - 113) / (c1 - 113)
        photo(C, LD, 'img01.jpg', 1260, 540, 900, 920, op, 1.0 + 0.03 * p)
        title(C, 'PRÊMIO FIEG', 470, 480, t, 113.4, c1 + 0.3, 70, 'InterDisplay-ExtraBold', track=5)
        title(C, 'DE INOVAÇÃO', 470, 565, t, 113.8, c1 + 0.3, 70, 'InterDisplay-ExtraBold', track=5, gcol=PURP)
    # fase 2: anúncio — pódio
    op = win(t, c1, c3 + 0.3, 0.6, 0.6)
    if op > 0:
        p = (t - c1) / (c3 - c1)
        photo(C, LD, 'img03.jpg', W / 2, 455, 1150, 770, op, 1.0 + 0.03 * p, fcol=GOLD)
    # fase 3: equipe
    op = win(t, c3, 128.3, 0.6, 0.6)
    if op > 0:
        p = (t - c3) / (128.3 - c3)
        photo(C, LD, 'img04.jpg', W / 2, 455, 1150, 770, op, 1.0 + 0.03 * p, fcol=GOLD)
    title(C, '1º LUGAR', 640, 965, t, c1 + 0.05, 128.2, 60, 'InterDisplay-Black', WHITE, 6, gcol=GOLD)
    title(C, 'TRANSFORMAÇÃO NA INDÚSTRIA', 1220, 965, t, c2 + 0.05, 128.2, 40, 'InterDisplay-SemiBold', CYAN, 5)
    if win(t, c1, 128.2) > 0:
        LD.line([(880, 945), (880, 985)], fill=c255(WHITE, 0.6 * win(t, c1, 128.2)), width=2)
    # fase 4: troféu + 1º LUGAR grandioso
    op = win(t, 128.0, 134.4, 0.7, 0.7)
    if op > 0:
        u = t - 128
        for k in range(5):
            ang = -0.5 + k * 0.25 + 0.05 * math.sin(u + k)
            x0 = 600 + k * 30
            LD.line([(x0, -50), (x0 + 900 * math.sin(ang), 1100)], fill=c255(GOLD if k % 2 else ELEC, 0.10 * op), width=26)
        splat(C, 520, 560, 150, GOLD, 0.25 * op)
        photo(C, LD, 'img05.jpg', 520, 545, 640, 820, op, 1.0 + 0.025 * u / 6, fcol=GOLD)
        flash = math.exp(-max(0, u) * 2.5) * 0.5
        if C is not None: C += flash * np.array(WHITE, np.float32) * 0.15
        title(C, 'PRÊMIO FIEG DE INOVAÇÃO', 1360, 330, t, 128.3, 134.2, 44, 'InterDisplay-Bold', WHITE, 5)
        title(C, '1º LUGAR', 1360, 490, t, 128.7, 134.2, 170, 'InterDisplay-Black', WHITE, 6, rise=30, glow=0.9, gcol=GOLD)
        title(C, 'TRANSFORMAÇÃO NA INDÚSTRIA', 1360, 655, t, 129.3, 134.2, 40, 'InterDisplay-SemiBold', CYAN, 6)

# ---------- indicadores
def fmt_int(v): return str(int(round(v)))
def fmt_mi(v): return ('%.1f' % v).replace('.', ',')
TELAS = [
    ('PARTICIPAÇÃO', 134.0, 147.5, [(176, 'ÁREAS', 'CADASTRADAS', cue('s10a', 1)), (112, 'ÁREAS', 'PARTICIPANTES', cue('s10a', 2)),
                                    (139, 'AVALIADORES', '', cue('s10a', 3)), (483, 'AUTORES', '', cue('s10a', 4))]),
    ('IDEIAS', 147.5, 155.5, [(758, 'IDEIAS', 'ABERTAS', cue('s10b', 0) + 1.0), (249, 'IDEIAS', 'IMPLANTADAS', cue('s10b', 1) + 0.5)]),
    ('GANHOS', 155.5, 164.2, [(8.9, 'GANHO', 'POTENCIAL', cue('s10c', 0) + 0.3), (6.9, 'GANHO', 'VALIDADO', cue('s10c', 1) + 0.2)]),
]
def card(C, LD, cx, cy, w, h, op, col=CYAN):
    if op <= 0: return
    x0, y0, x1, y1 = int(cx - w / 2), int(cy - h / 2), int(cx + w / 2), int(cy + h / 2)
    if C is not None:
        reg = C[max(0, y0):y1, max(0, x0):x1]
        reg *= (1 - 0.45 * op); reg += np.array([0.02, 0.04, 0.12], np.float32) * op
    LD.rounded_rectangle([x0, y0, x1, y1], radius=18, outline=c255(col, 0.55 * op), width=2)
    LD.line([(x0 + 30, y0), (x0 + 140, y0)], fill=c255(WHITE, 0.9 * op), width=4)

def S10(C, LD, t):
    hop = win(t, 134.3, 164.3, 0.7, 0.6)
    title(C, 'IDEIAS QUE GERAM RESULTADOS', W / 2, 115, t, 134.3, 164.3, 58, 'InterDisplay-ExtraBold', track=6)
    for ti, (name, a, b, items) in enumerate(TELAS):
        op = win(t, a + (0.3 if ti == 0 else 0), b, 0.6, 0.5)
        if op <= 0: continue
        u = t - a
        title(C, name, W / 2, 190, t, a + 0.2, b, 32, 'InterDisplay-SemiBold', CYAN, 14, rise=8, gcol=PURP)
        n = len(items)
        if n == 4:
            cw, ch, gap, cyy, rr, nsz = 400, 560, 40, 600, 130, 104
        else:
            cw, ch, gap, cyy, rr, nsz = 760, 640, 80, 620, 190, 180 if ti == 1 else 168
        tot = n * cw + (n - 1) * gap
        for i, (val, l1, l2, cu) in enumerate(items):
            cx = W / 2 - tot / 2 + cw / 2 + i * (cw + gap)
            ci = sm((t - (a + 0.35 + i * 0.12)) / 0.6) * op
            card(C, LD, cx, cyy, cw, ch, ci, CYAN if i % 2 == 0 else PURP)
            k = eoc((t - cu + 0.15) / 1.5)
            shown = t >= cu - 0.15
            rcy = cyy - 70 if n == 4 else cyy - 60
            ring(LD, cx, rcy, rr, 0.25 * ci, ELEC, 2)
            ring(LD, cx, rcy, rr + 14, 0.4 * ci, PURP, 1, (u * 30 + i * 70) % 360, 120)
            if shown:
                ring(LD, cx, rcy, rr, 0.95 * ci, CYAN if i % 2 == 0 else PURP, 6, -90, 360 * k)
                splat(C, cx, rcy, rr * 0.9, ELEC if i % 2 == 0 else PURP, 0.22 * ci * (0.6 + 0.4 * k))
                hit = math.exp(-max(0, t - (cu + 1.35)) * 4) if t > cu + 1.35 else 0
                if hit > 0: ring(LD, cx, rcy, rr + 40 * (1 - hit), hit * ci, WHITE, 2)
                if ti < 2:
                    s = fmt_int(val * k)
                    T(s, 'InterDisplay-Black', nsz, WHITE, 2, 0.75, ELEC).draw(C, cx, rcy, ci)
                else:
                    s = 'R$ ' + fmt_mi(val * k)
                    T(s, 'InterDisplay-Black', 120, WHITE, 2, 0.85, ELEC).draw(C, cx, rcy - 22, ci)
                    T('MILHÕES', 'InterDisplay-Bold', 54, WHITE, 10, 0.6, PURP).draw(C, cx, rcy + 75, ci)
                lsz = 30 if n == 4 else 46
                ly0 = cyy + ch / 2 - (110 if n == 4 else 130)
                T(l1, 'InterDisplay-Bold', lsz, WHITE, 4, 0.4).draw(C, cx, ly0, ci * sm((t - cu) / 0.5))
                if l2: T(l2, 'InterDisplay-Bold', lsz, CYAN, 4, 0.4).draw(C, cx, ly0 + lsz * 1.3, ci * sm((t - cu) / 0.5))

RECAP = [('img18.jpg', 300, 250), ('img04.jpg', 960, 200), ('img00.jpg', 1620, 250), ('img06.jpg', 250, 830),
         ('img03.jpg', 960, 880), ('img08.jpg', 1670, 830), ('img16.jpg', 120, 540), ('img15.jpg', 1800, 540)]
def S11(C, LD, t):
    op = win(t, 164.0, 175.6, 0.8, 0.9)
    if op <= 0: return
    u = t - 164
    conv = sm((t - 172.5) / 3.0)
    center = (W / 2, H / 2)
    for i, (ph, x, y) in enumerate(RECAP):
        k = sm((t - (164.2 + i * 0.25)) / 0.6) * op
        px = lerp(x, W / 2, 0.08 * u / 11 + 0.5 * conv); py = lerp(y, H / 2, 0.08 * u / 11 + 0.5 * conv)
        link(LD, center, (px, py), 0.3 * k, ELEC if i % 2 else PURP, 2)
        for j in range(i + 1, len(RECAP)):
            if (i + j) % 3 == 0:
                q = RECAP[j]
                link(LD, (px, py), (lerp(q[1], W / 2, 0.08 * u / 11 + 0.5 * conv), lerp(q[2], H / 2, 0.08 * u / 11 + 0.5 * conv)), 0.12 * k, CYAN, 1)
        bw = 360 if i < 6 else 230
        photo(C, LD, ph, px, py, bw, 250, k * (1 - conv), 1.0)
    splat(C, W / 2, H / 2, 80 + 60 * conv, ELEC, (0.2 + 0.4 * conv) * op)
    shade(C, 440, 660, op * 0.9)
    title(C, 'CADA CONTRIBUIÇÃO IMPORTA.', W / 2, 545, t, 164.5, cue('s11', 1) - 0.1, 66, 'InterDisplay-ExtraBold', track=5)
    title(C, 'UMA CONQUISTA DE TODOS NÓS.', W / 2, 545, t, cue('s11', 1), 175.4, 72, 'InterDisplay-ExtraBold', track=5, gcol=PURP)

IMPACT = 181.8
def S12(C, LD, t):
    if t < 175: return
    pre = win(t, 175.2, IMPACT + 0.1, 0.8, 0.1)
    core = 0.6 + 0.2 * math.sin(t * 6)
    splat(C, W / 2, H / 2, 40 + 10 * math.sin(t * 2), CYAN, core * pre * 0.8)
    for k in range(2):
        ring(LD, W / 2, H / 2, 120 + k * 60 + 8 * math.sin(t * 2 + k), 0.3 * pre, CYAN if k else PURP, 1)
    title(C, 'É HORA DE CELEBRAR A INOVAÇÃO!', W / 2, 800, t, 176.0, IMPACT, 60, 'InterDisplay-ExtraBold', track=4, fo=0.2)
    if t >= IMPACT:
        u = t - IMPACT
        fl = math.exp(-u * 3.2)
        if C is not None: C += fl * np.array([0.55, 0.65, 1.0], np.float32) * 0.85
        for k in range(3):
            rr = u * 900 * (1 - 0.18 * k)
            ring(LD, W / 2, H / 2, rr, max(0, 0.8 - u * 0.5) * (1 - k * 0.25), CYAN if k != 1 else PURP, 3)
        for k in range(6):
            ang = k / 6 * math.pi + 0.3 * math.sin(u * 0.4)
            LD.line([(W / 2, H / 2), (W / 2 + 1400 * math.cos(ang), H / 2 - 1400 * math.sin(ang))], fill=c255(ELEC if k % 2 else PURP, 0.08 * (1 - fl)), width=40)
        waves(LD, t, sm(u / 1.0) * win(t, IMPACT, DUR, 0.5, 0.6), 850, 42)
        endop = win(t, IMPACT + 0.1, DUR, 0.6, 0.7)
        logo(C, LD, W / 2, 330, endop, t, 0.9)
        title(C, 'IDEIAS FINALISTAS', W / 2, 590, t, IMPACT + 0.35, DUR, 96, 'InterDisplay-Black', track=10, glow=0.8, gcol=PURP, fo=0.7)
        title(C, 'PREMIAÇÃO ANUAL PLIN 2026', W / 2, 700, t, IMPACT + 0.9, DUR, 40, 'InterDisplay-SemiBold', CYAN, 12, fo=0.7)

# ---------------------------------------------------------------- quadro
def frame(t):
    # intensidade de luz ambiente por momento
    amb = 0.15 + 0.85 * sm((t - 0.5) / 5)
    if 113 < t < 134: amb *= 1.15
    if 175.5 < t < IMPACT: amb *= 0.8
    amb *= 1 - sm((t - 188.3) / 0.7)
    extra = []
    if 128 < t < 134.5: extra.append((0.30, 0.5, 0.18, GOLD, 0.35 * win(t, 128, 134.5)))
    C = BASE * amb + up(glow_layer(t, amb, extra))
    # partículas
    cnt = 0.0 if t < 2.0 else clamp((t - 2.0) / 7.0) * 0.8 + 0.2 * sm((t - 8.9) / 1)
    attract = 0.0
    if 172.5 < t < IMPACT: attract = 0.85 * sm((t - 172.5) / 3.5)
    if t >= IMPACT: attract = 0.85 * (1 - eoc((t - IMPACT) / 0.8))
    gold = win(t, 113, 134.5, 1, 1) * 0.8
    pb = 1.0
    if 134 < t < 164: pb = 0.75
    if 47 < t < 62: pb = 0.7
    particles(C, t, cnt, pb * amb, attract, gold)
    LI = Image.new('RGB', (W, H)); LD = ImageDraw.Draw(LI)
    scenes = []
    if t < 13.4: scenes.append(S01)
    if 12.8 < t < 30.5: scenes.append(S02)
    if 29.8 < t < 47.5: scenes.append(S03)
    if 46.8 < t < 62.7: scenes.append(S04)
    if 61.8 < t < 75.9: scenes.append(S05)
    if 75.3 < t < 92.7: scenes.append(S06)
    if 92.3 < t < 107.8: scenes.append(S07)
    if 107.3 < t < 113.3: scenes.append(S08)
    if 112.8 < t < 134.5: scenes.append(S09)
    if 133.8 < t < 164.4: scenes.append(S10)
    if 163.8 < t < 175.7: scenes.append(S11)
    if t >= 175: scenes.append(S12)
    # duas passadas: primeiro tudo; as linhas são desenhadas em LI e compostas por baixo das fotos/textos
    # (as cenas desenham fotos/textos diretamente em C; para manter linhas sob fotos, usamos C2)
    for s in scenes: s(None, LD, t)          # passada 1: linhas/vetores
    # composição: linhas + brilho
    Lf = np.asarray(LI, np.float32) / 255
    small = LI.resize((W // 4, H // 4), Image.BILINEAR).filter(ImageFilter.GaussianBlur(3))
    G = np.asarray(small.resize((W, H), Image.BILINEAR), np.float32) / 255
    soft = np.asarray(LI.filter(ImageFilter.GaussianBlur(0.8)), np.float32) / 255
    C += soft * 1.0 + G * 1.4 + Lf * 0.15
    for s in scenes: s(C, NULLD, t)          # passada 2: luz, fotos e textos
    # bloom geral
    Ci = np.clip(C, 0, 4)
    bs = Image.fromarray((np.clip(Ci - 0.6, 0, 1) * 255).astype(np.uint8)).resize((W // 8, H // 8), Image.BILINEAR).filter(ImageFilter.GaussianBlur(4))
    C += np.asarray(bs.resize((W, H), Image.BILINEAR), np.float32) / 255 * 0.35
    C *= VIG
    # tone-map suave e grão
    C = C / (1 + np.maximum(C - 0.85, 0) * 0.9)
    C += GRAIN[int(t * FPS) % 4]
    return (np.clip(C, 0, 1) * 255 + 0.5).astype(np.uint8)

# --- mecanismo de camadas: as cenas escrevem fotos/textos numa fila aplicada após as linhas
class _NullDraw:
    def __getattr__(self, k):
        return lambda *a, **kw: None
NULLD = _NullDraw()

def render_range(i0, i1, out):
    cmd = ['ffmpeg', '-loglevel', 'error', '-y', '-f', 'rawvideo', '-pix_fmt', 'rgb24', '-s', f'{W}x{H}', '-r', str(FPS), '-i', '-',
           '-c:v', 'libx264', '-preset', 'slow', '-crf', '14', '-pix_fmt', 'yuv420p', '-tune', 'film', out]
    p = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    for i in range(i0, i1):
        p.stdin.write(frame(i / FPS).tobytes())
        if (i - i0) % 150 == 0: print(out, i, flush=True)
    p.stdin.close(); p.wait()

if __name__ == '__main__':
    if sys.argv[1] == 'still':
        for ts in sys.argv[2:]:
            Image.fromarray(frame(float(ts))).save(f'/tmp/plin/still_{float(ts):06.1f}.jpg', quality=88)
    elif sys.argv[1] == 'range':
        render_range(int(sys.argv[2]), int(sys.argv[3]), sys.argv[4])
