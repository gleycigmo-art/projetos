# -*- coding: utf-8 -*-
"""Trilha original sintetizada + efeitos + mixagem com a locução — PLIN 2026."""
import numpy as np, json, wave, os, sys
from scipy import signal

SR = 48000
DUR = 189.0
N = int(SR * (DUR + 0.5))
t_all = np.arange(N) / SR
rng = np.random.default_rng(21)
BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

BPM = 100.0
BEAT = 60 / BPM
BAR = BEAT * 4
BREAK0, IMPACT = 175.4, 181.8
MG = float(os.environ.get('MG', '0.8'))

def mtof(m): return 440.0 * 2 ** ((m - 69) / 12)
def env(points):
    x, y = zip(*points); return np.interp(t_all, x, y).astype(np.float32)
def place(buf, x, t0, gain=1.0):
    i0 = int(t0 * SR)
    if i0 >= len(buf): return
    n = min(len(x), len(buf) - i0)
    if x.ndim == 1 and buf.ndim == 2:
        buf[i0:i0 + n] += (x[:n] * gain)[:, None]
    else:
        buf[i0:i0 + n] += x[:n] * gain
def lp(x, fc, order=2):
    sos = signal.butter(order, fc, 'low', fs=SR, output='sos'); return signal.sosfilt(sos, x, axis=0)
def hp(x, fc, order=2):
    sos = signal.butter(order, fc, 'high', fs=SR, output='sos'); return signal.sosfilt(sos, x, axis=0)
def bp(x, f1, f2, order=2):
    sos = signal.butter(order, [f1, f2], 'band', fs=SR, output='sos'); return signal.sosfilt(sos, x, axis=0)
def saw(f, n, ph=0.0):
    tt = np.arange(n) / SR; return 2 * ((f * tt + ph) % 1.0) - 1
def pan(x, p):  # p -1..1
    l = np.cos((p + 1) * np.pi / 4); r = np.sin((p + 1) * np.pi / 4)
    return np.stack([x * l, x * r], 1)

# ------------------------------------------------- harmonia
PROG = [(45, [0, 3, 7]), (41, [0, 4, 7]), (48, [0, 4, 7]), (43, [0, 4, 7])]  # Am F C G
CH = BAR * 2  # 4.8 s por acorde
def chord_at(tt):
    return PROG[int(tt / CH) % 4]

# curva geral de intensidade
I = env([(0, 0.08), (13, 0.25), (30, 0.38), (47, 0.45), (62, 0.5), (75.5, 0.62), (92.5, 0.68), (107.5, 0.7),
         (113, 0.86), (128, 0.96), (134, 0.9), (164, 0.95), (175.3, 1.0), (BREAK0, 1.0), (BREAK0 + 0.3, 0.12),
         (IMPACT - 0.01, 0.14), (IMPACT, 1.0), (DUR, 0.5)])

# ------------------------------------------------- pad (supersaw) escuro/claro
def make_pad():
    dark = np.zeros((N, 2), np.float32); bright = np.zeros((N, 2), np.float32)
    nseg = int(DUR / CH) + 1
    for s in range(nseg):
        t0 = s * CH - 0.4
        if t0 >= IMPACT: break
        dur = CH + 0.8
        if t0 + dur > IMPACT + 0.05: dur = IMPACT + 0.05 - t0
        n = int(dur * SR)
        root, iv = chord_at(s * CH + 0.1)
        notes = [root + 12 + iv[0], root + 12 + iv[1], root + 12 + iv[2], root + 24 + iv[0], root + 24 + iv[2]]
        x = np.zeros((n, 2), np.float32)
        for k, m in enumerate(notes):
            for d in (-0.12, -0.05, 0.0, 0.06, 0.13):
                f = mtof(m) * (1 + d / 100 * 3)
                x += pan(saw(f, n, rng.random()), d * 5).astype(np.float32) * 0.04
        w = np.ones(n, np.float32); fl = int(0.4 * SR)
        w[:fl] = np.linspace(0, 1, fl); w[-fl:] = np.linspace(1, 0, fl)
        x *= w[:, None]
        i0 = max(0, int(t0 * SR)); xs = x[max(0, -int(t0 * SR)):]
        m_ = min(len(xs), N - i0)
        dark[i0:i0 + m_] += xs[:m_]
    bright = lp(dark, 4200, 2).astype(np.float32)
    dark = lp(dark, 700, 2).astype(np.float32)
    return dark, bright

# ------------------------------------------------- baixo pulsante (colcheias)
def make_bass():
    b = np.zeros(N, np.float32)
    step = BEAT / 2
    n = int(step * SR)
    tt = np.arange(n) / SR
    k = 0
    while k * step < BREAK0:
        t0 = k * step
        root, _ = chord_at(t0)
        f = mtof(root - 12 + 12)  # A2 etc.
        e = np.exp(-tt * 9) * (1 - np.exp(-tt * 400))
        x = (0.6 * saw(f, n) + 0.8 * np.sin(2 * np.pi * f / 2 * tt)) * e
        b[int(t0 * SR):int(t0 * SR) + n] += x[:max(0, min(n, N - int(t0 * SR)))]
        k += 1
    return lp(b, 900, 2).astype(np.float32)

# ------------------------------------------------- arpejo
def make_arp():
    a = np.zeros((N, 2), np.float32)
    step = BEAT / 4
    n = int(0.35 * SR); tt = np.arange(n) / SR
    pat = [0, 1, 2, 3, 2, 1, 2, 4]
    k = 0
    while k * step < BREAK0:
        t0 = k * step
        root, iv = chord_at(t0)
        tones = [root + 24 + iv[0], root + 24 + iv[1], root + 24 + iv[2], root + 36 + iv[0], root + 36 + iv[1]]
        m = tones[pat[k % 8]]
        f = mtof(m)
        e = np.exp(-tt * 14)
        x = (0.5 * np.sin(2 * np.pi * f * tt) + 0.25 * saw(f, n)) * e
        place(a, pan(x.astype(np.float32), 0.5 if k % 2 else -0.5), t0, 1.0)
        k += 1
    a = lp(a, 5000, 2).astype(np.float32)
    # delay ping-pong 3/16
    d = int(BEAT * 0.75 * SR)
    out = a.copy()
    out[d:, 0] += a[:-d, 1] * 0.35; out[2 * d:, 1] += a[:-2 * d, 0] * 0.25
    return out

# ------------------------------------------------- cordas/metais (swell)
def make_strings():
    s = np.zeros((N, 2), np.float32)
    nseg = int(DUR / CH) + 1
    for q in range(nseg):
        t0 = q * CH
        if t0 < 110 or t0 >= BREAK0: continue
        dur = min(CH, BREAK0 - t0); n = int(dur * SR); tt = np.arange(n) / SR
        root, iv = chord_at(t0 + 0.1)
        x = np.zeros((n, 2), np.float32)
        for m in [root + 24 + iv[0], root + 24 + iv[2], root + 36 + iv[1], root + 36 + iv[0]]:
            for d in (-0.08, 0.08):
                vib = 1 + 0.003 * np.sin(2 * np.pi * 5 * tt + rng.random() * 6)
                ph = np.cumsum(mtof(m) * (1 + d / 100) * vib) / SR
                x += pan((2 * (ph % 1) - 1).astype(np.float32) * 0.05, d * 8)
        e = np.minimum(1, tt / 1.2) * np.minimum(1, (dur - tt) / 0.4)
        x *= e[:, None]
        place(s, x, t0)
    return lp(s, 2600, 2).astype(np.float32)

# ------------------------------------------------- percussão
def kick():
    n = int(0.45 * SR); tt = np.arange(n) / SR
    f = 45 + 90 * np.exp(-tt * 30)
    ph = np.cumsum(f) / SR
    x = np.sin(2 * np.pi * ph) * np.exp(-tt * 7) + 0.3 * rng.standard_normal(n) * np.exp(-tt * 200)
    return x.astype(np.float32)
def taiko():
    n = int(1.0 * SR); tt = np.arange(n) / SR
    f = 62 + 40 * np.exp(-tt * 18)
    ph = np.cumsum(f) / SR
    x = np.sin(2 * np.pi * ph) * np.exp(-tt * 4.5) + lp(rng.standard_normal(n), 400) * np.exp(-tt * 12) * 0.8
    return x.astype(np.float32)
def snare():
    n = int(0.4 * SR); tt = np.arange(n) / SR
    x = bp(rng.standard_normal(n), 900, 6000) * np.exp(-tt * 14) + 0.4 * np.sin(2 * np.pi * 190 * tt) * np.exp(-tt * 25)
    return x.astype(np.float32)
def hat():
    n = int(0.06 * SR); tt = np.arange(n) / SR
    return (hp(rng.standard_normal(n), 7000) * np.exp(-tt * 70)).astype(np.float32)
def boom(length=3.5, big=1.0):
    n = int(length * SR); tt = np.arange(n) / SR
    f = 32 + 70 * np.exp(-tt * 6)
    ph = np.cumsum(f) / SR
    x = np.sin(2 * np.pi * ph) * np.exp(-tt * 1.4)
    x += lp(rng.standard_normal(n), 1800) * np.exp(-tt * 5) * 0.6 * big
    x += hp(rng.standard_normal(n), 5000) * np.exp(-tt * 3) * 0.12 * big  # prato
    return x.astype(np.float32)
def riser(length):
    n = int(length * SR); tt = np.arange(n) / SR
    noise = rng.standard_normal(n)
    out = np.zeros(n)
    bands = [(200, 600), (500, 1500), (1200, 3500), (3000, 8000), (6000, 14000)]
    for k, (a, b) in enumerate(bands):
        e = np.clip((tt / length - k * 0.15) / 0.45, 0, 1) ** 2
        out += bp(noise, a, b) * e
    sw = np.sin(2 * np.pi * np.cumsum(200 + 1400 * (tt / length) ** 2) / SR) * (tt / length) ** 2 * 0.15
    return ((out * 0.5 + sw) * np.minimum(1, (length - tt) / 0.03)).astype(np.float32)
def whoosh(length=1.0, p0=-0.8, p1=0.8):
    n = int(length * SR); tt = np.arange(n) / SR
    x = bp(rng.standard_normal(n), 300, 3000) * np.sin(np.pi * tt / length) ** 2
    pp = np.linspace(p0, p1, n)
    l = np.cos((pp + 1) * np.pi / 4); r = np.sin((pp + 1) * np.pi / 4)
    return np.stack([x * l, x * r], 1).astype(np.float32) * 0.6
def ping(f=1760, length=2.0):
    n = int(length * SR); tt = np.arange(n) / SR
    return ((np.sin(2 * np.pi * f * tt) + 0.4 * np.sin(2 * np.pi * f * 2.01 * tt)) * np.exp(-tt * 3) * (1 - np.exp(-tt * 300))).astype(np.float32)
def tick():
    n = int(0.02 * SR); tt = np.arange(n) / SR
    return (np.sin(2 * np.pi * 2600 * tt) * np.exp(-tt * 300)).astype(np.float32)

def make_drums():
    d = np.zeros((N, 2), np.float32)
    K, TK, SN, HT = kick(), taiko(), snare(), hat()
    nb = int(DUR / BEAT) + 1
    for b in range(nb):
        t0 = b * BEAT
        if t0 >= BREAK0: break
        beat = b % 4; bar = b // 4
        if t0 >= 75.5:
            if beat in (0, 2) or t0 >= 113: place(d, K, t0, 0.9)
        if 62 <= t0 < 113 and beat == 0: place(d, pan(TK, -0.2), t0, 0.7)
        if t0 >= 113 and beat in (1, 3): place(d, pan(SN, 0.1), t0, 0.45)
        if t0 >= 113 and beat == 3 and bar % 2 == 1:
            place(d, pan(TK, 0.3), t0 + BEAT / 2, 0.6)
        if t0 >= 92.5:
            for h in range(2):
                place(d, pan(HT, 0.4), t0 + h * BEAT / 2 + BEAT / 4, 0.18 if t0 < 113 else 0.25)
    # rufos de taiko antes dos grandes momentos
    for tb in (112.0, 133.0, 174.2):
        for k in range(6):
            place(d, pan(TK, (-1) ** k * 0.3), tb + k * BEAT / 4 * 0.8, 0.35 + 0.1 * k)
    return d

# ------------------------------------------------- reverb (convolução)
def reverb(x, rt=2.4, mix=1.0):
    n = int(rt * SR); tt = np.arange(n) / SR
    ir = np.stack([rng.standard_normal(n) * np.exp(-tt * 6.9 / rt), rng.standard_normal(n) * np.exp(-tt * 6.9 / rt)], 1)
    ir = lp(ir, 6000).astype(np.float32); ir /= np.sqrt((ir ** 2).sum(0))
    out = np.stack([signal.fftconvolve(x[:, c], ir[:, c])[:len(x)] for c in range(2)], 1)
    return (out * mix).astype(np.float32)

def read_vo(k):
    w = wave.open(os.path.join(BASE, 'vo', k + '.wav'))
    a = np.frombuffer(w.readframes(w.getnframes()), np.int16).astype(np.float32) / 32768
    a = signal.resample_poly(a, 320, 147).astype(np.float32)
    return a

def main():
    from render import VO_START, META  # mesmas marcações do vídeo
    print('pad'); dark, bright = make_pad()
    print('bass'); bass = make_bass()
    print('arp'); arp = make_arp()
    print('strings'); strings = make_strings()
    print('drums'); drums = make_drums()

    # envelopes por camada
    e_dark = env([(0, 0.0), (3, 0.9), (30, 1.0), (75, 0.8), (BREAK0, 0.8), (BREAK0 + 0.2, 0.35), (IMPACT, 0.35), (IMPACT + 0.01, 0), (DUR, 0)])
    e_bright = env([(0, 0), (13, 0.15), (30, 0.3), (75.5, 0.45), (113, 0.75), (164, 0.9), (BREAK0, 1.0), (BREAK0 + 0.1, 0), (DUR, 0)])
    e_bass = env([(0, 0), (12.5, 0), (14, 0.5), (30, 0.65), (75.5, 0.8), (113, 1.0), (BREAK0, 1.0), (BREAK0 + 0.05, 0), (DUR, 0)])
    e_arp = env([(0, 0), (29.5, 0), (31, 0.35), (47, 0.4), (62, 0.45), (92.5, 0.55), (113, 0.6), (BREAK0, 0.7), (BREAK0 + 0.05, 0), (DUR, 0)])
    e_str = env([(0, 0), (110, 0), (113, 0.6), (128, 0.9), (164, 1.0), (BREAK0, 1.0), (BREAK0 + 0.1, 0), (DUR, 0)])
    # breve suspiro no Pod PLIN e respiro nos Guardiões (sem interromper o crescimento)
    music = (dark * e_dark[:, None] * 1.0 + bright * e_bright[:, None] * 0.8
             + bass[:, None] * e_bass[:, None] * 0.32 + arp * e_arp[:, None] * 0.55
             + strings * e_str[:, None] * 0.9 + drums * 0.75)

    fx = np.zeros((N, 2), np.float32)
    # nascimento da ideia
    place(fx, pan(ping(1760, 3.0), 0), 0.5, 0.25)
    place(fx, pan(ping(2637, 3.0), 0.2), 2.2, 0.10)
    # impactos e risers
    for tb, g, big in [(13.0, 0.35, 0.4), (30.0, 0.35, 0.4), (47.0, 0.35, 0.4), (75.5, 0.55, 0.7), (113.0, 0.85, 1.0),
                       (128.0, 1.0, 1.0), (134.0, 0.8, 0.9), (164.0, 0.5, 0.6), (8.9, 0.5, 0.5)]:
        place(fx, boom(3.5, big), tb, g)
    for tb, L in [(8.9, 3.0), (113.0, 4.0), (128.0, 3.0), (134.0, 3.0), (BREAK0, 3.5)]:
        place(fx, pan(riser(L), 0), tb - L, 0.22)
    # whooshes em transições de cena/fotos
    for tw in [30.0, 47.0, 62.0, 75.5, 79.0, 82.0, 85.0, 88.0, 92.5, 97.0, 101.5, 107.5, 118.3, 123.7, 134.0, 147.5, 155.5, 164.0]:
        place(fx, whoosh(1.0, rng.uniform(-1, 0), rng.uniform(0, 1)), tw - 0.5, 0.35)
    # contadores
    from render import TELAS
    for name, a, b, items in TELAS:
        for (val, l1, l2, cu) in items:
            for k in range(22):
                place(fx, pan(tick(), 0), cu - 0.15 + k * 0.065, 0.08 * (1 - k / 30))
            place(fx, pan(ping(1318, 1.5), 0), cu + 1.35, 0.12)
    # quebra: pulso grave (batimento)
    tt = np.arange(int(0.5 * SR)) / SR
    hb = (np.sin(2 * np.pi * 48 * tt) * np.exp(-tt * 9)).astype(np.float32)
    k = 0
    while BREAK0 + 0.3 + k * BEAT < IMPACT - 0.2:
        place(music, hb, BREAK0 + 0.3 + k * BEAT, 0.55); k += 1
    # textura sutil na quebra
    n = int((IMPACT - BREAK0) * SR)
    tex = bp(rng.standard_normal(n), 3000, 9000) * 0.02
    tex *= np.minimum(1, np.arange(n) / SR / 1.0)
    place(music, pan(tex.astype(np.float32), 0), BREAK0, 1.0)
    # IMPACTO FINAL: boom + acorde pleno de Dó maior sustentado
    place(fx, boom(6.0, 1.3), IMPACT, 1.2)
    n = int((DUR - IMPACT + 0.4) * SR); tt = np.arange(n) / SR
    fin = np.zeros((n, 2), np.float32)
    for m in [36, 48, 55, 60, 64, 67, 72, 76]:
        for d in (-0.1, 0, 0.1):
            fin += pan(saw(mtof(m) * (1 + d / 100 * 3), n, rng.random()).astype(np.float32) * 0.03, d * 6)
    fin = lp(fin, 3000).astype(np.float32) * ((0.35 + 0.65 * np.exp(-tt * 0.5)) * np.minimum(1, (DUR - IMPACT - tt).clip(0) / 1.0))[:, None]
    place(music, fin, IMPACT, 3.2)

    # reverb
    wet = reverb(music * 0.35 + fx * 0.4, 2.6)
    bus = music + fx + wet * 0.55

    # locução
    vo = np.zeros(N, np.float32)
    for k, t0 in VO_START.items():
        place(vo, read_vo(k), t0, 1.0)
    vo = hp(vo, 80).astype(np.float32)
    # leve "presença" e compressão suave
    pres = bp(vo, 2500, 5000).astype(np.float32)
    vo = vo + pres * 0.25
    vo = np.tanh(vo * 2.2) / np.tanh(2.2)
    vo_st = np.stack([vo, vo], 1)
    vo_room = reverb(vo_st * 0.5, 0.9) * 0.12
    # ducking
    envv = np.abs(vo)
    envv = signal.sosfilt(signal.butter(1, 4, 'low', fs=SR, output='sos'), envv)
    act = np.clip(envv / 0.03, 0, 1)
    duck = 1 - 0.80 * act
    bus *= duck[:, None]

    def db(x): return round(20*np.log10(np.sqrt((x**2).mean())+1e-9),1)
    for a,b in [(20,25),(57,61),(80,90),(115,125),(140,146),(182,186)]:
        sl=slice(int(a*SR),int(b*SR)); print('sec',a,b,'music',db(bus[sl]*MG),'vo',db(vo_st[sl]))
    mix = bus * MG + (vo_st + vo_room) * 0.95
    # fade de saída
    fo = np.clip((DUR - t_all) / 0.8, 0, 1)
    mix *= fo[:, None]
    peak = np.abs(mix).max(); print('peak', peak)
    mix = mix / np.percentile(np.abs(mix), 99.95) * 0.8
    mix = np.tanh(mix * 1.2) / np.tanh(1.2) * 0.97
    out = (np.clip(mix, -1, 1) * 32767).astype(np.int16)
    w = wave.open(os.path.join(BASE, 'mix.wav'), 'wb'); w.setnchannels(2); w.setsampwidth(2); w.setframerate(SR)
    w.writeframes(out.tobytes()); w.close()
    # stems para edição
    for nm, st in [('trilha', music + wet * 0.4), ('efeitos', fx)]:
        s = st / max(1e-6, np.abs(st).max()) * 0.9
        w = wave.open(os.path.join(BASE, f'stem_{nm}.wav'), 'wb'); w.setnchannels(2); w.setsampwidth(2); w.setframerate(SR)
        w.writeframes((s * 32767).astype(np.int16).tobytes()); w.close()
    s = vo_st / max(1e-6, np.abs(vo_st).max()) * 0.9
    w = wave.open(os.path.join(BASE, 'stem_locucao.wav'), 'wb'); w.setnchannels(2); w.setsampwidth(2); w.setframerate(SR)
    w.writeframes((s * 32767).astype(np.int16).tobytes()); w.close()
    print('ok')

if __name__ == '__main__':
    main()
