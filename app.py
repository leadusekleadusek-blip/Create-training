"""
Studio PPT -> Vidéo de formation (100 % gratuit)
- Une diapo à la fois, mises en avant proposées automatiquement, aperçu vidéo d'une diapo en quelques secondes
- Synchronisation sur la voix (edge-tts, avec voix de secours), effets en fondu : projecteur, loupe, surlignage...
"""

import asyncio
import hashlib
import math
import os
import re
import shutil
import subprocess
import tempfile
import time
import unicodedata
from pathlib import Path

import edge_tts
import fitz  # PyMuPDF
import imageio_ffmpeg
import streamlit as st
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
FPS, FADE = 25, 0.35
START_LABEL = "Dès le début de la diapo"
FREE_ZONE = -1

VOICES = {
    "Denise (femme)": "fr-FR-DeniseNeural",
    "Eloise (femme)": "fr-FR-EloiseNeural",
    "Vivienne (femme, naturelle)": "fr-FR-VivienneMultilingualNeural",
    "Henri (homme)": "fr-FR-HenriNeural",
    "Remy (homme, naturel)": "fr-FR-RemyMultilingualNeural",
}
QUALITY = {"Rapide (720p) : recommandé": (1280, 720), "HD (1080p) : plus long à générer": (1920, 1080)}
STYLES = {
    "Projecteur doux": "spotlight",
    "Carte loupe": "card",
    "Surlignage": "highlight",
    "Soulignement": "underline",
    "Pastille numérotée": "badge",
}
STYLE_NAMES = {v: k for k, v in STYLES.items()}
ACCENTS = {"Bleu": (37, 99, 235), "Orange": (234, 88, 12), "Vert": (22, 163, 74),
           "Rouge": (220, 38, 38), "Jaune": (250, 204, 21)}
TRANSITIONS = {"Aucune": "none", "Fondu enchaîné": "fade", "Dissolution": "dissolve",
               "Glissement": "smoothleft", "Fondu au noir": "fadeblack"}
PRESETS = {
    "Sobre & professionnel": {"styles": ["spotlight", "underline"], "accent": "Bleu", "transition": "fade", "tdur": 0.6},
    "Dynamique": {"styles": ["card", "highlight", "spotlight", "badge"], "accent": "Orange",
                  "transition": "smoothleft", "tdur": 0.5},
    "Minimal": {"styles": ["underline", "highlight"], "accent": "Bleu", "transition": "none", "tdur": 0.0},
}
DURATIONS = {"Auto (5 s maximum)": "auto", "Jusqu'à la fin de la diapo": "end", "3 secondes": "fixed3"}


# --------------------------------------------------------------------------
# 1. Documents : conversion en images + zones de texte utiles
# --------------------------------------------------------------------------
def find_soffice():
    path = shutil.which("soffice") or shutil.which("libreoffice")
    if path:
        return path
    for c in [r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"]:
        if os.path.exists(c):
            return c
    return None


def pptx_to_pdf(pptx_path: Path, outdir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice n'est pas installé. Exporte ton PowerPoint en PDF et charge le PDF.")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx_path)],
                   check=True, timeout=600, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return outdir / (pptx_path.stem + ".pdf")


def read_pptx_notes(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    return [s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else "" for s in prs.slides]


BULLET = re.compile(r"^\s*([•·▪●■◦○\-–—✓✔➢►]|\d+[.)])\s*")


def page_items(page):
    """Zones de texte utiles de la page (en points) : une par puce, sans titre ni pied de page."""
    ph = page.rect.height
    raw = []
    for blk in page.get_text("dict")["blocks"]:
        if blk.get("type") != 0 or not blk.get("lines"):
            continue
        lines = []
        for ln in blk["lines"]:
            t = " ".join("".join(s["text"] for s in ln["spans"]).split())
            if t and ln["spans"]:
                lines.append((t, ln["bbox"], max(s["size"] for s in ln["spans"])))
        if lines:
            raw.append(lines)
    if not raw:
        return []
    max_size = max(s for lines in raw for _, _, s in lines)
    items = []
    for lines in raw:
        n_bullets = sum(1 for t, _, _ in lines if BULLET.match(t))
        groups = []
        for t, bb, size in lines:
            if n_bullets >= 2 and (BULLET.match(t) or not groups):
                groups.append([[t], [bb], size])
            elif groups and n_bullets >= 2:
                groups[-1][0].append(t)
                groups[-1][1].append(bb)
            else:
                if not groups:
                    groups.append([[], [], size])
                groups[0][0].append(t)
                groups[0][1].append(bb)
                groups[0][2] = max(groups[0][2], size)
        for texts, bbs, size in groups:
            items.append((min(b[0] for b in bbs), min(b[1] for b in bbs), max(b[2] for b in bbs),
                          max(b[3] for b in bbs), " ".join(texts), size))
    out = []
    for x0, y0, x1, y1, txt, size in items:
        if len(txt) < 3 or not re.search(r"[A-Za-zÀ-ÿ]{3}", txt):
            continue
        if y0 < 0.16 * ph or y1 > 0.94 * ph or (size >= 0.98 * max_size and y0 < 0.35 * ph):
            continue  # titre, pied de page, numéro
        out.append((x0, y0, x1, y1, re.sub(BULLET, "", txt)))
    return out


def pdf_to_slides(pdf_path: Path, outdir: Path):
    images, texts, zones = [], [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        z = 2560 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(z, z))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        texts.append(" ".join(page.get_text().split()))
        s = min(1920 / pix.width, 1080 / pix.height)  # position de la diapo dans le cadre 16:9
        ox, oy = (1920 - pix.width * s) / 2, (1080 - pix.height * s) / 2
        zs = []
        for x0, y0, x1, y1, txt in page_items(page):
            px0, py0, px1, py1 = (x0 * z * s + ox) / 19.2, (y0 * z * s + oy) / 10.8, (x1 * z * s + ox) / 19.2, (y1 * z * s + oy) / 10.8
            zs.append({"rect": [px0, py0, px1 - px0, py1 - py0], "text": txt})
        zones.append(zs)
    doc.close()
    return images, texts, zones


def prepare_document(uploaded):
    workdir = Path(tempfile.mkdtemp(prefix="studio_"))
    src = workdir / uploaded.name
    src.write_bytes(uploaded.getvalue())
    notes = None
    if src.suffix.lower() in (".pptx", ".pptm"):
        notes = read_pptx_notes(src)
        pdf = pptx_to_pdf(src, workdir)
    elif src.suffix.lower() == ".pdf":
        pdf = src
    else:
        raise RuntimeError("Format non pris en charge (PPTX ou PDF uniquement).")
    images, page_texts, zones = pdf_to_slides(pdf, workdir)
    scripts = [(notes[i] if notes and i < len(notes) and notes[i] else page_texts[i]) for i in range(len(images))]
    return workdir, images, scripts, zones


# --------------------------------------------------------------------------
# 2. Voix (avec nouvelles tentatives et voix de secours) et repérage dans le texte
# --------------------------------------------------------------------------
def split_sentences(text: str):
    return [p.strip() for p in re.split(r"(?<=[.!?…;:])\s+|\n+", text.strip()) if p.strip()]


def chunk_text(text, limit=400):
    """Morceaux courts : le service de voix coupe la connexion sur les longs textes."""
    chunks, cur = [], ""
    for s in split_sentences(text):
        if cur and len(cur) + len(s) + 1 > limit:
            chunks.append(cur)
            cur = s
        else:
            cur = f"{cur} {s}".strip()
    if cur:
        chunks.append(cur)
    return chunks or [text]


def audio_duration(path: Path) -> float:
    r = subprocess.run([FFMPEG, "-i", str(path)], capture_output=True, text=True)
    m = re.search(r"Duration: (\d+):(\d+):(\d+\.?\d*)", r.stderr)
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else 0.0


async def _tts_once(text, voice, rate, out_path, boundary):
    try:
        comm = edge_tts.Communicate(text, voice, rate=rate, **({"boundary": boundary} if boundary else {}))
    except TypeError:
        comm = edge_tts.Communicate(text, voice, rate=rate)
    events, got = [], False
    with open(out_path, "wb") as f:
        async for ch in comm.stream():
            if ch["type"] == "audio":
                got = True
                f.write(ch["data"])
            elif ch["type"] in ("WordBoundary", "SentenceBoundary"):
                events.append((ch["offset"] / 1e7, ch.get("duration", 0) / 1e7, ch.get("text", "")))
    if not got:
        raise RuntimeError("Aucun son reçu")
    return events


def synthesize(text, voice, speed_pct, out_path: Path):
    """Retourne (événements de timing, True si la voix de secours a servi)."""
    rate = f"{speed_pct:+d}%"
    parts, events, offset, fallback = [], [], 0.0, False
    for n, chunk in enumerate(chunk_text(text)):
        part = out_path.with_name(f"{out_path.stem}_p{n}.mp3")
        ev, err = None, None
        for attempt in range(4):
            try:
                ev = asyncio.run(_tts_once(chunk, voice, rate, part, "WordBoundary" if attempt == 0 else None))
                break
            except Exception as e:
                err = e
                time.sleep(1.5 * (attempt + 1))
        if ev is None:
            try:
                from gtts import gTTS
                gTTS(chunk, lang="fr").save(str(part))
                ev, fallback = [], True
            except Exception as e2:
                raise RuntimeError("La voix n'a pas pu être générée (service Microsoft puis service de secours). "
                                   f"Réessaie dans quelques minutes. Détail : {err} / {e2}")
        events += [(offset + t, d, tx) for t, d, tx in ev]
        offset += audio_duration(part)
        parts.append(part)
    with open(out_path, "wb") as f:
        for p in parts:
            f.write(p.read_bytes())
    return events, fallback


def get_voice(S, text, voice, speed):
    """Voix en cache : une phrase déjà générée n'est jamais refaite (aperçus et génération finale rapides)."""
    key = hashlib.md5(f"{text}|{voice}|{speed}".encode()).hexdigest()
    hit = S["voice"].get(key)
    if hit and hit["path"].exists():
        return hit
    path = S["workdir"] / f"voice_{key[:10]}.mp3"
    events, fb = synthesize(text, voice, speed, path)
    S["voice"][key] = {"path": path, "events": events, "fallback": fb}
    return S["voice"][key]


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFD", s.lower())
    return re.sub(r"[\W_]+", "", "".join(c for c in s if unicodedata.category(c) != "Mn"))


def phrase_time(phrase, script, events, audio_dur):
    """Instant où la voix prononce le début de `phrase` (None si introuvable dans le texte)."""
    ns, npz = _norm(script), _norm(phrase)
    if not ns or not npz:
        return None
    idx = ns.find(npz)
    if idx < 0:
        idx = ns.find(npz[: max(8, len(npz) // 2)])
    if idx < 0:
        return None
    if events:
        cum, ev_c = 0, []
        for _, _, tx in events:
            ev_c.append(cum)
            cum += len(_norm(tx))
        if cum and abs(cum - len(ns)) <= 0.15 * len(ns):
            k = max(i for i, v in enumerate(ev_c) if v <= idx)
            t, d, tx = events[k]
            return t + d * min(1.0, (idx - ev_c[k]) / max(1, len(_norm(tx))))
    return idx / len(ns) * audio_dur


def trigger_options(script):
    out = [START_LABEL]
    for s in split_sentences(script):
        for part in (re.split(r",\s+", s) if len(s) > 90 else [s]):
            if len(part.split()) >= 3 and part not in out:
                out.append(part)
    return out


# --------------------------------------------------------------------------
# 3. Placement automatique des mises en avant (infos essentielles seulement)
# --------------------------------------------------------------------------
STOP = set("dans pour avec sans cette elle elles nous vous leur leurs sont etre avoir aussi mais donc ainsi plus tres "
           "tout tous toute toutes comme chez entre vers sous doit faire fait peut".split())
KEY_WORDS = {"obliga", "interd", "jamais", "danger", "attent", "import", "toujou", "risque", "strict", "imperat"}


def tokens(text: str) -> set:
    t = unicodedata.normalize("NFD", text.lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return {w[:6] for w in re.findall(r"[a-z0-9]{4,}", t) if w not in STOP}


def match_zone(sentence, zones):
    s, best, best_score = tokens(sentence), None, 0.0
    for i, z in enumerate(zones):
        b = tokens(z["text"])
        inter = len(s & b)
        if not b or not inter or (len(b) > 1 and inter < 2) or z["rect"][2] * z["rect"][3] > 0.55 * 100 * 100:
            continue
        cover = inter / len(b)
        if cover < 0.5:
            continue
        score = cover + 0.1 * inter / math.sqrt(len(s) * len(b))
        if score > best_score:
            best, best_score = i, score
    return best, best_score


def auto_steps(script, zones, styles, max_steps, rot):
    best = {}
    for si, s in enumerate(split_sentences(script)):
        zi, sc = match_zone(s, zones)
        if zi is None:
            continue
        sc += 0.2 * bool(tokens(s) & KEY_WORDS)
        if zi not in best or sc > best[zi][0]:
            best[zi] = (sc, s)
    chosen = sorted(best.items(), key=lambda kv: -kv[1][0])[:max_steps]
    order = {s: i for i, s in enumerate(split_sentences(script))}
    chosen.sort(key=lambda kv: order.get(kv[1][1], 0))
    steps = [{"trigger": sent, "zone": zi, "rect": list(zones[zi]["rect"]),
              "style": styles[(rot + k) % len(styles)], "color": None, "duration": "auto"}
             for k, (zi, (_, sent)) in enumerate(chosen)]
    return steps, rot + len(steps)


# --------------------------------------------------------------------------
# 4. Graphismes (calques transparents) et rendu image par image
# --------------------------------------------------------------------------
def fit_to(slide_path: Path, W: int, H: int) -> Image.Image:
    src = Image.open(slide_path).convert("RGBA")
    r = min(W / src.width, H / src.height)
    nw, nh = int(src.width * r), int(src.height * r)
    canvas = Image.new("RGBA", (W, H), (255, 255, 255, 255))
    canvas.paste(src.resize((nw, nh), Image.LANCZOS), ((W - nw) // 2, (H - nh) // 2))
    return canvas


def _font(size):
    for name in ("arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            pass
    return ImageFont.load_default()


def make_overlay(base: Image.Image, rect, style, rgb, step_no) -> Image.Image:
    W, H = base.size
    k = W / 1920
    pad = int(10 * k)
    x1, y1 = max(0, int(W * rect[0] / 100) - pad), max(0, int(H * rect[1] / 100) - pad)
    x2, y2 = min(W, int(W * (rect[0] + rect[2]) / 100) + pad), min(H, int(H * (rect[1] + rect[3]) / 100) + pad)
    bw, bh = max(10, x2 - x1), max(10, y2 - y1)
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))

    if style == "spotlight":
        mask = Image.new("L", (W, H), 255)
        ImageDraw.Draw(mask).rounded_rectangle([x1, y1, x2, y2], radius=int(22 * k), fill=0)
        mask = mask.filter(ImageFilter.GaussianBlur(radius=max(2, int(14 * k)))).point(lambda p: int(p * 0.62))
        dark = Image.new("RGBA", (W, H), (15, 23, 42, 255))
        dark.putalpha(mask)
        layer = Image.alpha_composite(layer, dark)
        ImageDraw.Draw(layer).rounded_rectangle([x1, y1, x2, y2], radius=int(22 * k), outline=(*rgb, 220),
                                                width=max(2, int(4 * k)))
    elif style == "card":
        scale = max(1.12, min(1.5, 0.42 * W / bw))
        nw, nh = min(W - 40, int(bw * scale)), min(H - 40, int(bh * scale))
        card = base.crop((x1, y1, x2, y2)).resize((nw, nh), Image.LANCZOS)
        cm = Image.new("L", (nw, nh), 0)
        ImageDraw.Draw(cm).rounded_rectangle([0, 0, nw, nh], radius=int(16 * k), fill=255)
        card.putalpha(cm)
        px = max(20, min(W - nw - 20, x1 - (nw - bw) // 2))
        py = max(20, min(H - nh - 20, y1 - (nh - bh) // 2))
        shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).rounded_rectangle([px + 8, py + 14, px + nw + 8, py + nh + 14], radius=int(18 * k),
                                                 fill=(15, 23, 42, 130))
        layer = Image.alpha_composite(layer, shadow.filter(ImageFilter.GaussianBlur(radius=max(3, int(18 * k)))))
        layer.alpha_composite(card, dest=(px, py))
        ImageDraw.Draw(layer).rounded_rectangle([px, py, px + nw, py + nh], radius=int(16 * k), outline=(*rgb, 240),
                                                width=max(2, int(5 * k)))
    elif style == "highlight":
        ImageDraw.Draw(layer).rounded_rectangle([x1, y1, x2, y2], radius=int(12 * k), fill=(*rgb, 90))
    elif style == "underline":
        t = max(3, int(5 * k))
        ImageDraw.Draw(layer).rounded_rectangle([x1, y2 - t // 2, x2, y2 + t], radius=t, fill=(*rgb, 245))
    elif style == "badge":
        r = int(28 * k)
        bx, by = max(r + 6, x1), max(r + 6, y1)
        sh = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(sh).ellipse([bx - r + 3, by - r + 5, bx + r + 3, by + r + 5], fill=(0, 0, 0, 110))
        layer = Image.alpha_composite(layer, sh.filter(ImageFilter.GaussianBlur(radius=max(2, int(6 * k)))))
        d = ImageDraw.Draw(layer)
        d.ellipse([bx - r, by - r, bx + r, by + r], fill=(*rgb, 255), outline=(255, 255, 255, 255), width=max(2, int(4 * k)))
        try:
            d.text((bx, by), str(step_no), fill=(255, 255, 255, 255), font=_font(int(30 * k)), anchor="mm")
        except Exception:
            d.text((bx - 6 * k, by - 8 * k), str(step_no), fill=(255, 255, 255, 255), font=_font(int(30 * k)))
    return layer


def add_presenter(base: Image.Image, photo_path: Path, position: str) -> Image.Image:
    W, H = base.size
    size = int(H * 0.24)
    ph = Image.open(photo_path).convert("RGBA")
    side = min(ph.size)
    ph = ph.crop(((ph.width - side) // 2, (ph.height - side) // 2, (ph.width + side) // 2, (ph.height + side) // 2))
    ph = ph.resize((size, size), Image.LANCZOS)
    m = Image.new("L", (size, size), 0)
    ImageDraw.Draw(m).ellipse([0, 0, size - 1, size - 1], fill=255)
    ring = Image.new("RGBA", (size + 10, size + 10), (0, 0, 0, 0))
    ImageDraw.Draw(ring).ellipse([0, 0, size + 9, size + 9], fill=(255, 255, 255, 255))
    margin = int(H * 0.04)
    x = margin if "gauche" in position else W - size - 10 - margin
    y = margin if "Haut" in position else H - size - 10 - margin
    out = base.copy()
    shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    ImageDraw.Draw(shadow).ellipse([x + 3, y + 6, x + size + 13, y + size + 16], fill=(0, 0, 0, 100))
    out = Image.alpha_composite(out, shadow.filter(ImageFilter.GaussianBlur(6)))
    out.alpha_composite(ring, dest=(x, y))
    out.paste(ph, (x + 5, y + 5), m)
    return out


def smooth(x: float) -> float:
    x = max(0.0, min(1.0, x))
    return x * x * (3 - 2 * x)


def run_ffmpeg(args):
    r = subprocess.run([FFMPEG, "-y", *args], capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError("Erreur ffmpeg :\n" + r.stderr[-1500:])


def render_segment(base, steps, audio, pause, silent_duration, out: Path) -> float:
    """Diapo animée : image par image (fondus doux), diffusée à ffmpeg avec la voix."""
    W, H = base.size
    dur = (audio_duration(audio) + pause) if audio else silent_duration
    layers = [(s["start"], s["end"], make_overlay(base, s["rect"], s["style"], s["rgb"], s["no"])) for s in steps]
    static, cache = base.convert("RGB").tobytes(), {}
    cmd = [FFMPEG, "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{W}x{H}",
           "-r", str(FPS), "-i", "-"]
    cmd += (["-i", str(audio), "-af", f"apad=pad_dur={pause}"] if audio
            else ["-f", "lavfi", "-t", f"{dur:.3f}", "-i", "anullsrc=r=24000:cl=mono"])
    cmd += ["-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-pix_fmt", "yuv420p",
            "-c:a", "aac", "-ar", "24000", "-ac", "1", "-shortest", str(out)]
    log = open(out.with_suffix(".log"), "wb")
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stderr=log)
    try:
        for f in range(int(dur * FPS) + 1):
            t = f / FPS
            active = []
            for li, (a, b, _) in enumerate(layers):
                if a <= t <= b:
                    e = smooth(min((t - a) / FADE, (b - t) / FADE))
                    if e > 0.001:
                        active.append((li, round(e, 2)))
            if not active:
                data = static
            else:
                key = tuple(active)
                data = cache.get(key)
                if data is None:
                    frame = base
                    for li, e in active:
                        ov = layers[li][2]
                        if e < 0.999:
                            ov = ov.copy()
                            ov.putalpha(ov.getchannel("A").point(lambda p, e=e: int(p * e)))
                        frame = Image.alpha_composite(frame, ov)
                    data = frame.convert("RGB").tobytes()
                    if all(e >= 0.999 for _, e in active):
                        cache[key] = data
            proc.stdin.write(data)
    except BrokenPipeError:
        pass
    finally:
        try:
            proc.stdin.close()
        except Exception:
            pass
        code = proc.wait()
        log.close()
    if code != 0:
        raise RuntimeError("Erreur ffmpeg (rendu) :\n" + out.with_suffix(".log").read_text(errors="ignore")[-1200:])
    return dur


def resolve_steps(steps, zones, script, events, audio_dur, dur, G):
    out = []
    for k, s in enumerate(steps):
        rect = zones[s["zone"]]["rect"] if 0 <= s["zone"] < len(zones) else s["rect"]
        trig = (s.get("trigger") or "").strip()
        t = None if (not trig or trig == START_LABEL) else phrase_time(trig, script, events, audio_dur)
        if trig == START_LABEL or not trig:
            start = 0.2
        elif t is None:
            start = (k / max(1, len(steps))) * 0.8 * dur  # phrase modifiée depuis : répartition régulière
        else:
            start = max(0.0, t - 0.1)
        out.append({**s, "rect": rect, "start": start, "rgb": ACCENTS[s.get("color") or G["accent"]]})
    out.sort(key=lambda s: s["start"])
    final = []
    for k, s in enumerate(out):
        nxt = out[k + 1]["start"] if k + 1 < len(out) else dur
        mode = s.get("duration", "auto")
        end = dur if mode == "end" else s["start"] + 3.0 if mode == "fixed3" else min(s["start"] + 5.0, nxt - 0.15)
        s["end"] = min(end, dur)
        if s["end"] - s["start"] >= 0.8:
            s["no"] = len(final) + 1
            final.append(s)
    return final


def render_slide(S, G, i, out: Path):
    W, H = G["res"]
    base = fit_to(S["images"][i], W, H)
    if G["presenter"]:
        base = add_presenter(base, G["presenter"], G["pres_pos"])
    text = S["scripts"][i].strip()
    audio, events, fb = None, [], False
    if text:
        v = get_voice(S, text, G["voice"], G["speed"])
        audio, events, fb = v["path"], v["events"], v["fallback"]
    adur = audio_duration(audio) if audio else 0.0
    dur = adur + G["pause"] if audio else G["silent"]
    steps = resolve_steps(S["steps"][i], S["zones"][i], text, events, adur, dur, G)
    d = render_segment(base, steps, audio, G["pause"], G["silent"], out)
    return d, fb


def assemble(segments, durations, transition, tdur, out: Path):
    n = len(segments)
    if n == 1 or transition == "none":
        lst = out.with_suffix(".txt")
        lst.write_text("".join(f"file '{s.as_posix()}'\n" for s in segments), encoding="utf-8")
        run_ffmpeg(["-f", "concat", "-safe", "0", "-i", str(lst), "-c:v", "copy", "-c:a", "aac", "-b:a", "160k",
                    "-movflags", "+faststart", str(out)])
        return
    inputs, parts, cur_v, cur_a, acc = [], [], "[0:v]", "[0:a]", durations[0]
    for s in segments:
        inputs += ["-i", str(s)]
    for i in range(1, n):
        td = min(tdur, durations[i - 1] * 0.45, durations[i] * 0.45)
        off = max(0.0, acc - td)
        parts.append(f"{cur_v}[{i}:v]xfade=transition={transition}:duration={td:.3f}:offset={off:.3f}[v{i}]")
        parts.append(f"{cur_a}[{i}:a]acrossfade=d={td:.3f}[a{i}]")
        acc = off + durations[i]
        cur_v, cur_a = f"[v{i}]", f"[a{i}]"
    run_ffmpeg([*inputs, "-filter_complex", ";".join(parts), "-map", cur_v, "-map", cur_a,
                "-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-pix_fmt", "yuv420p",
                "-c:a", "aac", "-b:a", "160k", "-movflags", "+faststart", str(out)])


def generate_video(S, G, progress):
    segs, durs, fallback_slides = [], [], []
    n = len(S["images"])
    for i in range(n):
        progress.progress(i / (n + 1), text=f"Diapo {i + 1}/{n} : voix et effets…")
        seg = S["workdir"] / f"seg_{i + 1:03d}.mp4"
        d, fb = render_slide(S, G, i, seg)
        segs.append(seg)
        durs.append(d)
        if fb:
            fallback_slides.append(i + 1)
    progress.progress(n / (n + 1), text="Assemblage et transitions…")
    final = S["workdir"] / "formation.mp4"
    assemble(segs, durs, G["transition"], G["tdur"], final)
    progress.progress(1.0, text="Terminé !")
    return final, fallback_slides


# --------------------------------------------------------------------------
# 5. Interface
# --------------------------------------------------------------------------
def preview_image(S, G, i, active):
    base = fit_to(S["images"][i], 960, 540)
    img = base.copy()
    d = ImageDraw.Draw(img, "RGBA")
    for zi, z in enumerate(S["zones"][i]):
        x, y, w, h = z["rect"]
        d.rectangle([x * 9.6, y * 5.4, (x + w) * 9.6, (y + h) * 5.4], outline=(100, 116, 139, 150), width=1)
        d.ellipse([x * 9.6 - 2, y * 5.4 - 2, x * 9.6 + 20, y * 5.4 + 20], fill=(100, 116, 139, 220))
        d.text((x * 9.6 + 9, y * 5.4 + 9), str(zi + 1), fill=(255, 255, 255, 255), font=_font(13), anchor="mm")
    if active is not None and active < len(S["steps"][i]):
        s = S["steps"][i][active]
        zs = S["zones"][i]
        rect = zs[s["zone"]]["rect"] if 0 <= s["zone"] < len(zs) else s["rect"]
        img = Image.alpha_composite(img, make_overlay(base, rect, s["style"], ACCENTS[s.get("color") or G["accent"]], active + 1))
    return img.convert("RGB")


def clear_widgets(i):
    for k in [k for k in st.session_state if k.startswith(f"w{i}_")]:
        del st.session_state[k]


def short(t, n=70):
    return t if len(t) <= n else t[: n - 1] + "…"


st.set_page_config(page_title="Studio PPT → Vidéo", page_icon="🎬", layout="wide")
st.markdown("<style>.block-container{padding-top:1.5rem;max-width:1400px}</style>", unsafe_allow_html=True)
st.title("🎬 Studio PPT → Vidéo de formation")

with st.sidebar:
    st.header("🎨 Style")
    preset_name = st.selectbox("Style de la vidéo", list(PRESETS))
    with st.expander("Personnaliser"):
        accent_sel = st.selectbox("Couleur d'accent", ["Selon le style"] + list(ACCENTS))
        trans_sel = st.selectbox("Transition entre diapos", ["Selon le style"] + list(TRANSITIONS))
        fx_sel = st.multiselect("Effets utilisés (alternés)", list(STYLES), help="Vide = selon le style")
        max_steps = st.slider("Mises en avant par diapo (auto)", 1, 5, 3)
    st.header("🎙️ Voix")
    voice_label = st.selectbox("Voix", list(VOICES))
    speed = st.slider("Vitesse (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause en fin de diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    st.header("⚙️ Sortie")
    quality = st.selectbox("Qualité", list(QUALITY))
    silent = st.slider("Durée d'une diapo sans voix (s)", 1.0, 10.0, 3.0, step=0.5)
    with st.expander("Photo de la présentatrice (optionnel)"):
        photo = st.file_uploader("Portrait", type=["png", "jpg", "jpeg", "webp"])
        pres_pos = st.selectbox("Position", ["Bas droite", "Bas gauche", "Haut droite"])

P = PRESETS[preset_name]
G = {
    "voice": VOICES[voice_label], "speed": speed, "pause": pause, "silent": silent, "res": QUALITY[quality],
    "styles": [STYLES[s] for s in fx_sel] or P["styles"],
    "accent": P["accent"] if accent_sel == "Selon le style" else accent_sel,
    "transition": P["transition"] if trans_sel == "Selon le style" else TRANSITIONS[trans_sel],
    "tdur": P["tdur"] if trans_sel == "Selon le style" else 0.6,
    "max_steps": max_steps, "presenter": None, "pres_pos": pres_pos,
}

uploaded = st.file_uploader("① Charge ton PowerPoint (.pptx) ou ton PDF", type=["pptx", "pdf"])
if not uploaded:
    st.info("**3 étapes** : ① charge ta présentation · ② relis le texte de la voix off, « Auto » place les mises en "
            "avant · ③ génère la vidéo. Tout est gratuit.")
    st.stop()

file_id = hashlib.md5(uploaded.getvalue()).hexdigest()
S = st.session_state.get("S")
if not S or S["file_id"] != file_id:
    with st.spinner("Conversion des diapos…"):
        try:
            workdir, images, scripts, zones = prepare_document(uploaded)
        except Exception as e:
            st.error(str(e))
            st.stop()
    S = {"file_id": file_id, "workdir": workdir, "images": images, "scripts": scripts, "zones": zones,
         "steps": [[] for _ in images], "voice": {}, "rot": 0}
    st.session_state["S"] = S
    st.session_state["slide"] = 0
    st.session_state.pop("nav_sel", None)
    st.session_state.pop("video", None)
if photo is not None:
    pp = S["workdir"] / f"presenter_{photo.name}"
    pp.write_bytes(photo.getvalue())
    G["presenter"] = pp

n = len(S["images"])
if n == 0:
    st.error("Aucune diapo n'a été détectée dans ce fichier.")
    st.stop()


def clamp(v):
    try:
        v = int(v)
    except Exception:
        v = 0
    return max(0, min(n - 1, v))


cur = clamp(st.session_state.get("slide", 0))
st.session_state["slide"] = cur


def go(delta):
    new = clamp(st.session_state.get("slide", 0) + delta)
    st.session_state["slide"] = new
    st.session_state["nav_sel"] = new


def jump():
    st.session_state["slide"] = clamp(st.session_state.get("nav_sel", 0))


# ---- ② barre de navigation ----
top = st.columns([1.5, 6])
if top[0].button("✨ Auto : toutes les diapos", use_container_width=True,
                 help="Place automatiquement les mises en avant à partir du texte de la voix off."):
    for k in range(n):
        S["steps"][k], S["rot"] = auto_steps(S["scripts"][k], S["zones"][k], G["styles"], G["max_steps"], S["rot"])
        clear_widgets(k)
    st.toast("Mises en avant placées : vérifie diapo par diapo.", icon="✨")
nav = st.columns([1.3, 6, 1.3])
nav[0].button("◀ Précédente", on_click=go, args=(-1,), disabled=cur == 0, use_container_width=True)
nav[2].button("Suivante ▶", on_click=go, args=(1,), disabled=cur >= n - 1, use_container_width=True)
nav[1].selectbox("Diapo", list(range(n)), index=cur, key="nav_sel", on_change=jump, label_visibility="collapsed",
                 format_func=lambda k: f"Diapo {k + 1} / {n}   ·   {len(S['steps'][k])} mise(s) en avant"
                 + ("   ·   sans voix" if not S["scripts"][k].strip() else ""))

i = cur
zones, steps = S["zones"][i], S["steps"][i]
left, right = st.columns([1.15, 1])

with right:
    st.markdown("##### 🎙️ Voix off")
    S["scripts"][i] = st.text_area("Texte lu par la voix", value=S["scripts"][i], key=f"w{i}_script", height=140,
                                   label_visibility="collapsed")
    script = S["scripts"][i]
    st.markdown("##### 🎯 Mises en avant")
    b = st.columns(3)
    if b[0].button("✨ Auto", key=f"w{i}_auto", use_container_width=True, help="Propose les mises en avant de cette diapo"):
        S["steps"][i], S["rot"] = auto_steps(script, zones, G["styles"], G["max_steps"], S["rot"])
        clear_widgets(i)
        st.rerun()
    if b[1].button("➕ Ajouter", key=f"w{i}_add", use_container_width=True):
        trig = trigger_options(script)
        used = {s["trigger"] for s in steps}
        free_trig = next((t for t in trig[1:] if t not in used), trig[0])
        free_zone = next((z for z in range(len(zones)) if z not in {s["zone"] for s in steps}), FREE_ZONE)
        steps.append({"trigger": free_trig, "zone": free_zone,
                      "rect": list(zones[free_zone]["rect"]) if free_zone >= 0 else [20.0, 30.0, 60.0, 20.0],
                      "style": G["styles"][len(steps) % len(G["styles"])], "color": None, "duration": "auto"})
        clear_widgets(i)
        st.rerun()
    if b[2].button("🗑️ Tout effacer", key=f"w{i}_clr", use_container_width=True, disabled=not steps):
        S["steps"][i] = []
        clear_widgets(i)
        st.rerun()

    triggers = trigger_options(script)
    zone_opts = list(range(len(zones))) + [FREE_ZONE]
    for idx, s in enumerate(steps):
        with st.container(border=True):
            h = st.columns([8, 1])
            h[0].markdown(f"**Étape {idx + 1}**")
            if h[1].button("✕", key=f"w{i}_del{idx}", help="Supprimer cette étape"):
                steps.pop(idx)
                clear_widgets(i)
                st.rerun()
            c = st.columns([2.2, 1.7, 1.3])
            t_opts = triggers if s["trigger"] in triggers else [s["trigger"]] + triggers
            s["trigger"] = c[0].selectbox("Quand la voix dit…", t_opts, index=t_opts.index(s["trigger"]),
                                          format_func=short, key=f"w{i}_t{idx}")
            z_idx = zone_opts.index(s["zone"]) if s["zone"] in zone_opts else len(zone_opts) - 1
            s["zone"] = c[1].selectbox("Zone", zone_opts, index=z_idx, key=f"w{i}_z{idx}",
                                       format_func=lambda z: "Zone libre" if z == FREE_ZONE else f"{z + 1} · {short(zones[z]['text'], 26)}")
            names = list(STYLES)
            cur_name = STYLE_NAMES.get(s["style"], names[0])
            s["style"] = STYLES[c[2].selectbox("Effet", names, index=names.index(cur_name), key=f"w{i}_s{idx}")]
            if s["zone"] == FREE_ZONE:
                x, y, w, h_ = s["rect"]
                x0, y0 = max(0, min(99, int(x))), max(0, min(99, int(y)))
                xr = st.slider("Position horizontale (%)", 0, 100, (x0, max(x0 + 1, min(100, int(x + w)))), key=f"w{i}_x{idx}")
                yr = st.slider("Position verticale (%)", 0, 100, (y0, max(y0 + 1, min(100, int(y + h_)))), key=f"w{i}_y{idx}")
                s["rect"] = [float(xr[0]), float(yr[0]), float(max(2, xr[1] - xr[0])), float(max(2, yr[1] - yr[0]))]
            with st.expander("Options"):
                o = st.columns(2)
                col_opts = ["Couleur du style"] + list(ACCENTS)
                cc = o[0].selectbox("Couleur", col_opts, index=col_opts.index(s["color"]) if s.get("color") in ACCENTS else 0,
                                    key=f"w{i}_c{idx}")
                s["color"] = None if cc == "Couleur du style" else cc
                d_names = list(DURATIONS)
                cur_d = next((k for k, v in DURATIONS.items() if v == s.get("duration", "auto")), d_names[0])
                s["duration"] = DURATIONS[o[1].selectbox("Maintien", d_names, index=d_names.index(cur_d), key=f"w{i}_d{idx}")]

    if not zones:
        st.caption("Aucune zone de texte détectée (PDF image ?) : utilise « Zone libre » pour entourer un élément.")
    if st.button("▶ Aperçu vidéo de cette diapo", key=f"w{i}_prev", type="secondary", use_container_width=True):
        with st.spinner("Génération de l'aperçu (la voix est mise en cache pour la suite)…"):
            try:
                out = S["workdir"] / f"preview_{i}.mp4"
                _, fb = render_slide(S, G, i, out)
                st.video(out.read_bytes())
                if fb:
                    st.warning("Voix de secours utilisée (le service Microsoft n'a pas répondu).")
            except Exception as e:
                st.error(f"Échec de l'aperçu : {e}")

with left:
    active = None
    if steps:
        active = st.radio("Aperçu de l'étape", list(range(len(steps))), horizontal=True, key=f"w{i}_active",
                          format_func=lambda k: f"Étape {k + 1}")
    st.image(preview_image(S, G, i, active), use_container_width=True)
    st.caption("Les cadres numérotés sont les zones détectées. Pour entourer autre chose (image, schéma), "
               "choisis « Zone libre » dans l'étape.")

# ---- ③ génération ----
st.divider()
mute = sum(1 for t in S["scripts"] if not t.strip())
if mute:
    st.caption(f"{mute} diapo(s) sans texte : elles seront affichées {silent:g} s sans voix.")
if st.button("③ 🎬 Générer la vidéo complète", type="primary", use_container_width=True):
    progress = st.progress(0.0, text="Initialisation…")
    try:
        final, fb_slides = generate_video(S, G, progress)
        st.session_state["video"] = final.read_bytes()
        if fb_slides:
            st.warning("Voix de secours (Google) utilisée sur les diapos : " + ", ".join(map(str, fb_slides))
                       + ". Relance plus tard pour retrouver la voix choisie.")
    except Exception as e:
        st.error(f"Échec de la génération : {e}")

if st.session_state.get("video"):
    st.success("Vidéo prête !")
    st.video(st.session_state["video"])
    st.download_button("⬇️ Télécharger la vidéo (MP4)", st.session_state["video"],
                       file_name=Path(uploaded.name).stem + ".mp4", mime="video/mp4", use_container_width=True)
