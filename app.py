"""
PPT2Video - Transforme un PowerPoint ou un PDF en vidéo de formation avec voix off.
100 % gratuit : edge-tts (voix), ffmpeg (via imageio-ffmpeg), PyMuPDF, LibreOffice (pour les PPTX).

Lancement :  streamlit run app.py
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
from PIL import Image, ImageChops, ImageDraw, ImageEnhance, ImageFilter
from pptx import Presentation

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()

VOICES = {
    "Denise (femme, France)": "fr-FR-DeniseNeural",
    "Eloise (femme, France)": "fr-FR-EloiseNeural",
    "Henri (homme, France)": "fr-FR-HenriNeural",
    "Vivienne (femme, multilingue)": "fr-FR-VivienneMultilingualNeural",
    "Remy (homme, multilingue)": "fr-FR-RemyMultilingualNeural",
}

W, H, FPS, FADE = 1280, 720, 25, 0.45  # vidéo 720p, 25 images/s, durée des fondus (s)
VIDEO_FILTER = (
    f"scale={W}:{H}:force_original_aspect_ratio=decrease,"
    f"pad={W}:{H}:(ow-iw)/2:(oh-ih)/2:color=white,format=yuv420p"
)
EFFECTS = {
    "Grisé autour de la zone": "spot",
    "Surlignage": "marker",
    "Zoom": "zoom",
    "Encadrement": "frame",
    "Flou autour de la zone": "blur",
}


# --------------------------------------------------------------------------
# Conversion des documents
# --------------------------------------------------------------------------
def find_soffice():
    path = shutil.which("soffice") or shutil.which("libreoffice")
    if path:
        return path
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


def pptx_to_pdf(pptx_path: Path, outdir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice n'est pas installé (gratuit : libreoffice.org). "
            "Sinon, exporte ton PowerPoint en PDF (Fichier > Exporter > PDF) "
            "et charge le PDF ici."
        )
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx_path)],
        check=True,
        timeout=600,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return outdir / (pptx_path.stem + ".pdf")


def read_pptx_notes(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    notes = []
    for slide in prs.slides:
        text = ""
        if slide.has_notes_slide:
            text = slide.notes_slide.notes_text_frame.text.strip()
        notes.append(text)
    return notes


BULLET = re.compile(r"^\s*([•·▪●■◦○\-–—✓✔➢►]|\d+[.)])\s*")


def page_candidates(page, zoom):
    """Zones de texte 'utiles' : sans titre ni pied de page, une zone par puce."""
    ph = page.rect.height
    raw = []
    for blk in page.get_text("dict")["blocks"]:
        if blk.get("type") != 0 or not blk.get("lines"):
            continue
        lines = []
        for ln in blk["lines"]:
            t = " ".join("".join(s["text"] for s in ln["spans"]).split())
            if t:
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
            elif n_bullets >= 2:
                groups[-1][0].append(t); groups[-1][1].append(bb)
            else:
                if not groups:
                    groups.append([[], [], size])
                groups[0][0].append(t); groups[0][1].append(bb); groups[0][2] = max(groups[0][2], size)
        for texts, bbs, size in groups:
            x0, y0 = min(b[0] for b in bbs), min(b[1] for b in bbs)
            x1, y1 = max(b[2] for b in bbs), max(b[3] for b in bbs)
            items.append((x0, y0, x1, y1, " ".join(texts), size))

    out = []
    for x0, y0, x1, y1, txt, size in items:
        if len(txt) < 3 or not re.search(r"[A-Za-zÀ-ÿ]{3}", txt):
            continue
        if y0 < 0.16 * ph or y1 > 0.94 * ph:  # titre en haut, pied de page / numéro en bas
            continue
        if size >= 0.98 * max_size and y0 < 0.35 * ph:
            continue  # grand texte du haut = titre
        out.append(((x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom), re.sub(BULLET, "", txt)))
    return out


def pdf_to_slides(pdf_path: Path, outdir: Path):
    """Retourne (images PNG, textes de chaque page, zones de texte utiles avec position en pixels)."""
    images, texts, all_blocks = [], [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        zoom = 1920 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        texts.append(" ".join(page.get_text().split()))
        all_blocks.append(page_candidates(page, zoom))
    doc.close()
    return images, texts, all_blocks


def prepare_document(uploaded):
    """Convertit le fichier chargé en images + textes de voix off proposés."""
    workdir = Path(tempfile.mkdtemp(prefix="ppt2video_"))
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

    images, page_texts, blocks = pdf_to_slides(pdf, workdir)

    scripts = []
    for i in range(len(images)):
        note = notes[i] if notes and i < len(notes) else ""
        # Notes du présentateur en priorité, sinon texte de la diapo comme base à corriger
        scripts.append(note or (page_texts[i] if i < len(page_texts) else ""))
    return workdir, images, scripts, blocks


# --------------------------------------------------------------------------
# Voix et vidéo
# --------------------------------------------------------------------------
FALLBACK_USED = []  # diapos pour lesquelles la voix de secours a été utilisée


async def _tts_once(text, voice, rate, out_path, boundary):
    """Un essai de génération de voix ; renvoie les instants des mots si le serveur les fournit."""
    try:
        comm = edge_tts.Communicate(text, voice, rate=rate, **({"boundary": boundary} if boundary else {}))
    except TypeError:
        comm = edge_tts.Communicate(text, voice, rate=rate)
    events, got_audio = [], False
    with open(out_path, "wb") as f:
        async for chunk in comm.stream():
            if chunk["type"] == "audio":
                got_audio = True
                f.write(chunk["data"])
            elif chunk["type"] in ("WordBoundary", "SentenceBoundary"):
                events.append((chunk["offset"] / 1e7, chunk.get("text", "")))
    if not got_audio:
        raise RuntimeError("Aucun son reçu")
    return events


def chunk_text(text, limit=400):
    """Découpe le texte en morceaux courts : le service de voix coupe la connexion sur les longs textes."""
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


def fallback_voice(text, out_path):
    """Voix de secours gratuite (Google), utilisée si le service Microsoft refuse de répondre."""
    from gtts import gTTS
    gTTS(text, lang="fr").save(str(out_path))


def synthesize(text, voice, speed_pct, out_path: Path, slide_no=0):
    rate = f"{speed_pct:+d}%"
    parts, events, offset = [], [], 0.0
    for n, chunk in enumerate(chunk_text(text)):
        part = out_path.with_name(f"{out_path.stem}_p{n}.mp3")
        ev, last_err = None, None
        for attempt in range(4):  # 1er essai avec les instants des mots, les suivants en mode simple
            try:
                ev = asyncio.run(_tts_once(chunk, voice, rate, part, "WordBoundary" if attempt == 0 else None))
                break
            except Exception as e:
                last_err = e
                time.sleep(1.5 * (attempt + 1))
        if ev is None:
            try:
                fallback_voice(chunk, part)
                ev = []
                FALLBACK_USED.append(slide_no)
            except Exception as e2:
                raise RuntimeError(
                    "La voix n'a pas pu être générée (service Microsoft puis service de secours). "
                    f"Réessaie dans quelques minutes. Détail : {last_err} / {e2}"
                )
        events += [(offset + t, tx) for t, tx in ev]
        offset += audio_duration(part)
        parts.append(part)
    with open(out_path, "wb") as f:
        for p in parts:
            f.write(p.read_bytes())
    return events


def run_ffmpeg(args):
    result = subprocess.run([FFMPEG, "-y", *args], capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError("Erreur ffmpeg :\n" + result.stderr[-1500:])


def audio_duration(path: Path) -> float:
    r = subprocess.run([FFMPEG, "-i", str(path)], capture_output=True, text=True)
    m = re.search(r"Duration: (\d+):(\d+):(\d+\.?\d*)", r.stderr)
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else 0.0


def build_segment(image: Path, audio: Path | None, pause: float, silent_duration: float, out: Path):
    """Diapo fixe : une image + la voix (ou du silence)."""
    common_out = [
        "-vf", VIDEO_FILTER,
        "-c:v", "libx264", "-preset", "veryfast", "-r", str(FPS),
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-shortest", str(out),
    ]
    if audio is not None:
        args = ["-loop", "1", "-framerate", str(FPS), "-i", str(image), "-i", str(audio),
                "-af", f"apad=pad_dur={pause}", *common_out]
    else:
        args = ["-loop", "1", "-framerate", str(FPS), "-i", str(image),
                "-f", "lavfi", "-t", str(silent_duration), "-i", "anullsrc=r=24000:cl=mono", *common_out]
    run_ffmpeg(args)


# --------------------------------------------------------------------------
# Choix des moments forts : seulement les infos essentielles, une seule fois chacune
# --------------------------------------------------------------------------
STOP = set(
    "dans pour avec sans cette elle elles nous vous leur leurs sont etre avoir aussi mais donc ainsi "
    "plus tres tout tous toute toutes comme chez entre vers sous doit faire fait peut".split()
)
# mots qui signalent une info essentielle (consigne, danger, obligation...)
KEY_WORDS = {"obliga", "interd", "jamais", "danger", "attent", "import", "toujou", "risque", "strict", "imperat"}


def tokens(text: str) -> set:
    t = unicodedata.normalize("NFD", text.lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return {w[:6] for w in re.findall(r"[a-z0-9]{4,}", t) if w not in STOP}


def split_sentences(text: str):
    parts = re.split(r"(?<=[.!?…;:])\s+|\n+", text.strip())
    return [p.strip() for p in parts if p.strip()]


def sentence_times(sentences, total: float, events=None):
    """Début/fin de chaque phrase : instants réels de la voix si disponibles, sinon estimation."""
    counts = [len(re.sub(r"[\W_]", "", s)) for s in sentences]
    if events:
        ev_cum, c = [], 0
        for _, tx in events:
            ev_cum.append(c)
            c += len(re.sub(r"[\W_]", "", tx))
        if c and abs(c - sum(counts)) <= 0.15 * sum(counts):
            starts, cum = [], 0
            for n in counts:
                idx = max(i for i, v in enumerate(ev_cum) if v <= cum)
                starts.append(events[idx][0])
                cum += n
            ends = starts[1:] + [total]
            return list(zip(starts, ends))
    weights = [len(s) + 6 * len(re.findall(r"[,;:.!?…]", s)) for s in sentences]
    tot, t, times = sum(weights) or 1, 0.0, []
    for w in weights:
        d = total * w / tot
        times.append((t, t + d))
        t += d
    return times


def match_block(sentence: str, blocks):
    """Zone de la diapo dont la phrase reprend les mots-clés. Retourne (index, score) ou (None, 0)."""
    s = tokens(sentence)
    best, best_score = None, 0.0
    for i, (_, txt) in enumerate(blocks):
        b = tokens(txt)
        inter = len(s & b)
        if not b or not inter or (len(b) > 1 and inter < 2):
            continue
        cover = inter / len(b)
        if cover < 0.5:
            continue
        score = cover + 0.1 * inter / math.sqrt(len(s) * len(b))
        if score > best_score:
            best, best_score = i, score
    return best, best_score


def plan_effects(sentences, times, blocks, total, allowed, max_effects, counter):
    """Garde les 1 à N zones les plus essentielles, chacune mise en avant une seule fois."""
    best_per_block = {}
    for si, s in enumerate(sentences):
        bi, score = match_block(s, blocks)
        if bi is None:
            continue
        score += 0.2 * bool(tokens(s) & KEY_WORDS)
        if bi not in best_per_block or score > best_per_block[bi][0]:
            best_per_block[bi] = (score, si)
    chosen = sorted(best_per_block.items(), key=lambda kv: -kv[1][0])[:max_effects]
    chosen.sort(key=lambda kv: kv[1][1])  # ordre chronologique

    effects = []
    for k, (bi, (_, si)) in enumerate(chosen):
        start = times[si][0] + 0.1
        end = max(times[si][1], start + 2.6)
        if k + 1 < len(chosen):
            end = min(end, times[chosen[k + 1][1][1]][0] - 0.3)
        end = min(end, total)
        if end - start < 1.2:
            continue
        x0, y0, x1, y1 = blocks[bi][0]
        small = (x1 - x0) * (y1 - y0) < 0.30 * 1920 * 1080
        if (x1 - x0) * (y1 - y0) > 0.55 * 1920 * 1080:
            continue  # zone trop grande : la mettre en avant n'apporte rien
        eff = allowed[counter % len(allowed)]
        counter += 1
        if eff == "zoom" and not small:
            eff = "spot" if "spot" in allowed else "frame"
        effects.append((start, end, eff, blocks[bi][0]))
    return effects, counter


# --------------------------------------------------------------------------
# Rendu des effets (fondus progressifs, 25 images/s)
# --------------------------------------------------------------------------
def fit_canvas(img: Image.Image):
    """Place la diapo sur un fond blanc 1920x1080 ; retourne (canvas, échelle, décalage x, décalage y)."""
    img = img.convert("RGB")
    s = min(1920 / img.width, 1080 / img.height)
    r = img.resize((round(img.width * s), round(img.height * s)), Image.LANCZOS)
    canvas = Image.new("RGB", (1920, 1080), "white")
    ox, oy = (1920 - r.width) // 2, (1080 - r.height) // 2
    canvas.paste(r, (ox, oy))
    return canvas, s, ox, oy


def smooth(x: float) -> float:
    x = max(0.0, min(1.0, x))
    return x * x * (3 - 2 * x)


def render_effect(effect, bbox, e, hi, lo, dimmed, blurred):
    """Image 1280x720 de l'effet à l'intensité e (0 = diapo normale, 1 = effet complet)."""
    k = W / 1920
    pad = 14
    box = (max(0, int((bbox[0] - pad) * k)), max(0, int((bbox[1] - pad) * k)),
           min(W, int((bbox[2] + pad) * k)), min(H, int((bbox[3] + pad) * k)))
    if effect == "zoom":
        bw, bh = bbox[2] - bbox[0], bbox[3] - bbox[1]
        tw = min(1920, max(bw * 1.35, bh * 1.35 * 16 / 9, 1920 / 1.9))
        th = tw * 9 / 16
        cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
        tx0 = min(max(0, cx - tw / 2), 1920 - tw)
        ty0 = min(max(0, cy - th / 2), 1080 - th)
        win = (tx0 * e, ty0 * e, 1920 + (tx0 + tw - 1920) * e, 1080 + (ty0 + th - 1080) * e)
        return hi.resize((W, H), Image.BICUBIC, box=win)
    if effect == "spot":
        out = Image.blend(lo, dimmed, e)
        out.paste(lo.crop(box), box)
        return out
    if effect == "blur":
        out = Image.blend(lo, blurred, e)
        out.paste(lo.crop(box), box)
        return out
    if effect == "marker":
        region = lo.crop(box)
        tint = ImageChops.multiply(region, Image.new("RGB", region.size, (255, 222, 70)))
        out = lo.copy()
        out.paste(Image.blend(region, tint, e), box)
        return out
    # encadrement orange
    drawn = lo.copy()
    ImageDraw.Draw(drawn).rounded_rectangle(box, radius=12, outline=(255, 122, 0), width=5)
    return Image.blend(lo, drawn, e)


def build_segment_animated(hi, effects, audio: Path, pause: float, dim: float, out: Path):
    lo = hi.resize((W, H), Image.BICUBIC)
    dimmed = ImageEnhance.Brightness(lo).enhance(dim)
    blurred = ImageEnhance.Brightness(lo.filter(ImageFilter.GaussianBlur(6))).enhance(0.9)
    duration = audio_duration(audio) + pause
    n_frames = int(duration * FPS) + 1
    static = lo.tobytes()
    log = open(out.with_suffix(".log"), "wb")
    proc = subprocess.Popen(
        [FFMPEG, "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{W}x{H}",
         "-r", str(FPS), "-i", "-", "-i", str(audio), "-af", f"apad=pad_dur={pause}",
         "-c:v", "libx264", "-preset", "veryfast", "-pix_fmt", "yuv420p",
         "-c:a", "aac", "-ar", "24000", "-ac", "1", "-shortest", str(out)],
        stdin=subprocess.PIPE, stderr=log,
    )
    try:
        for f in range(n_frames):
            t = f / FPS
            data = static
            for a, b, eff, bbox in effects:
                if a <= t <= b:
                    e = smooth(min((t - a) / FADE, (b - t) / FADE))
                    if e > 0.001:
                        data = render_effect(eff, bbox, e, hi, lo, dimmed, blurred).tobytes()
                    break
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
        raise RuntimeError("Erreur ffmpeg (rendu des effets) :\n" + out.with_suffix(".log").read_text(errors="ignore")[-1200:])


def generate_video(workdir, images, scripts, blocks, voice, speed_pct, pause, silent_duration,
                   allowed, max_effects, dim, progress):
    segments, stats, counter = [], [], 0
    total = len(images)
    for i, (img, text) in enumerate(zip(images, scripts)):
        progress.progress(i / total, text=f"Diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (text or "").strip()
        if not text:
            build_segment(img, None, pause, silent_duration, seg)
        else:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            events = synthesize(text, voice, speed_pct, audio, i + 1)
            effects = []
            if allowed and blocks[i]:
                hi, s, ox, oy = fit_canvas(Image.open(img))
                fitted = [((b[0] * s + ox, b[1] * s + oy, b[2] * s + ox, b[3] * s + oy), t) for b, t in blocks[i]]
                d = audio_duration(audio)
                sentences = split_sentences(text)
                effects, counter = plan_effects(
                    sentences, sentence_times(sentences, d, events), fitted, d, allowed, max_effects, counter)
            if effects:
                build_segment_animated(hi, effects, audio, pause, dim, seg)
                stats.append((i + 1, [e[2] for e in effects]))
            else:
                build_segment(img, audio, pause, silent_duration, seg)
        segments.append(seg)

    progress.progress(0.95, text="Assemblage de la vidéo…")
    list_file = workdir / "segments.txt"
    list_file.write_text("".join(f"file '{s.as_posix()}'\n" for s in segments), encoding="utf-8")
    final = workdir / "formation.mp4"
    run_ffmpeg(["-f", "concat", "-safe", "0", "-i", str(list_file),
                "-c:v", "libx264", "-preset", "veryfast", "-crf", "21", "-pix_fmt", "yuv420p",
                "-c:a", "aac", "-b:a", "128k", str(final)])
    progress.progress(1.0, text="Terminé")
    return final, stats


# --------------------------------------------------------------------------
# Interface
# --------------------------------------------------------------------------
st.set_page_config(page_title="PPT → Vidéo", page_icon="🎬", layout="wide")
st.title("🎬 Transformer un PowerPoint ou un PDF en vidéo de formation")

with st.sidebar:
    st.header("Réglages")
    voice_label = st.selectbox("Voix", list(VOICES.keys()))
    speed = st.slider("Vitesse de la voix (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause après chaque diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    silent_duration = st.slider("Durée d'une diapo sans texte (s)", 1.0, 10.0, 3.0, step=0.5)
    st.subheader("Effets dynamiques")
    chosen_effects = st.multiselect(
        "Effets utilisés (alternés d'une info à l'autre)", list(EFFECTS.keys()), default=list(EFFECTS.keys()),
        help="Laisse vide pour des diapos fixes.",
    )
    max_effects = st.slider("Infos mises en avant par diapo (maximum)", 1, 5, 3)
    dim = st.slider("Intensité du grisé", 0.2, 0.9, 0.5, step=0.05)
    st.caption(
        "Les notes du présentateur sont utilisées comme voix off. "
        "S'il n'y en a pas, le texte de la diapo est proposé : à adapter pour une voix naturelle."
    )

uploaded = st.file_uploader("Charge ton PowerPoint (.pptx) ou ton PDF", type=["pptx", "pdf"])

if uploaded:
    file_id = hashlib.md5(uploaded.getvalue()).hexdigest()
    if st.session_state.get("file_id") != file_id:
        for k in ("file_id", "workdir", "images", "video", "effects_log", "stats"):
            st.session_state.pop(k, None)
        with st.spinner("Conversion des diapos en images…"):
            try:
                workdir, images, scripts, blocks = prepare_document(uploaded)
            except Exception as e:
                st.error(str(e))
                st.stop()
        st.session_state.update(file_id=file_id, workdir=workdir, images=images, blocks=blocks)
        for i, s in enumerate(scripts):
            st.session_state[f"script_{file_id}_{i}"] = s

    images = st.session_state["images"]
    st.subheader(f"{len(images)} diapos : relis et corrige le texte de la voix off")
    scripts = []
    for i, img in enumerate(images):
        col1, col2 = st.columns([1, 2])
        col1.image(str(img), caption=f"Diapo {i + 1}")
        scripts.append(
            col2.text_area(
                f"Voix off diapo {i + 1} (vide = diapo muette)",
                key=f"script_{file_id}_{i}",
                height=160,
            )
        )

    if st.button("🎬 Générer la vidéo", type="primary"):
        progress = st.progress(0.0, text="Démarrage…")
        try:
            final, stats = generate_video(
                st.session_state["workdir"], images, scripts, st.session_state["blocks"],
                VOICES[voice_label], speed, pause, silent_duration,
                [EFFECTS[c] for c in chosen_effects], max_effects, dim, progress,
            )
            st.session_state["video"] = final.read_bytes()
            st.session_state["effects_log"] = stats
        except Exception as e:
            st.error(f"Échec de la génération : {e}")

    if st.session_state.get("video"):
        stats = st.session_state.get("effects_log") or []
        if FALLBACK_USED:
            st.warning(
                "Le service de voix Microsoft n'a pas répondu pour la diapo "
                + ", ".join(str(n) for n in sorted(set(FALLBACK_USED)))
                + " : une voix de secours (Google, plus simple, sans réglage de vitesse) a été utilisée. "
                "Relance la génération plus tard pour retrouver la voix choisie."
            )
        if stats:
            st.caption("Effets utilisés : " + " · ".join(f"diapo {n} : {', '.join(map(str, kinds))}" for n, kinds in stats))
        elif chosen_effects:
            st.info(
                "Aucun effet n'a pu être placé : reprends dans ta voix off les mots-clés des puces de la diapo, "
                "ou vérifie que le PDF contient du vrai texte (pas une image)."
            )
        st.video(st.session_state["video"])
        st.download_button(
            "⬇️ Télécharger la vidéo (MP4)",
            st.session_state["video"],
            file_name=Path(uploaded.name).stem + ".mp4",
            mime="video/mp4",
        )
