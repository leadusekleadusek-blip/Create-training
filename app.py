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
import unicodedata
from pathlib import Path

import edge_tts
import fitz  # PyMuPDF
import imageio_ffmpeg
import streamlit as st
from PIL import Image, ImageDraw, ImageEnhance
from pptx import Presentation

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()

VOICES = {
    "Denise (femme, France)": "fr-FR-DeniseNeural",
    "Eloise (femme, France)": "fr-FR-EloiseNeural",
    "Henri (homme, France)": "fr-FR-HenriNeural",
    "Vivienne (femme, multilingue)": "fr-FR-VivienneMultilingualNeural",
    "Remy (homme, multilingue)": "fr-FR-RemyMultilingualNeural",
}

VIDEO_FILTER = (
    "scale=1920:1080:force_original_aspect_ratio=decrease,"
    "pad=1920:1080:(ow-iw)/2:(oh-ih)/2:color=white,format=yuv420p"
)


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


def pdf_to_slides(pdf_path: Path, outdir: Path):
    """Retourne (images PNG, textes de chaque page, blocs de texte avec leur position en pixels)."""
    images, texts, all_blocks = [], [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        zoom = 1920 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        texts.append(" ".join(page.get_text().split()))
        blocks = []
        for x0, y0, x1, y1, txt, _no, kind in page.get_text("blocks"):
            txt = " ".join(txt.split())
            if kind == 0 and len(txt) >= 3:
                blocks.append(((x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom), txt))
        all_blocks.append(blocks)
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
async def _tts(text, voice, rate, out_path):
    await edge_tts.Communicate(text, voice, rate=rate).save(str(out_path))


def synthesize(text, voice, speed_pct, out_path: Path):
    rate = f"{speed_pct:+d}%"
    asyncio.run(_tts(text, voice, rate, out_path))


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
        "-c:v", "libx264", "-tune", "stillimage", "-r", "25",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-shortest", str(out),
    ]
    if audio is not None:
        args = [
            "-loop", "1", "-framerate", "25", "-i", str(image),
            "-i", str(audio),
            "-af", f"apad=pad_dur={pause}",
            *common_out,
        ]
    else:
        args = [
            "-loop", "1", "-framerate", "25", "-i", str(image),
            "-f", "lavfi", "-t", str(silent_duration), "-i", "anullsrc=r=24000:cl=mono",
            *common_out,
        ]
    run_ffmpeg(args)


# --------------------------------------------------------------------------
# Synchronisation voix / diapo : la zone évoquée est mise en avant
# --------------------------------------------------------------------------
STOP = set(
    "dans pour avec sans cette elle elles nous vous leur leurs sont etre avoir aussi mais donc ainsi "
    "plus tres tout tous toute toutes comme chez entre vers sous doit faire fait peut".split()
)


def tokens(text: str) -> set:
    t = unicodedata.normalize("NFD", text.lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return {w[:6] for w in re.findall(r"[a-z0-9]{4,}", t) if w not in STOP}


def split_sentences(text: str):
    parts = re.split(r"(?<=[.!?…;:])\s+|\n+", text.strip())
    return [p.strip() for p in parts if p.strip()]


def sentence_times(sentences, total: float):
    """Répartit la durée de la voix entre les phrases (proportionnel à leur longueur + pauses)."""
    weights = [len(s) + 6 * len(re.findall(r"[,;:.!?…]", s)) for s in sentences]
    tot = sum(weights) or 1
    times, t = [], 0.0
    for w in weights:
        d = total * w / tot
        times.append((t, t + d))
        t += d
    return times


def best_block(sentence: str, blocks, threshold=0.35):
    """Bloc de texte de la diapo dont les mots ressemblent le plus à la phrase dite."""
    s = tokens(sentence)
    best, best_score = None, 0.0
    for bbox, txt in blocks:
        b = tokens(txt)
        inter = len(s & b)
        if not inter:
            continue
        score = inter / math.sqrt(len(s) * len(b))
        if score > best_score:
            best, best_score = bbox, score
    return best if best_score >= threshold else None


def render_frame(base: Image.Image, bbox, dim: float, out: Path):
    """Diapo entière, ou diapo assombrie avec la zone évoquée en lumière et encadrée en orange."""
    if bbox is None:
        base.save(out)
        return
    w, h = base.size
    pad = 18
    box = (
        max(0, int(bbox[0] - pad)), max(0, int(bbox[1] - pad)),
        min(w, int(bbox[2] + pad)), min(h, int(bbox[3] + pad)),
    )
    frame = ImageEnhance.Brightness(base).enhance(dim)
    frame.paste(base.crop(box), box)
    ImageDraw.Draw(frame).rounded_rectangle(box, radius=14, outline=(255, 122, 0), width=6)
    frame.save(out)


def make_timeline(img_path: Path, text: str, total: float, blocks, dim: float, workdir: Path, idx: int):
    base = Image.open(img_path).convert("RGB")
    sentences = split_sentences(text)
    intervals, matched = [], 0
    for s, (a, b) in zip(sentences, sentence_times(sentences, total)):
        bb = best_block(s, blocks)
        matched += bb is not None
        if intervals and (intervals[-1][0] == bb or b - a < 0.6):
            intervals[-1][2] = b  # même zone, ou phrase trop courte : on ne change pas d'image
        else:
            intervals.append([bb, a, b])
    frames = []
    for k, (bb, a, b) in enumerate(intervals):
        f = workdir / f"frame_{idx:03d}_{k:02d}.png"
        render_frame(base, bb, dim, f)
        frames.append((f, b - a))
    return frames, matched, len(sentences)


def build_segment_frames(frames, audio: Path, pause: float, out: Path):
    """Diapo dynamique : plusieurs images qui se suivent au rythme de la voix."""
    frames = list(frames)
    frames[-1] = (frames[-1][0], frames[-1][1] + pause + 0.3)
    lines = []
    for f, d in frames:
        lines += [f"file '{f.as_posix()}'", f"duration {d:.3f}"]
    lines.append(f"file '{frames[-1][0].as_posix()}'")
    lst = out.with_suffix(".txt")
    lst.write_text("\n".join(lines) + "\n", encoding="utf-8")
    run_ffmpeg([
        "-f", "concat", "-safe", "0", "-i", str(lst), "-i", str(audio),
        "-vf", VIDEO_FILTER + ",fps=25",
        "-af", f"apad=pad_dur={pause}",
        "-c:v", "libx264", "-r", "25",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-shortest", str(out),
    ])


def generate_video(workdir, images, scripts, blocks, voice, speed_pct, pause, silent_duration, dynamic, dim, progress):
    segments, stats = [], []
    total = len(images)
    for i, (img, text) in enumerate(zip(images, scripts)):
        progress.progress(i / total, text=f"Diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (text or "").strip()
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            synthesize(text, voice, speed_pct, audio)
            if dynamic and blocks[i]:
                frames, matched, n = make_timeline(img, text, audio_duration(audio), blocks[i], dim, workdir, i)
                build_segment_frames(frames, audio, pause, seg)
                stats.append((i + 1, matched, n))
            else:
                build_segment(img, audio, pause, silent_duration, seg)
        else:
            build_segment(img, None, pause, silent_duration, seg)
        segments.append(seg)

    progress.progress(0.95, text="Assemblage de la vidéo…")
    list_file = workdir / "segments.txt"
    list_file.write_text("".join(f"file '{s.as_posix()}'\n" for s in segments), encoding="utf-8")
    final = workdir / "formation.mp4"
    run_ffmpeg(["-f", "concat", "-safe", "0", "-i", str(list_file), "-c", "copy", str(final)])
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
    dynamic = st.checkbox("Diapos dynamiques : mettre en avant la zone dont parle la voix", value=True)
    dim = st.slider("Assombrissement du reste de la diapo", 0.2, 0.9, 0.45, step=0.05, disabled=not dynamic)
    st.caption(
        "Les notes du présentateur sont utilisées comme voix off. "
        "S'il n'y en a pas, le texte de la diapo est proposé : à adapter pour une voix naturelle."
    )

uploaded = st.file_uploader("Charge ton PowerPoint (.pptx) ou ton PDF", type=["pptx", "pdf"])

if uploaded:
    file_id = hashlib.md5(uploaded.getvalue()).hexdigest()
    if st.session_state.get("file_id") != file_id:
        for k in ("file_id", "workdir", "images", "video"):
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
                VOICES[voice_label], speed, pause, silent_duration, dynamic, dim, progress,
            )
            st.session_state["video"] = final.read_bytes()
            st.session_state["stats"] = stats
        except Exception as e:
            st.error(f"Échec de la génération : {e}")

    if st.session_state.get("video"):
        stats = st.session_state.get("stats") or []
        if stats:
            st.caption(
                "Synchronisation voix/diapo (phrases reliées à une zone de la diapo) : "
                + " · ".join(f"diapo {i} : {m}/{n}" for i, m, n in stats)
            )
            if sum(m for _, m, _ in stats) == 0:
                st.warning(
                    "Aucune phrase n'a pu être reliée à un texte de la diapo : reprends les mots-clés "
                    "de la diapo dans ta voix off, ou vérifie que le PDF contient du vrai texte (pas une image)."
                )
        st.video(st.session_state["video"])
        st.download_button(
            "⬇️ Télécharger la vidéo (MP4)",
            st.session_state["video"],
            file_name=Path(uploaded.name).stem + ".mp4",
            mime="video/mp4",
        )
