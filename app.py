"""
PPT2Video - Transforme un PowerPoint ou un PDF en vidéo de formation avec voix off.
100 % gratuit : edge-tts (voix), ffmpeg (via imageio-ffmpeg), PyMuPDF, LibreOffice (pour les PPTX).

Lancement :  streamlit run app.py
"""

import asyncio
import hashlib
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

import edge_tts
import fitz  # PyMuPDF
import imageio_ffmpeg
import streamlit as st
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
    """Retourne (liste d'images PNG, liste des textes de chaque page)."""
    images, texts = [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        zoom = 1920 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        texts.append(" ".join(page.get_text().split()))
    doc.close()
    return images, texts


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

    images, page_texts = pdf_to_slides(pdf, workdir)

    scripts = []
    for i in range(len(images)):
        note = notes[i] if notes and i < len(notes) else ""
        # Notes du présentateur en priorité, sinon texte de la diapo comme base à corriger
        scripts.append(note or (page_texts[i] if i < len(page_texts) else ""))
    return workdir, images, scripts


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


def build_segment(image: Path, audio: Path | None, pause: float, silent_duration: float, out: Path):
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


def generate_video(workdir: Path, images, scripts, voice, speed_pct, pause, silent_duration, progress):
    segments = []
    total = len(images)
    for i, (img, text) in enumerate(zip(images, scripts)):
        progress.progress(i / total, text=f"Diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (text or "").strip()
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            synthesize(text, voice, speed_pct, audio)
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
    return final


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
                workdir, images, scripts = prepare_document(uploaded)
            except Exception as e:
                st.error(str(e))
                st.stop()
        st.session_state.update(file_id=file_id, workdir=workdir, images=images)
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
            final = generate_video(
                st.session_state["workdir"], images, scripts,
                VOICES[voice_label], speed, pause, silent_duration, progress,
            )
            st.session_state["video"] = final.read_bytes()
        except Exception as e:
            st.error(f"Échec de la génération : {e}")

    if st.session_state.get("video"):
        st.video(st.session_state["video"])
        st.download_button(
            "⬇️ Télécharger la vidéo (MP4)",
            st.session_state["video"],
            file_name=Path(uploaded.name).stem + ".mp4",
            mime="video/mp4",
        )
