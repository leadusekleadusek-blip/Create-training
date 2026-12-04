"""
PPT2Video Pro - Transforme un PowerPoint ou un PDF en vidéo de formation professionnelle.
Fonctionnalités : Voix off Edge-TTS, mouvements de caméra par diapo, 28 transitions xfade,
et incrustation d'un présentateur (avatar vidéo ou image en médaillon).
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

# Catalogue des mouvements de caméra (effet Ken Burns fluide sans saccade)
CAMERA_EFFECTS = {
    "Statique (idéal texte dense)": "static",
    "Zoom avant lent (centre)": "zoom_in",
    "Zoom arrière lent (centre)": "zoom_out",
    "Panoramique gauche → droite": "pan_right",
    "Panoramique droite → gauche": "pan_left",
    "Panoramique haut → bas": "pan_down",
    "Panoramique bas → haut": "pan_up",
    "Zoom avant + glissement droite": "zoom_pan_right",
}

# Catalogue complet des transitions professionnelles FFmpeg xfade
TRANSITIONS = {
    "Aucune (cut net)": "none",
    "Fondu enchaîné (Fade)": "fade",
    "Fondu au noir (Fade Black)": "fadeblack",
    "Fondu au blanc (Fade White)": "fadewhite",
    "Dissolution douce (Dissolve)": "dissolve",
    "Glissement vers la gauche (Slide Left)": "slideleft",
    "Glissement vers la droite (Slide Right)": "slideright",
    "Glissement vers le haut (Slide Up)": "slideup",
    "Glissement vers le bas (Slide Down)": "slidedown",
    "Glissement fluide gauche (Smooth Left)": "smoothleft",
    "Glissement fluide droite (Smooth Right)": "smoothright",
    "Glissement fluide haut (Smooth Up)": "smoothup",
    "Glissement fluide bas (Smooth Down)": "smoothdown",
    "Balayage gauche (Wipe Left)": "wipeleft",
    "Balayage droite (Wipe Right)": "wiperight",
    "Balayage haut (Wipe Up)": "wipeup",
    "Balayage bas (Wipe Down)": "wipedown",
    "Ouverture circulaire (Circle Open)": "circleopen",
    "Fermeture circulaire (Circle Close)": "circleclose",
    "Ouverture horizontale (Horz Open)": "horzopen",
    "Ouverture verticale (Vert Open)": "vertopen",
    "Diagonale bas-gauche (Diag BL)": "diagbl",
    "Diagonale bas-droite (Diag BR)": "diagbr",
    "Pixellisation (Pixelize)": "pixelize",
    "Balayage radial (Radial)": "radial",
    "Zoom avant transition (Zoom In)": "zoomin",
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
            "Sinon, exporte ton PowerPoint en PDF et charge le PDF ici."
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
    images, texts = [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        # Rendu haute définition (2560px) pour permettre des zooms propres sans perte de netteté
        zoom = 2560 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        texts.append(" ".join(page.get_text().split()))
    doc.close()
    return images, texts


def prepare_document(uploaded):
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
        scripts.append(note or (page_texts[i] if i < len(page_texts) else ""))
    return workdir, images, scripts


# --------------------------------------------------------------------------
# Moteur Audio & Vidéo FFmpeg
# --------------------------------------------------------------------------
async def _tts(text, voice, rate, out_path):
    await edge_tts.Communicate(text, voice, rate=rate).save(str(out_path))


def synthesize(text, voice, speed_pct, out_path: Path):
    rate = f"{speed_pct:+d}%"
    asyncio.run(_tts(text, voice, rate, out_path))


def get_duration(media_path: Path) -> float:
    """Récupère la durée exacte d'un fichier audio ou vidéo via ffmpeg."""
    res = subprocess.run([FFMPEG, "-i", str(media_path)], capture_output=True, text=True)
    for line in res.stderr.splitlines():
        if "Duration:" in line:
            t_str = line.split("Duration:")[1].split(",")[0].strip()
            h, m, s = t_str.split(":")
            return int(h) * 3600 + int(m) * 60 + float(s)
    return 3.0


def run_ffmpeg(args):
    result = subprocess.run([FFMPEG, "-y", *args], capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError("Erreur ffmpeg :\n" + result.stderr[-1500:])


def build_motion_filter(effect_code: str, total_frames: int) -> str:
    """Génère le filtre zoompan précis pour une durée donnée en frames (25 fps)."""
    base_prep = (
        "scale=1920:1080:force_original_aspect_ratio=decrease,"
        "pad=1920:1080:(ow-iw)/2:(oh-ih)/2:color=white"
    )
    if effect_code == "static" or total_frames <= 1:
        return f"{base_prep},format=yuv420p"

    # Suréchantillonnage x2 (3840x2160) avant zoompan pour éliminer tout tremblement des pixels
    upscale = f"{base_prep},scale=3840:2160"
    d = max(total_frames, 25)

    formulas = {
        "zoom_in": f"z='1+0.12*(on/{d})':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'",
        "zoom_out": f"z='1.12-0.12*(on/{d})':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'",
        "pan_right": f"z='1.10':x='(iw-iw/zoom)*(on/{d})':y='ih/2-(ih/zoom/2)'",
        "pan_left": f"z='1.10':x='(iw-iw/zoom)*(1-on/{d})':y='ih/2-(ih/zoom/2)'",
        "pan_down": f"z='1.10':x='iw/2-(iw/zoom/2)':y='(ih-ih/zoom)*(on/{d})'",
        "pan_up": f"z='1.10':x='iw/2-(iw/zoom/2)':y='(ih-ih/zoom)*(1-on/{d})'",
        "zoom_pan_right": f"z='1+0.12*(on/{d})':x='(iw-iw/zoom)*(on/{d})':y='ih/2-(ih/zoom/2)'",
    }
    zp = formulas.get(effect_code, formulas["zoom_in"])
    return f"{upscale},zoompan={zp}:d={d}:s=1920x1080:fps=25,format=yuv420p"


def build_segment(
    image: Path,
    audio: Path | None,
    pause: float,
    silent_duration: float,
    effect_code: str,
    presenter_video: Path | None,
    presenter_pos: str,
    out: Path,
) -> float:
    """Construit un segment vidéo avec son mouvement et l'éventuel présentateur incrusté."""
    if audio is not None:
        duration = get_duration(audio) + pause
    else:
        duration = silent_duration

    total_frames = int(duration * 25)
    vf_slide = build_motion_filter(effect_code, total_frames)

    inputs = ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(image)]
    audio_idx = 1

    if audio is not None:
        inputs += ["-i", str(audio)]
        af_filter = f"[1:a]apad=pad_dur={pause}[aout]"
    else:
        inputs += ["-f", "lavfi", "-t", f"{duration:.3f}", "-i", "anullsrc=r=24000:cl=mono"]
        af_filter = "[1:a]anull[aout]"

    # Gestion de l'incrustation du présentateur (Picture-in-Picture circulaire)
    if presenter_video is not None and presenter_video.exists():
        # Boucle la vidéo du présentateur si elle est plus courte que la slide
        inputs += ["-stream_loop", "-1", "-t", f"{duration:.3f}", "-i", str(presenter_video)]
        margin = 40
        pos_map = {
            "Bas droite": f"W-w-{margin}:H-h-{margin}",
            "Bas gauche": f"{margin}:H-h-{margin}",
            "Haut droite": f"W-w-{margin}:{margin}",
        }
        xy = pos_map.get(presenter_pos, f"W-w-{margin}:H-h-{margin}")

        # Découpe carrée 260x260 + masque circulaire propre
        filter_complex = (
            f"[0:v]{vf_slide}[bg];"
            f"[2:v]scale=260:260:force_original_aspect_ratio=increase,crop=260:260,"
            f"format=yuva420p,geq=lum='p(X,Y)':cb='cb(X,Y)':cr='cr(X,Y)':"
            f"a='if(lte((X-130)*(X-130)+(Y-130)*(Y-130),128*128),255,0)'[pip];"
            f"[bg][pip]overlay={xy}:shortest=1[vout];"
            f"{af_filter}"
        )
    else:
        filter_complex = f"[0:v]{vf_slide}[vout];{af_filter}"

    args = [
        *inputs,
        "-filter_complex", filter_complex,
        "-map", "[vout]",
        "-map", "[aout]",
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-r", "25",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-t", f"{duration:.3f}",
        str(out),
    ]
    run_ffmpeg(args)
    return get_duration(out)


def assemble_with_transitions(segments: list[Path], durations: list[float], slide_configs: list[dict], out_path: Path):
    """Assemble les segments en appliquant les transitions xfade choisies entre chaque diapo."""
    if len(segments) == 1:
        shutil.copy(segments[0], out_path)
        return

    inputs = []
    for seg in segments:
        inputs += ["-i", str(seg)]

    filter_parts = []
    current_v = "[0:v]"
    current_a = "[0:a]"
    cumulative_offset = durations[0]

    for i in range(1, len(segments)):
        cfg = slide_configs[i]
        trans_type = cfg["transition"]
        trans_dur = cfg["trans_dur"] if trans_type != "none" else 0.0

        # Sécurité : la transition ne peut pas dépasser la moitié du segment le plus court
        max_allowed = min(durations[i - 1], durations[i]) * 0.45
        trans_dur = min(trans_dur, max_allowed)

        next_v = f"[v{i}]"
        next_a = f"[a{i}]"

        if trans_type == "none" or trans_dur <= 0.05:
            # Concaténation directe sans fondu
            filter_parts.append(f"{current_v}[{i}:v]concat=n=2:v=1:a=0{next_v}")
            filter_parts.append(f"{current_a}[{i}:a]concat=n=2:v=0:a=1{next_a}")
            cumulative_offset += durations[i]
        else:
            offset = max(0.0, cumulative_offset - trans_dur)
            filter_parts.append(
                f"{current_v}[{i}:v]xfade=transition={trans_type}:duration={trans_dur:.3f}:offset={offset:.3f}{next_v}"
            )
            filter_parts.append(
                f"{current_a}[{i}:a]acrossfade=d={trans_dur:.3f}{next_a}"
            )
            cumulative_offset = offset + durations[i]

        current_v = next_v
        current_a = next_a

    filter_complex = ";".join(filter_parts)
    run_ffmpeg([
        *inputs,
        "-filter_complex", filter_complex,
        "-map", current_v,
        "-map", current_a,
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        str(out_path),
    ])


def generate_video(
    workdir: Path,
    images,
    slide_configs,
    voice,
    speed_pct,
    pause,
    silent_duration,
    presenter_path: Path | None,
    presenter_pos: str,
    progress,
):
    segments = []
    durations = []
    total = len(images)

    for i, (img, cfg) in enumerate(zip(images, slide_configs)):
        progress.progress((i / total) * 0.85, text=f"Rendu diapo {i + 1}/{total} ({cfg['effect_label']})…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (cfg["script"] or "").strip()

        audio = None
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            synthesize(text, voice, speed_pct, audio)

        dur = build_segment(
            img,
            audio,
            pause,
            silent_duration,
            cfg["effect"],
            presenter_path if text else None,  # Le présentateur n'apparaît que lorsqu'il parle
            presenter_pos,
            seg,
        )
        segments.append(seg)
        durations.append(dur)

    progress.progress(0.90, text="Application des transitions et assemblage final…")
    final = workdir / "formation_pro.mp4"
    assemble_with_transitions(segments, durations, slide_configs, final)
    progress.progress(1.0, text="Terminé !")
    return final


# --------------------------------------------------------------------------
# Interface Streamlit
# --------------------------------------------------------------------------
st.set_page_config(page_title="PPT → Vidéo Pro", page_icon="🎬", layout="wide")
st.title("🎬 Studio PPT → Vidéo de Formation Pro")

with st.sidebar:
    st.header("1. Voix & Rythme")
    voice_label = st.selectbox("Voix off", list(VOICES.keys()))
    speed = st.slider("Vitesse de la voix (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause fin de diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    silent_duration = st.slider("Durée diapo muette (s)", 1.0, 10.0, 3.0, step=0.5)

    st.divider()
    st.header("2. Présentateur (Optionnel)")
    presenter_file = st.file_uploader(
        "Vidéo du présentateur (MP4/MOV en boucle) ou avatar généré",
        type=["mp4", "mov", "webm"],
        help="Sera incrusté en médaillon circulaire sur les diapos parlées.",
    )
    presenter_pos = st.selectbox("Position du présentateur", ["Bas droite", "Bas gauche", "Haut droite"])

    st.divider()
    st.header("3. Réglages par défaut")
    default_effect_label = st.selectbox("Mouvement par défaut", list(CAMERA_EFFECTS.keys()), index=1)
    default_trans_label = st.selectbox("Transition par défaut", list(TRANSITIONS.keys()), index=1)
    default_trans_dur = st.slider("Durée transition par défaut (s)", 0.2, 2.0, 0.7, step=0.1)

uploaded = st.file_uploader("Charge ton PowerPoint (.pptx) ou ton PDF", type=["pptx", "pdf"])

if uploaded:
    file_id = hashlib.md5(uploaded.getvalue()).hexdigest()
    if st.session_state.get("file_id") != file_id:
        for k in ("file_id", "workdir", "images", "video"):
            st.session_state.pop(k, None)
        with st.spinner("Extraction des diapositives en haute définition…"):
            try:
                workdir, images, scripts = prepare_document(uploaded)
            except Exception as e:
                st.error(str(e))
                st.stop()
        st.session_state.update(file_id=file_id, workdir=workdir, images=images)
        for i, s in enumerate(scripts):
            st.session_state[f"script_{file_id}_{i}"] = s

    images = st.session_state["images"]
    workdir = st.session_state["workdir"]

    # Bouton utilitaire pour appliquer les réglages par défaut de la sidebar à toutes les diapos
    col_info, col_apply = st.columns([3, 1])
    col_info.subheader(f"Storyboard ({len(images)} diapositives)")
    if col_apply.button("🔄 Appliquer les réglages par défaut à tout"):
        for i in range(len(images)):
            st.session_state[f"eff_{file_id}_{i}"] = default_effect_label
            st.session_state[f"tr_{file_id}_{i}"] = default_trans_label
            st.session_state[f"trd_{file_id}_{i}"] = default_trans_dur
        st.rerun()

    slide_configs = []
    for i, img in enumerate(images):
        with st.container(border=True):
            c_img, c_ctrl = st.columns([1, 2])
            c_img.image(str(img), caption=f"Diapo {i + 1}", use_container_width=True)

            with c_ctrl:
                # Ligne de contrôle des effets pour CETTE diapo
                e_col1, e_col2, e_col3 = st.columns([2, 2, 1])
                eff_key = f"eff_{file_id}_{i}"
                if eff_key not in st.session_state:
                    st.session_state[eff_key] = default_effect_label
                chosen_eff = e_col1.selectbox(
                    "🎥 Mouvement caméra",
                    list(CAMERA_EFFECTS.keys()),
                    key=eff_key,
                )

                if i > 0:
                    tr_key = f"tr_{file_id}_{i}"
                    trd_key = f"trd_{file_id}_{i}"
                    if tr_key not in st.session_state:
                        st.session_state[tr_key] = default_trans_label
                    if trd_key not in st.session_state:
                        st.session_state[trd_key] = default_trans_dur

                    chosen_tr = e_col2.selectbox(
                        f"✨ Transition (Diapo {i} → {i + 1})",
                        list(TRANSITIONS.keys()),
                        key=tr_key,
                    )
                    chosen_trd = e_col3.number_input(
                        "Durée (s)",
                        min_value=0.2,
                        max_value=2.5,
                        step=0.1,
                        key=trd_key,
                    )
                else:
                    e_col2.caption("Première diapositive (pas de transition d'entrée)")
                    chosen_tr = "Aucune (cut net)"
                    chosen_trd = 0.0

                script_txt = st.text_area(
                    f"🎙️ Texte voix off — Diapo {i + 1}",
                    key=f"script_{file_id}_{i}",
                    height=130,
                )

                slide_configs.append({
                    "script": script_txt,
                    "effect": CAMERA_EFFECTS[chosen_eff],
                    "effect_label": chosen_eff,
                    "transition": TRANSITIONS[chosen_tr],
                    "trans_dur": chosen_trd,
                })

    if st.button("🎬 Générer la vidéo finale", type="primary", use_container_width=True):
        presenter_path = None
        if presenter_file is not None:
            presenter_path = workdir / f"presenter_{presenter_file.name}"
            presenter_path.write_bytes(presenter_file.getvalue())

        progress = st.progress(0.0, text="Initialisation…")
        try:
            final = generate_video(
                workdir,
                images,
                slide_configs,
                VOICES[voice_label],
                speed,
                pause,
                silent_duration,
                presenter_path,
                presenter_pos,
                progress,
            )
            st.session_state["video"] = final.read_bytes()
        except Exception as e:
            st.error(f"Échec de la génération : {e}")

    if st.session_state.get("video"):
        st.success("Vidéo générée avec succès !")
        st.video(st.session_state["video"])
        st.download_button(
            "⬇️ Télécharger la vidéo (MP4 HD)",
            st.session_state["video"],
            file_name=Path(uploaded.name).stem + "_pro.mp4",
            mime="video/mp4",
        )
