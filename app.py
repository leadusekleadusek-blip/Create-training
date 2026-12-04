"""
PPT2Video Pro - Studio de création de vidéos de formation depuis PowerPoint ou PDF.
Fonctionnalités :
- Voix off naturelle gratuite (Edge-TTS)
- Mouvements de caméra paramétrables par diapo (Ken Burns haute précision)
- 28 transitions professionnelles (xfade) sélectionnables entre chaque diapo
- Mise en avant d'éléments précis (Spotlight, cadre, surlignage, zoom ciblé) avec aperçu live
- Incrustation d'une présentatrice en médaillon (vidéo ou photo animée via API D-ID)

Lancement : streamlit run app.py
"""

import asyncio
import hashlib
import os
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

import edge_tts
import fitz  # PyMuPDF
import imageio_ffmpeg
import requests
import streamlit as st
from PIL import Image, ImageDraw
from pptx import Presentation

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()

VOICES = {
    "Denise (femme, France)": "fr-FR-DeniseNeural",
    "Eloise (femme, France)": "fr-FR-EloiseNeural",
    "Henri (homme, France)": "fr-FR-HenriNeural",
    "Vivienne (femme, multilingue)": "fr-FR-VivienneMultilingualNeural",
    "Remy (homme, multilingue)": "fr-FR-RemyMultilingualNeural",
}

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

HIGHLIGHT_EFFECTS = {
    "Aucun": "none",
    "Projecteur / Spotlight (assombrit le reste)": "spotlight",
    "Cadre d'alerte (contour épais)": "box",
    "Surlignage Stabilo (jaune translucide)": "marker",
    "Zoom caméra ciblé sur la zone": "focus_zoom",
}


# --------------------------------------------------------------------------
# 1. Conversion des documents (PPTX / PDF -> Images HD + Textes)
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
        # Rendu 2560px de large pour garder une netteté parfaite lors des zooms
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
# 2. Aperçu visuel des zones de mise en avant (Pillow)
# --------------------------------------------------------------------------
def render_preview_with_zone(img_path: Path, hl_cfg: dict) -> Image.Image:
    """Dessine un aperçu de la zone sélectionnée directement sur la miniature."""
    im = Image.open(img_path).convert("RGBA")
    if hl_cfg["type"] == "none":
        return im

    w, h = im.size
    x1 = int(w * (hl_cfg["x"] / 100))
    y1 = int(h * (hl_cfg["y"] / 100))
    x2 = int(w * min(100, hl_cfg["x"] + hl_cfg["w"]) / 100)
    y2 = int(h * min(100, hl_cfg["y"] + hl_cfg["h"]) / 100)

    overlay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    if hl_cfg["type"] == "spotlight":
        draw.rectangle([0, 0, w, h], fill=(0, 0, 0, 130))
        draw.rectangle([x1, y1, x2, y2], fill=(0, 0, 0, 0), outline=(255, 255, 255, 230), width=6)
    elif hl_cfg["type"] == "box":
        draw.rectangle([x1, y1, x2, y2], outline=(230, 57, 70, 255), width=10)
    elif hl_cfg["type"] == "marker":
        draw.rectangle([x1, y1, x2, y2], fill=(255, 230, 0, 95))
    elif hl_cfg["type"] == "focus_zoom":
        draw.rectangle([x1, y1, x2, y2], outline=(0, 180, 216, 255), width=8)

    return Image.alpha_composite(im, overlay)


# --------------------------------------------------------------------------
# 3. Synthèse Vocale & Animation Présentatrice (Edge-TTS + D-ID optionnel)
# --------------------------------------------------------------------------
async def _tts(text, voice, rate, out_path):
    await edge_tts.Communicate(text, voice, rate=rate).save(str(out_path))


def synthesize(text, voice, speed_pct, out_path: Path):
    rate = f"{speed_pct:+d}%"
    asyncio.run(_tts(text, voice, rate, out_path))


def generate_talking_avatar_did(image_path: Path, audio_path: Path, api_key: str, out_mp4: Path) -> Path:
    """Anime l'image de la présentatrice en lip-sync via l'API D-ID."""
    headers = {
        "Authorization": f"Basic {api_key.strip()}",
        "accept": "application/json",
    }
    with open(image_path, "rb") as f:
        res_img = requests.post("https://api.d-id.com/images", files={"image": f}, headers=headers, timeout=30)
        res_img.raise_for_status()
        image_url = res_img.json()["url"]

    with open(audio_path, "rb") as f:
        res_aud = requests.post("https://api.d-id.com/audios", files={"audio": f}, headers=headers, timeout=30)
        res_aud.raise_for_status()
        audio_url = res_aud.json()["url"]

    payload = {
        "source_url": image_url,
        "script": {"type": "audio", "audio_url": audio_url},
        "config": {"fluent": True, "pad_audio": 0.0},
    }
    res_talk = requests.post("https://api.d-id.com/talks", json=payload, headers=headers, timeout=30)
    res_talk.raise_for_status()
    talk_id = res_talk.json()["id"]

    while True:
        status_res = requests.get(f"https://api.d-id.com/talks/{talk_id}", headers=headers, timeout=30).json()
        status = status_res.get("status")
        if status == "done":
            video_url = status_res["result_url"]
            out_mp4.write_bytes(requests.get(video_url, timeout=60).content)
            return out_mp4
        elif status == "error":
            raise RuntimeError(f"Erreur D-ID : {status_res}")
        time.sleep(2)


# --------------------------------------------------------------------------
# 4. Moteur Vidéo FFmpeg (Mouvements, Focus, Médaillon, Transitions)
# --------------------------------------------------------------------------
def get_duration(media_path: Path) -> float:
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


def build_slide_video_filter(effect_code: str, hl_cfg: dict, duration: float) -> str:
    """Construit le pipeline vidéo complet pour la diapo (caméra + mise en avant)."""
    base_prep = (
        "scale=1920:1080:force_original_aspect_ratio=decrease,"
        "pad=1920:1080:(ow-iw)/2:(oh-ih)/2:color=white"
    )
    total_frames = max(int(duration * 25), 25)
    hl_type = hl_cfg.get("type", "none")

    # Cas 1 : Zoom caméra ciblé sur une zone précise
    if hl_type == "focus_zoom":
        cx = (hl_cfg["x"] + hl_cfg["w"] / 2) / 100.0
        cy = (hl_cfg["y"] + hl_cfg["h"] / 2) / 100.0
        target_z = min(2.2, max(1.25, 100.0 / max(hl_cfg["w"], hl_cfg["h"])))
        z_inc = target_z - 1.0
        start_frame = int(hl_cfg.get("start", 0.0) * 25)
        ramp_frames = max(25, total_frames - start_frame)
        return (
            f"{base_prep},scale=3840:2160,"
            f"zoompan=z='1+{z_inc:.2f}*min(1,max(0,on-{start_frame})/{ramp_frames})':"
            f"x='(iw-iw/zoom)*{cx:.3f}':"
            f"y='(ih-ih/zoom)*{cy:.3f}':"
            f"d={total_frames}:s=1920x1080:fps=25,format=yuv420p"
        )

    # Cas 2 : Mouvement caméra standard (Ken Burns)
    if effect_code == "static":
        vf = f"{base_prep},format=yuv420p"
    else:
        upscale = f"{base_prep},scale=3840:2160"
        d = total_frames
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
        vf = f"{upscale},zoompan={zp}:d={d}:s=1920x1080:fps=25,format=yuv420p"

    # Cas 3 : Ajout de la mise en avant graphique (Spotlight, Cadre, Stabilo)
    if hl_type != "none":
        x = int(1920 * (hl_cfg["x"] / 100))
        y = int(1080 * (hl_cfg["y"] / 100))
        w = int(1920 * (hl_cfg["w"] / 100))
        h = int(1080 * (hl_cfg["h"] / 100))
        t_start = hl_cfg.get("start", 0.0)
        en = f"enable='gte(t,{t_start:.2f})'"

        if hl_type == "box":
            vf += f",drawbox=x={x}:y={y}:w={w}:h={h}:color=red@0.9:t=8:{en}"
        elif hl_type == "marker":
            vf += f",drawbox=x={x}:y={y}:w={w}:h={h}:color=yellow@0.35:t=fill:{en}"
        elif hl_type == "spotlight":
            top = f"drawbox=x=0:y=0:w=1920:h={y}:color=black@0.55:t=fill:{en}"
            bottom = f"drawbox=x=0:y={y+h}:w=1920:h={max(0, 1080-(y+h))}:color=black@0.55:t=fill:{en}"
            left = f"drawbox=x=0:y={y}:w={x}:h={h}:color=black@0.55:t=fill:{en}"
            right = f"drawbox=x={x+w}:y={y}:w={max(0, 1920-(x+w))}:h={h}:color=black@0.55:t=fill:{en}"
            border = f"drawbox=x={x}:y={y}:w={w}:h={h}:color=white@0.85:t=3:{en}"
            vf += f",{top},{bottom},{left},{right},{border}"

    return vf


def build_segment(
    image: Path,
    audio: Path | None,
    pause: float,
    silent_duration: float,
    effect_code: str,
    hl_cfg: dict,
    presenter_media: Path | None,
    presenter_pos: str,
    out: Path,
) -> float:
    """Génère le clip MP4 d'une diapo avec audio, mouvements, focus et présentatrice."""
    duration = (get_duration(audio) + pause) if audio is not None else silent_duration
    vf_slide = build_slide_video_filter(effect_code, hl_cfg, duration)

    inputs = ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(image)]

    if audio is not None:
        inputs += ["-i", str(audio)]
        af_filter = f"[1:a]apad=pad_dur={pause}[aout]"
    else:
        inputs += ["-f", "lavfi", "-t", f"{duration:.3f}", "-i", "anullsrc=r=24000:cl=mono"]
        af_filter = "[1:a]anull[aout]"

    if presenter_media is not None and presenter_media.exists():
        is_image = presenter_media.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
        if is_image:
            inputs += ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        else:
            inputs += ["-stream_loop", "-1", "-t", f"{duration:.3f}", "-i", str(presenter_media)]

        margin = 40
        pos_map = {
            "Bas droite": f"W-w-{margin}:H-h-{margin}",
            "Bas gauche": f"{margin}:H-h-{margin}",
            "Haut droite": f"W-w-{margin}:{margin}",
        }
        xy = pos_map.get(presenter_pos, f"W-w-{margin}:H-h-{margin}")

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
    """Assemble toutes les diapos avec les transitions choisies."""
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

        max_allowed = min(durations[i - 1], durations[i]) * 0.45
        trans_dur = min(trans_dur, max_allowed)

        next_v = f"[v{i}]"
        next_a = f"[a{i}]"

        if trans_type == "none" or trans_dur <= 0.05:
            filter_parts.append(f"{current_v}[{i}:v]concat=n=2:v=1:a=0{next_v}")
            filter_parts.append(f"{current_a}[{i}:a]concat=n=2:v=0:a=1{next_a}")
            cumulative_offset += durations[i]
        else:
            offset = max(0.0, cumulative_offset - trans_dur)
            filter_parts.append(
                f"{current_v}[{i}:v]xfade=transition={trans_type}:duration={trans_dur:.3f}:offset={offset:.3f}{next_v}"
            )
            filter_parts.append(f"{current_a}[{i}:a]acrossfade=d={trans_dur:.3f}{next_a}")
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
    did_api_key: str,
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
        slide_presenter = None

        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            synthesize(text, voice, speed_pct, audio)

            if presenter_path is not None:
                is_img = presenter_path.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
                if is_img and did_api_key.strip():
                    progress.progress((i / total) * 0.85, text=f"Animation labiale présentatrice — Diapo {i + 1}/{total}…")
                    avatar_mp4 = workdir / f"avatar_{i + 1:03d}.mp4"
                    slide_presenter = generate_talking_avatar_did(presenter_path, audio, did_api_key, avatar_mp4)
                else:
                    slide_presenter = presenter_path

        dur = build_segment(
            img,
            audio,
            pause,
            silent_duration,
            cfg["effect"],
            cfg["highlight"],
            slide_presenter,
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
# 5. Interface Utilisateur Streamlit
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
    st.header("2. Présentatrice (Optionnel)")
    presenter_file = st.file_uploader(
        "Photo portrait (PNG/JPG) ou vidéo déjà animée (MP4/MOV)",
        type=["png", "jpg", "jpeg", "webp", "mp4", "mov", "webm"],
        help="Incrustée en médaillon circulaire sur les diapos parlées.",
    )
    presenter_pos = st.selectbox("Position du médaillon", ["Bas droite", "Bas gauche", "Haut droite"])
    did_api_key = st.text_input(
        "Clé API D-ID (optionnel)",
        type="password",
        help="Si tu charges une photo fixe, renseigne ta clé API D-ID pour animer automatiquement ses lèvres avec la voix.",
    )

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

            with c_ctrl:
                # Ligne 1 : Mouvement caméra & Transition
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

                # Ligne 2 : Mise en avant d'une zone spécifique
                with st.expander("🎯 Mettre en avant / souligner un élément de cette diapo"):
                    h_col1, h_col2 = st.columns([2, 1])
                    hl_label = h_col1.selectbox(
                        "Style de mise en avant",
                        list(HIGHLIGHT_EFFECTS.keys()),
                        key=f"hl_type_{file_id}_{i}",
                    )
                    hl_start = h_col2.number_input(
                        "Apparaît à (sec)",
                        min_value=0.0,
                        max_value=60.0,
                        value=0.5,
                        step=0.5,
                        key=f"hl_start_{file_id}_{i}",
                    )

                    if HIGHLIGHT_EFFECTS[hl_label] != "none":
                        z1, z2, z3, z4 = st.columns(4)
                        hx = z1.slider("Gauche (%)", 0, 95, 20, key=f"hx_{file_id}_{i}")
                        hy = z2.slider("Haut (%)", 0, 95, 30, key=f"hy_{file_id}_{i}")
                        hw = z3.slider("Largeur (%)", 5, 100, 60, key=f"hw_{file_id}_{i}")
                        hh = z4.slider("Hauteur (%)", 5, 100, 20, key=f"hh_{file_id}_{i}")
                    else:
                        hx, hy, hw, hh = 20, 30, 60, 20

                hl_cfg = {
                    "type": HIGHLIGHT_EFFECTS[hl_label],
                    "x": hx,
                    "y": hy,
                    "w": hw,
                    "h": hh,
                    "start": hl_start,
                }

                # Ligne 3 : Script voix off
                script_txt = st.text_area(
                    f"🎙️ Texte voix off — Diapo {i + 1} (vide = diapo muette)",
                    key=f"script_{file_id}_{i}",
                    height=120,
                )

            # Affichage de la miniature avec prévisualisation live de la zone de focus
            preview_img = render_preview_with_zone(img, hl_cfg)
            c_img.image(preview_img, caption=f"Diapo {i + 1}", use_container_width=True)

            slide_configs.append({
                "script": script_txt,
                "effect": CAMERA_EFFECTS[chosen_eff],
                "effect_label": chosen_eff,
                "transition": TRANSITIONS[chosen_tr],
                "trans_dur": chosen_trd,
                "highlight": hl_cfg,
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
                did_api_key,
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
