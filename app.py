"""
PPT2Video Studio - Création de vidéos de formation professionnelles depuis PPTX/PDF.
Moteur graphique haute qualité :
- Timeline multi-actions illimitée par diapo (plusieurs mises en avant successives)
- Effets Motion Design avec fondu fluide (Spotlight doux, Carte Loupe avec ombre portée,
  Surlignage balayé, Soulignement animé, Badges numérotés)
- Mouvements de caméra fluides & 28 transitions xfade
- Présentatrice en médaillon circulaire (vidéo ou photo animée)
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
from PIL import Image, ImageDraw, ImageFilter, ImageFont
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
    "Statique (recommandé avec des effets ciblés)": "static",
    "Zoom avant lent (centre)": "zoom_in",
    "Zoom arrière lent (centre)": "zoom_out",
    "Panoramique gauche → droite": "pan_right",
    "Panoramique droite → gauche": "pan_left",
    "Panoramique haut → bas": "pan_down",
    "Panoramique bas → haut": "pan_up",
}

TRANSITIONS = {
    "Aucune (cut net)": "none",
    "Fondu enchaîné (Fade)": "fade",
    "Fondu au noir (Fade Black)": "fadeblack",
    "Dissolution douce (Dissolve)": "dissolve",
    "Glissement fluide gauche (Smooth Left)": "smoothleft",
    "Glissement fluide droite (Smooth Right)": "smoothright",
    "Glissement fluide haut (Smooth Up)": "smoothup",
    "Glissement fluide bas (Smooth Down)": "smoothdown",
    "Balayage gauche (Wipe Left)": "wipeleft",
    "Balayage droite (Wipe Right)": "wiperight",
    "Ouverture circulaire (Circle Open)": "circleopen",
    "Zoom avant transition (Zoom In)": "zoomin",
}

PRO_CALLOUT_STYLES = {
    "Projecteur doux (Spotlight arrondi + assombrissement)": "spotlight_soft",
    "Carte Loupe en relief (agrandissement + ombre portée)": "pop_card",
    "Surlignage pastel (effet marqueur moderne)": "highlighter",
    "Soulignement élégant (ligne d'accentuation)": "underline",
    "Pastille numérotée (Badge étape 1, 2, 3...)": "badge",
}

ACCENT_COLORS = {
    "Bleu Corporate (#2563EB)": (37, 99, 235),
    "Orange Énergie (#EA580C)": (234, 88, 12),
    "Vert Validation (#16A34A)": (22, 163, 74),
    "Jaune Surligneur (#FACC15)": (250, 204, 21),
    "Rouge Alerte (#DC2626)": (220, 38, 38),
}


# --------------------------------------------------------------------------
# 1. Extraction des documents
# --------------------------------------------------------------------------
def find_soffice():
    path = shutil.which("soffice") or shutil.which("libreoffice")
    if path:
        return path
    for c in [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]:
        if os.path.exists(c):
            return c
    return None


def pptx_to_pdf(pptx_path: Path, outdir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice n'est pas installé. Exporte ton PowerPoint en PDF et charge-le ici.")
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx_path)],
        check=True, timeout=600, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    return outdir / (pptx_path.stem + ".pdf")


def read_pptx_notes(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    return [s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else "" for s in prs.slides]


def pdf_to_slides(pdf_path: Path, outdir: Path):
    images, texts = [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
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
    scripts = [
        (notes[i] if notes and i < len(notes) and notes[i] else (page_texts[i] if i < len(page_texts) else ""))
        for i in range(len(images))
    ]
    return workdir, images, scripts


# --------------------------------------------------------------------------
# 2. Moteur Graphique Haute Définition (Pillow -> Calques Alpha 1920x1080)
# --------------------------------------------------------------------------
def prepare_base_1080p(slide_path: Path) -> Image.Image:
    """Met la diapo au format exact 1920x1080 RGBA sur fond blanc."""
    src = Image.open(slide_path).convert("RGBA")
    ratio = min(1920 / src.width, 1080 / src.height)
    nw, nh = int(src.width * ratio), int(src.height * ratio)
    resized = src.resize((nw, nh), Image.Resampling.LANCZOS)
    canvas = Image.new("RGBA", (1920, 1080), (255, 255, 255, 255))
    canvas.paste(resized, ((1920 - nw) // 2, (1080 - nh) // 2))
    return canvas


def generate_callout_overlay(base_1080p: Image.Image, action: dict, step_idx: int) -> Image.Image:
    """Crée un calque graphique 1920x1080 transparent avec rendu studio pour une action."""
    W, H = 1920, 1080
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)

    style = action["style"]
    rgb = ACCENT_COLORS.get(action["color"], (37, 99, 235))
    x1 = int(W * (action["x"] / 100.0))
    y1 = int(H * (action["y"] / 100.0))
    x2 = int(W * min(100.0, action["x"] + action["w"]) / 100.0)
    y2 = int(H * min(100.0, action["y"] + action["h"]) / 100.0)
    bw, bh = max(10, x2 - x1), max(10, y2 - y1)

    if style == "spotlight_soft":
        # Masque sombre avec découpe arrondie floutée (effet projecteur cinéma)
        dark = Image.new("RGBA", (W, H), (15, 23, 42, 155))
        mask = Image.new("L", (W, H), 255)
        m_draw = ImageDraw.Draw(mask)
        m_draw.rounded_rectangle([x1, y1, x2, y2], radius=22, fill=0)
        mask = mask.filter(ImageFilter.GaussianBlur(radius=14))
        dark.putalpha(mask.point(lambda p: int(p * 0.62)))
        layer = Image.alpha_composite(layer, dark)
        # Fine lueur d'accentuation autour de la zone éclairée
        glow_draw = ImageDraw.Draw(layer)
        glow_draw.rounded_rectangle([x1, y1, x2, y2], radius=22, outline=(*rgb, 210), width=4)

    elif style == "pop_card":
        # Extrait la zone, l'agrandit de 14% et l'affiche au-dessus avec ombre portée réaliste
        crop_box = base_1080p.crop((x1, y1, x2, y2))
        scale = 1.14
        nw, nh = int(bw * scale), int(bh * scale)
        zoomed = crop_box.resize((nw, nh), Image.Resampling.LANCZOS)

        # Coins arrondis sur la carte zoomée
        card_mask = Image.new("L", (nw, nh), 0)
        ImageDraw.Draw(card_mask).rounded_rectangle([0, 0, nw, nh], radius=16, fill=255)
        zoomed.putalpha(card_mask)

        px = max(20, min(W - nw - 20, x1 - (nw - bw) // 2))
        py = max(20, min(H - nh - 20, y1 - (nh - bh) // 2))

        # Ombre portée floutée
        shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).rounded_rectangle(
            [px + 8, py + 14, px + nw + 8, py + nh + 14], radius=18, fill=(15, 23, 42, 120)
        )
        shadow = shadow.filter(ImageFilter.GaussianBlur(radius=18))
        layer = Image.alpha_composite(layer, shadow)
        layer.paste(zoomed, (px, py), zoomed)
        ImageDraw.Draw(layer).rounded_rectangle([px, py, px + nw, py + nh], radius=16, outline=(*rgb, 240), width=5)

    elif style == "highlighter":
        # Surlignage moderne arrondi semi-transparent
        hl_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(hl_layer).rounded_rectangle([x1, y1, x2, y2], radius=12, fill=(*rgb, 85))
        layer = Image.alpha_composite(layer, hl_layer)

    elif style == "underline":
        # Ligne d'accentuation élégante avec léger halo sous la zone sélectionnée
        line_y = y2
        draw.rounded_rectangle([x1, line_y - 4, x2, line_y + 4], radius=4, fill=(*rgb, 240))

    elif style == "badge":
        # Pastille numérotée moderne placée en haut à gauche de la zone ciblée
        r = 28
        bx, by = max(r + 10, x1), max(r + 10, y1)
        shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).ellipse([bx - r + 3, by - r + 5, bx + r + 3, by + r + 5], fill=(0, 0, 0, 110))
        shadow = shadow.filter(ImageFilter.GaussianBlur(radius=6))
        layer = Image.alpha_composite(layer, shadow)

        b_draw = ImageDraw.Draw(layer)
        b_draw.ellipse([bx - r, by - r, bx + r, by + r], fill=(*rgb, 255), outline=(255, 255, 255, 255), width=4)
        try:
            font = ImageFont.truetype("arialbd.ttf", 30)
        except Exception:
            font = ImageFont.load_default()
        label = str(step_idx)
        bbox = b_draw.textbbox((0, 0), label, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        b_draw.text((bx - tw // 2, by - th // 2 - 2), label, fill=(255, 255, 255, 255), font=font)

    return layer


def render_multi_preview(slide_path: Path, actions: list[dict]) -> Image.Image:
    """Superpose toutes les actions configurées sur la miniature pour vérification immédiate."""
    canvas = prepare_base_1080p(slide_path)
    for idx, act in enumerate(actions, start=1):
        overlay = generate_callout_overlay(canvas, act, idx)
        canvas = Image.alpha_composite(canvas, overlay)
    return canvas


# --------------------------------------------------------------------------
# 3. Synthèse Vocale & Animation Présentatrice
# --------------------------------------------------------------------------
async def _tts(text, voice, rate, out_path):
    await edge_tts.Communicate(text, voice, rate=rate).save(str(out_path))


def synthesize(text, voice, speed_pct, out_path: Path):
    asyncio.run(_tts(text, voice, f"{speed_pct:+d}%", out_path))


def generate_talking_avatar_did(image_path: Path, audio_path: Path, api_key: str, out_mp4: Path) -> Path:
    headers = {"Authorization": f"Basic {api_key.strip()}", "accept": "application/json"}
    with open(image_path, "rb") as f:
        res_img = requests.post("https://api.d-id.com/images", files={"image": f}, headers=headers, timeout=30)
        res_img.raise_for_status()
        image_url = res_img.json()["url"]
    with open(audio_path, "rb") as f:
        res_aud = requests.post("https://api.d-id.com/audios", files={"audio": f}, headers=headers, timeout=30)
        res_aud.raise_for_status()
        audio_url = res_aud.json()["url"]

    payload = {"source_url": image_url, "script": {"type": "audio", "audio_url": audio_url}}
    res_talk = requests.post("https://api.d-id.com/talks", json=payload, headers=headers, timeout=30)
    res_talk.raise_for_status()
    talk_id = res_talk.json()["id"]

    while True:
        status_res = requests.get(f"https://api.d-id.com/talks/{talk_id}", headers=headers, timeout=30).json()
        if status_res.get("status") == "done":
            out_mp4.write_bytes(requests.get(status_res["result_url"], timeout=60).content)
            return out_mp4
        elif status_res.get("status") == "error":
            raise RuntimeError(f"Erreur D-ID : {status_res}")
        time.sleep(2)


# --------------------------------------------------------------------------
# 4. Moteur Vidéo FFmpeg (Multi-overlays animés + Caméra + Médaillon)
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


def build_camera_filter(effect_code: str, duration: float) -> str:
    base_prep = (
        "scale=1920:1080:force_original_aspect_ratio=decrease,"
        "pad=1920:1080:(ow-iw)/2:(oh-ih)/2:color=white"
    )
    total_frames = max(int(duration * 25), 25)
    if effect_code == "static":
        return f"{base_prep},format=yuv420p"

    upscale = f"{base_prep},scale=3840:2160"
    d = total_frames
    formulas = {
        "zoom_in": f"z='1+0.10*(on/{d})':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'",
        "zoom_out": f"z='1.10-0.10*(on/{d})':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'",
        "pan_right": f"z='1.08':x='(iw-iw/zoom)*(on/{d})':y='ih/2-(ih/zoom/2)'",
        "pan_left": f"z='1.08':x='(iw-iw/zoom)*(1-on/{d})':y='ih/2-(ih/zoom/2)'",
        "pan_down": f"z='1.08':x='iw/2-(iw/zoom/2)':y='(ih-ih/zoom)*(on/{d})'",
        "pan_up": f"z='1.08':x='iw/2-(iw/zoom/2)':y='(ih-ih/zoom)*(1-on/{d})'",
    }
    zp = formulas.get(effect_code, formulas["zoom_in"])
    return f"{upscale},zoompan={zp}:d={d}:s=1920x1080:fps=25,format=yuv420p"


def build_segment(
    workdir: Path,
    slide_idx: int,
    image: Path,
    audio: Path | None,
    pause: float,
    silent_duration: float,
    effect_code: str,
    actions: list[dict],
    presenter_media: Path | None,
    presenter_pos: str,
    out: Path,
) -> float:
    duration = (get_duration(audio) + pause) if audio is not None else silent_duration
    vf_slide = build_camera_filter(effect_code, duration)

    inputs = ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(image)]
    next_input_idx = 1

    if audio is not None:
        inputs += ["-i", str(audio)]
        af_filter = f"[{next_input_idx}:a]apad=pad_dur={pause}[aout]"
    else:
        inputs += ["-f", "lavfi", "-t", f"{duration:.3f}", "-i", "anullsrc=r=24000:cl=mono"]
        af_filter = f"[{next_input_idx}:a]anull[aout]"
    next_input_idx += 1

    filter_chains = [f"[0:v]{vf_slide}[v_base]"]
    current_v = "[v_base]"

    # Génération et incrustation séquentielle de chaque action graphique avec fondu fluide (0.35s)
    if actions:
        base_1080p = prepare_base_1080p(image)
        for act_i, act in enumerate(actions, start=1):
            ov_img = generate_callout_overlay(base_1080p, act, act_i)
            ov_path = workdir / f"ov_{slide_idx}_{act_i}.png"
            ov_img.save(str(ov_path))

            t_start = max(0.0, float(act["start"]))
            t_end = min(duration, float(act["end"]))
            if t_end <= t_start + 0.2:
                continue

            fade_d = min(0.35, (t_end - t_start) * 0.3)
            inputs += ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(ov_path)]
            in_idx = next_input_idx
            next_input_idx += 1

            ov_tag = f"[ov_{act_i}]"
            out_tag = f"[v_step_{act_i}]"

            # Fondu d'entrée et de sortie doux sur le calque alpha
            filter_chains.append(
                f"[{in_idx}:v]format=rgba,"
                f"fade=t=in:st={t_start:.2f}:d={fade_d:.2f}:alpha=1,"
                f"fade=t=out:st={max(t_start, t_end - fade_d):.2f}:d={fade_d:.2f}:alpha=1{ov_tag}"
            )
            filter_chains.append(
                f"{current_v}{ov_tag}overlay=0:0:enable='between(t,{t_start:.2f},{t_end:.2f})'{out_tag}"
            )
            current_v = out_tag

    # Incrustation de la présentatrice en médaillon circulaire
    if presenter_media is not None and presenter_media.exists():
        is_image = presenter_media.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
        if is_image:
            inputs += ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        else:
            inputs += ["-stream_loop", "-1", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        pres_idx = next_input_idx

        margin = 40
        pos_map = {
            "Bas droite": f"W-w-{margin}:H-h-{margin}",
            "Bas gauche": f"{margin}:H-h-{margin}",
            "Haut droite": f"W-w-{margin}:{margin}",
        }
        xy = pos_map.get(presenter_pos, f"W-w-{margin}:H-h-{margin}")

        filter_chains.append(
            f"[{pres_idx}:v]scale=250:250:force_original_aspect_ratio=increase,crop=250:250,"
            f"format=yuva420p,geq=lum='p(X,Y)':cb='cb(X,Y)':cr='cr(X,Y)':"
            f"a='if(lte((X-125)*(X-125)+(Y-125)*(Y-125),123*123),255,0)'[pip]"
        )
        filter_chains.append(f"{current_v}[pip]overlay={xy}:shortest=1[vout]")
    else:
        filter_chains.append(f"{current_v}null[vout]")

    filter_chains.append(af_filter)
    filter_complex = ";".join(filter_chains)

    run_ffmpeg([
        *inputs,
        "-filter_complex", filter_complex,
        "-map", "[vout]",
        "-map", "[aout]",
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-r", "25",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-t", f"{duration:.3f}",
        str(out),
    ])
    return get_duration(out)


def assemble_with_transitions(segments: list[Path], durations: list[float], slide_configs: list[dict], out_path: Path):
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
        trans_dur = min(trans_dur, min(durations[i - 1], durations[i]) * 0.45)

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

    run_ffmpeg([
        *inputs,
        "-filter_complex", ";".join(filter_parts),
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
    segments, durations = [], []
    total = len(images)

    for i, (img, cfg) in enumerate(zip(images, slide_configs)):
        progress.progress((i / total) * 0.85, text=f"Rendu diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (cfg["script"] or "").strip()

        audio, slide_presenter = None, None
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            synthesize(text, voice, speed_pct, audio)
            if presenter_path is not None:
                is_img = presenter_path.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
                if is_img and did_api_key.strip():
                    avatar_mp4 = workdir / f"avatar_{i + 1:03d}.mp4"
                    slide_presenter = generate_talking_avatar_did(presenter_path, audio, did_api_key, avatar_mp4)
                else:
                    slide_presenter = presenter_path

        dur = build_segment(
            workdir, i + 1, img, audio, pause, silent_duration,
            cfg["effect"], cfg["actions"], slide_presenter, presenter_pos, seg,
        )
        segments.append(seg)
        durations.append(dur)

    progress.progress(0.90, text="Application des transitions et assemblage final…")
    final = workdir / "formation_studio.mp4"
    assemble_with_transitions(segments, durations, slide_configs, final)
    progress.progress(1.0, text="Terminé !")
    return final


# --------------------------------------------------------------------------
# 5. Interface Streamlit
# --------------------------------------------------------------------------
st.set_page_config(page_title="PPT → Vidéo Studio", page_icon="🎬", layout="wide")
st.title("🎬 Studio PPT → Vidéo de Formation")

with st.sidebar:
    st.header("1. Voix & Rythme")
    voice_label = st.selectbox("Voix off", list(VOICES.keys()))
    speed = st.slider("Vitesse de la voix (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause fin de diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    silent_duration = st.slider("Durée diapo muette (s)", 1.0, 10.0, 3.0, step=0.5)

    st.divider()
    st.header("2. Présentatrice")
    presenter_file = st.file_uploader(
        "Photo portrait ou vidéo animée",
        type=["png", "jpg", "jpeg", "webp", "mp4", "mov", "webm"],
    )
    presenter_pos = st.selectbox("Position du médaillon", ["Bas droite", "Bas gauche", "Haut droite"])
    did_api_key = st.text_input("Clé API D-ID (optionnel)", type="password")

    st.divider()
    st.header("3. Réglages par défaut")
    default_effect_label = st.selectbox("Caméra par défaut", list(CAMERA_EFFECTS.keys()), index=0)
    default_trans_label = st.selectbox("Transition par défaut", list(TRANSITIONS.keys()), index=1)
    default_trans_dur = st.slider("Durée transition (s)", 0.2, 2.0, 0.7, step=0.1)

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
            st.session_state[f"actions_{file_id}_{i}"] = []

    images = st.session_state["images"]
    workdir = st.session_state["workdir"]

    slide_configs = []
    for i, img in enumerate(images):
        actions_key = f"actions_{file_id}_{i}"
        if actions_key not in st.session_state:
            st.session_state[actions_key] = []

        with st.container(border=True):
            c_img, c_ctrl = st.columns([1.1, 2])

            with c_ctrl:
                # Ligne 1 : Caméra & Transition
                e_col1, e_col2, e_col3 = st.columns([2, 2, 1])
                eff_key = f"eff_{file_id}_{i}"
                if eff_key not in st.session_state:
                    st.session_state[eff_key] = default_effect_label
                chosen_eff = e_col1.selectbox("🎥 Mouvement caméra", list(CAMERA_EFFECTS.keys()), key=eff_key)

                if i > 0:
                    tr_key = f"tr_{file_id}_{i}"
                    trd_key = f"trd_{file_id}_{i}"
                    if tr_key not in st.session_state:
                        st.session_state[tr_key] = default_trans_label
                    if trd_key not in st.session_state:
                        st.session_state[trd_key] = default_trans_dur

                    chosen_tr = e_col2.selectbox(f"✨ Transition ({i} → {i + 1})", list(TRANSITIONS.keys()), key=tr_key)
                    chosen_trd = e_col3.number_input("Durée (s)", 0.2, 2.5, step=0.1, key=trd_key)
                else:
                    e_col2.caption("Première diapositive")
                    chosen_tr, chosen_trd = "Aucune (cut net)", 0.0

                # Ligne 2 : Script voix off (avec estimation de durée affichée)
                script_txt = st.text_area(
                    f"🎙️ Texte voix off — Diapo {i + 1}",
                    key=f"script_{file_id}_{i}",
                    height=110,
                )
                est_sec = max(silent_duration, round(len(script_txt.split()) / 2.4 + pause, 1)) if script_txt.strip() else silent_duration
                st.caption(f"⏱️ Durée estimée de la diapo : ~{est_sec} s")

                # Ligne 3 : Timeline des mises en avant successives
                st.markdown("**🎯 Séquence des mises en avant sur cette diapo**")
                if st.button("➕ Ajouter une mise en avant", key=f"add_act_{file_id}_{i}"):
                    prev_end = st.session_state[actions_key][-1]["end"] if st.session_state[actions_key] else 0.5
                    st.session_state[actions_key].append({
                        "style": "spotlight_soft",
                        "color": "Bleu Corporate (#2563EB)",
                        "start": round(prev_end, 1),
                        "end": round(prev_end + 3.5, 1),
                        "x": 15, "y": 25, "w": 70, "h": 20,
                    })
                    st.rerun()

                updated_actions = []
                for idx, act in enumerate(st.session_state[actions_key]):
                    with st.expander(
                        f"Étape {idx + 1} : {act['start']}s → {act['end']}s",
                        expanded=True,
                    ):
                        r1_c1, r1_c2, r1_c3, r1_c4, r1_c5 = st.columns([2.2, 1.5, 1, 1, 0.5])
                        style_labels = list(PRO_CALLOUT_STYLES.keys())
                        cur_style_idx = list(PRO_CALLOUT_STYLES.values()).index(act["style"])
                        chosen_st = r1_c1.selectbox(
                            "Effet visuel", style_labels, index=cur_style_idx, key=f"st_{file_id}_{i}_{idx}"
                        )
                        chosen_col = r1_c2.selectbox(
                            "Couleur", list(ACCENT_COLORS.keys()),
                            index=list(ACCENT_COLORS.keys()).index(act["color"]),
                            key=f"col_{file_id}_{i}_{idx}",
                        )
                        t_start = r1_c3.number_input(
                            "Début (s)", 0.0, 120.0, float(act["start"]), 0.5, key=f"ts_{file_id}_{i}_{idx}"
                        )
                        t_end = r1_c4.number_input(
                            "Fin (s)", 0.5, 120.0, float(act["end"]), 0.5, key=f"te_{file_id}_{i}_{idx}"
                        )
                        if r1_c5.button("🗑️", key=f"del_{file_id}_{i}_{idx}", help="Supprimer cette étape"):
                            st.session_state[actions_key].pop(idx)
                            st.rerun()

                        z1, z2, z3, z4 = st.columns(4)
                        ax = z1.slider("Gauche %", 0, 95, int(act["x"]), key=f"ax_{file_id}_{i}_{idx}")
                        ay = z2.slider("Haut %", 0, 95, int(act["y"]), key=f"ay_{file_id}_{i}_{idx}")
                        aw = z3.slider("Largeur %", 5, 100, int(act["w"]), key=f"aw_{file_id}_{i}_{idx}")
                        ah = z4.slider("Hauteur %", 3, 100, int(act["h"]), key=f"ah_{file_id}_{i}_{idx}")

                        updated_actions.append({
                            "style": PRO_CALLOUT_STYLES[chosen_st],
                            "color": chosen_col,
                            "start": t_start,
                            "end": t_end,
                            "x": ax, "y": ay, "w": aw, "h": ah,
                        })

                st.session_state[actions_key] = updated_actions

            # Aperçu temps réel sur la miniature avec toutes les étapes numérotées
            preview_img = render_multi_preview(img, updated_actions)
            c_img.image(preview_img, caption=f"Diapo {i + 1} (aperçu des zones)", use_container_width=True)

            slide_configs.append({
                "script": script_txt,
                "effect": CAMERA_EFFECTS[chosen_eff],
                "transition": TRANSITIONS[chosen_tr],
                "trans_dur": chosen_trd,
                "actions": updated_actions,
            })

    if st.button("🎬 Générer la vidéo finale", type="primary", use_container_width=True):
        presenter_path = None
        if presenter_file is not None:
            presenter_path = workdir / f"presenter_{presenter_file.name}"
            presenter_path.write_bytes(presenter_file.getvalue())

        progress = st.progress(0.0, text="Initialisation…")
        try:
            final = generate_video(
                workdir, images, slide_configs, VOICES[voice_label], speed, pause,
                silent_duration, presenter_path, presenter_pos, did_api_key, progress,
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
            file_name=Path(uploaded.name).stem + "_studio.mp4",
            mime="video/mp4",
        )
