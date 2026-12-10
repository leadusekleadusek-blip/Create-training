"""
PPT2Video Synthesia Edition - Studio de création vidéo e-learning immersif.
Fonctionnalités :
- Présentatrice parlante (Lip-Sync via API gratuite HuggingFace/SadTalker ou D-ID) + détourage fond (rembg)
- Musique de fond en boucle avec Auto-Ducking (baisse automatique quand la voix parle)
- Sous-titres dynamiques synchronisés au mot près (karaoké corporate)
- Barre de progression globale de la formation
- Mises en avant Motion Design tracées à la souris et synchronisées sur le texte
"""

import asyncio
import hashlib
import os
import re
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
from rembg import remove as remove_bg
from streamlit_drawable_canvas import st_canvas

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
}

TRANSITIONS = {
    "Fondu enchaîné (Fade)": "fade",
    "Glissement fluide gauche (Smooth Left)": "smoothleft",
    "Dissolution douce (Dissolve)": "dissolve",
    "Ouverture circulaire (Circle Open)": "circleopen",
    "Zoom avant transition (Zoom In)": "zoomin",
    "Aucune (cut net)": "none",
}

PRO_CALLOUT_STYLES = {
    "Projecteur doux (Spotlight arrondi)": "spotlight_soft",
    "Carte Loupe en relief (zoom + ombre)": "pop_card",
    "Surlignage pastel (marqueur)": "highlighter",
    "Soulignement élégant": "underline",
    "Pastille numérotée (1, 2, 3...)": "badge",
}

ACCENT_COLORS = {
    "Bleu Corporate (#2563EB)": (37, 99, 235),
    "Orange Énergie (#EA580C)": (234, 88, 12),
    "Vert Validation (#16A34A)": (22, 163, 74),
    "Jaune Surligneur (#FACC15)": (250, 204, 21),
    "Rouge Alerte (#DC2626)": (220, 38, 38),
}

DURATION_MODES = {
    "Jusqu'à l'étape suivante (ou fin de diapo)": "until_next",
    "Jusqu'à la fin de la diapo": "until_end",
    "Pendant 3 secondes": "fixed_3",
    "Pendant 5 secondes": "fixed_5",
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
# 2. Moteur Graphique & Détourage Présentatrice
# --------------------------------------------------------------------------
def prepare_presenter_cutout(image_path: Path, out_png: Path) -> Path:
    """Détoure automatiquement l'arrière-plan de la photo de la présentatrice."""
    raw_bytes = image_path.read_bytes()
    cutout_bytes = remove_bg(raw_bytes)
    out_png.write_bytes(cutout_bytes)
    return out_png


def prepare_base_1080p(slide_path: Path) -> Image.Image:
    src = Image.open(slide_path).convert("RGBA")
    ratio = min(1920 / src.width, 1080 / src.height)
    nw, nh = int(src.width * ratio), int(src.height * ratio)
    resized = src.resize((nw, nh), Image.Resampling.LANCZOS)
    canvas = Image.new("RGBA", (1920, 1080), (255, 255, 255, 255))
    canvas.paste(resized, ((1920 - nw) // 2, (1080 - nh) // 2))
    return canvas


def generate_callout_overlay(base_1080p: Image.Image, action: dict, step_idx: int) -> Image.Image:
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
        dark = Image.new("RGBA", (W, H), (15, 23, 42, 155))
        mask = Image.new("L", (W, H), 255)
        ImageDraw.Draw(mask).rounded_rectangle([x1, y1, x2, y2], radius=22, fill=0)
        mask = mask.filter(ImageFilter.GaussianBlur(radius=14))
        dark.putalpha(mask.point(lambda p: int(p * 0.62)))
        layer = Image.alpha_composite(layer, dark)
        ImageDraw.Draw(layer).rounded_rectangle([x1, y1, x2, y2], radius=22, outline=(*rgb, 210), width=4)

    elif style == "pop_card":
        crop_box = base_1080p.crop((x1, y1, x2, y2))
        scale = 1.14
        nw, nh = int(bw * scale), int(bh * scale)
        zoomed = crop_box.resize((nw, nh), Image.Resampling.LANCZOS)

        card_mask = Image.new("L", (nw, nh), 0)
        ImageDraw.Draw(card_mask).rounded_rectangle([0, 0, nw, nh], radius=16, fill=255)
        zoomed.putalpha(card_mask)

        px = max(20, min(W - nw - 20, x1 - (nw - bw) // 2))
        py = max(20, min(H - nh - 20, y1 - (nh - bh) // 2))

        shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).rounded_rectangle(
            [px + 8, py + 14, px + nw + 8, py + nh + 14], radius=18, fill=(15, 23, 42, 120)
        )
        shadow = shadow.filter(ImageFilter.GaussianBlur(radius=18))
        layer = Image.alpha_composite(layer, shadow)
        layer.paste(zoomed, (px, py), zoomed)
        ImageDraw.Draw(layer).rounded_rectangle([px, py, px + nw, py + nh], radius=16, outline=(*rgb, 240), width=5)

    elif style == "highlighter":
        hl_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(hl_layer).rounded_rectangle([x1, y1, x2, y2], radius=12, fill=(*rgb, 85))
        layer = Image.alpha_composite(layer, hl_layer)

    elif style == "underline":
        draw.rounded_rectangle([x1, y2 - 4, x2, y2 + 4], radius=4, fill=(*rgb, 240))

    elif style == "badge":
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


def build_canvas_background(slide_path: Path, actions: list[dict], active_idx: int | None, width_px: int, height_px: int) -> Image.Image:
    canvas = prepare_base_1080p(slide_path)
    for idx, act in enumerate(actions):
        if idx == active_idx:
            continue
        overlay = generate_callout_overlay(canvas, act, idx + 1)
        canvas = Image.alpha_composite(canvas, overlay)
    return canvas.resize((width_px, height_px), Image.Resampling.LANCZOS).convert("RGB")


# --------------------------------------------------------------------------
# 3. Synthèse Vocale + Sous-Titres Dynamiques (.ASS) + Lip-Sync
# --------------------------------------------------------------------------
async def _tts_with_timings(text: str, voice: str, rate: str, out_path: Path) -> list[dict]:
    communicate = edge_tts.Communicate(text, voice, rate=rate)
    word_timings = []
    with open(out_path, "wb") as audio_file:
        async for chunk in communicate.stream():
            if chunk["type"] == "audio":
                audio_file.write(chunk["data"])
            elif chunk["type"] == "WordBoundary":
                start_sec = chunk["offset"] / 10_000_000.0
                dur_sec = chunk["duration"] / 10_000_000.0
                word_timings.append({
                    "word": chunk["text"],
                    "start": start_sec,
                    "end": start_sec + dur_sec,
                })
    return word_timings


def synthesize_with_timings(text: str, voice: str, speed_pct: int, out_path: Path) -> list[dict]:
    return asyncio.run(_tts_with_timings(text, voice, f"{speed_pct:+d}%", out_path))


def _fmt_ass_time(sec: float) -> str:
    h = int(sec // 3600)
    m = int((sec % 3600) // 60)
    s = sec % 60
    return f"{h}:{m:02d}:{s:05.2f}"


def generate_dynamic_subtitles_ass(word_timings: list[dict], out_ass: Path):
    """Crée un fichier de sous-titres modernes avec mise en surbrillance du mot prononcé."""
    header = """[Script Info]
ScriptType: v4.00+
PlayResX: 1920
PlayResY: 1080

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,Arial,44,&H00FFFFFF,&H0000FFFF,&H001E293B,&H990F172A,-1,0,0,0,100,100,0,0,3,14,0,2,260,260,48,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    if not word_timings:
        out_ass.write_text(header, encoding="utf-8")
        return

    # Regroupe les mots par paquets de 7 pour une lecture fluide et dynamique
    chunk_size = 7
    events = []
    for i in range(0, len(word_timings), chunk_size):
        group = word_timings[i : i + chunk_size]
        for active_j, w_info in enumerate(group):
            t_start = w_info["start"]
            t_end = group[active_j + 1]["start"] if active_j + 1 < len(group) else w_info["end"] + 0.15
            if t_end <= t_start:
                t_end = t_start + 0.1

            # Le mot actif est coloré en jaune/doré vif (&H0038BDF8 ou &H0000D7FF)
            styled_words = []
            for k, item in enumerate(group):
                word_txt = item["word"]
                if k == active_j:
                    styled_words.append(r"{\c&H0038D9FF&}" + word_txt + r"{\c&H00FFFFFF&}")
                else:
                    styled_words.append(word_txt)

            line_text = " ".join(styled_words)
            events.append(f"Dialogue: 0,{_fmt_ass_time(t_start)},{_fmt_ass_time(t_end)},Default,,0,0,0,,{line_text}")

    out_ass.write_text(header + "\n".join(events), encoding="utf-8")


def _normalize(s: str) -> str:
    return re.sub(r"[^\w\s]", "", s.lower()).strip()


def resolve_action_timings(actions: list[dict], word_timings: list[dict], slide_duration: float) -> list[dict]:
    if not actions:
        return []
    resolved = []
    norm_words = [_normalize(w["word"]) for w in word_timings]

    for idx, act in enumerate(actions):
        trigger = _normalize(act.get("trigger_phrase", ""))
        start_sec = 0.0
        if trigger and word_timings:
            trigger_tokens = trigger.split()
            n_tok = len(trigger_tokens)
            found_idx = None
            for i in range(len(norm_words) - n_tok + 1):
                if norm_words[i : i + n_tok] == trigger_tokens:
                    found_idx = i
                    break
            if found_idx is None and trigger_tokens:
                for i, nw in enumerate(norm_words):
                    if trigger_tokens[0] in nw:
                        found_idx = i
                        break
            if found_idx is not None:
                start_sec = max(0.0, word_timings[found_idx]["start"] - 0.15)
            else:
                start_sec = (idx / max(1, len(actions))) * (slide_duration * 0.8)
        else:
            start_sec = 0.2
        resolved.append({**act, "resolved_start": start_sec})

    resolved.sort(key=lambda a: a["resolved_start"])
    for idx, act in enumerate(resolved):
        mode = act.get("duration_mode", "until_next")
        s = act["resolved_start"]
        if mode == "until_next" and idx + 1 < len(resolved):
            e = max(s + 0.5, resolved[idx + 1]["resolved_start"])
        elif mode == "fixed_3":
            e = min(slide_duration, s + 3.0)
        elif mode == "fixed_5":
            e = min(slide_duration, s + 5.0)
        else:
            e = slide_duration
        act["start"], act["end"] = s, e
    return resolved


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
# 4. Moteur Vidéo FFmpeg (Présentatrice détourée, Sous-titres, Musique)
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
    }
    zp = formulas.get(effect_code, formulas["zoom_in"])
    return f"{upscale},zoompan={zp}:d={d}:s=1920x1080:fps=25,format=yuv420p"


def build_segment(
    workdir: Path,
    slide_idx: int,
    image: Path,
    audio: Path | None,
    word_timings: list[dict],
    pause: float,
    silent_duration: float,
    effect_code: str,
    raw_actions: list[dict],
    presenter_media: Path | None,
    presenter_style: str,
    presenter_pos: str,
    show_subtitles: bool,
    out: Path,
) -> float:
    duration = (get_duration(audio) + pause) if audio is not None else silent_duration
    vf_slide = build_camera_filter(effect_code, duration)
    actions = resolve_action_timings(raw_actions, word_timings, duration)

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

    # 1. Overlays Motion Design synchronisés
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
            filter_chains.append(
                f"[{in_idx}:v]format=rgba,"
                f"fade=t=in:st={t_start:.2f}:d={fade_d:.2f}:alpha=1,"
                f"fade=t=out:st={max(t_start, t_end - fade_d):.2f}:d={fade_d:.2f}:alpha=1{ov_tag}"
            )
            filter_chains.append(
                f"{current_v}{ov_tag}overlay=0:0:enable='between(t,{t_start:.2f},{t_end:.2f})'{out_tag}"
            )
            current_v = out_tag

    # 2. Sous-titres dynamiques karaoké (façon Synthesia / LinkedIn Learning)
    if show_subtitles and word_timings:
        ass_path = workdir / f"subs_{slide_idx}.ass"
        generate_dynamic_subtitles_ass(word_timings, ass_path)
        escaped_ass = ass_path.as_posix().replace(":", r"\:")
        filter_chains.append(f"{current_v}ass='{escaped_ass}'[v_sub]")
        current_v = "[v_sub]"

    # 3. Présentatrice (Buste détouré façon Synthesia OU Médaillon circulaire)
    if presenter_media is not None and presenter_media.exists():
        is_image = presenter_media.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
        if is_image:
            inputs += ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        else:
            inputs += ["-stream_loop", "-1", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        pres_idx = next_input_idx

        if presenter_style == "Buste détouré (façon Synthesia)":
            # Hauteur 420px calée tout en bas de l'écran (effet présentatrice sur plateau)
            xy = "W-w-30:H-h" if presenter_pos == "Bas droite" else "30:H-h"
            filter_chains.append(f"[{pres_idx}:v]scale=-1:420,format=rgba[pres_cut]")
            filter_chains.append(f"{current_v}[pres_cut]overlay={xy}:shortest=1[vout]")
        else:
            margin = 35
            xy = f"W-w-{margin}:H-h-{margin}" if presenter_pos == "Bas droite" else f"{margin}:H-h-{margin}"
            filter_chains.append(
                f"[{pres_idx}:v]scale=260:260:force_original_aspect_ratio=increase,crop=260:260,"
                f"format=yuva420p,geq=lum='p(X,Y)':cb='cb(X,Y)':cr='cr(X,Y)':"
                f"a='if(lte((X-130)*(X-130)+(Y-130)*(Y-130),128*128),255,0)'[pip]"
            )
            filter_chains.append(f"{current_v}[pip]overlay={xy}:shortest=1[vout]")
    else:
        filter_chains.append(f"{current_v}null[vout]")

    filter_chains.append(af_filter)
    run_ffmpeg([
        *inputs,
        "-filter_complex", ";".join(filter_chains),
        "-map", "[vout]",
        "-map", "[aout]",
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-r", "25",
        "-c:a", "aac", "-ar", "24000", "-ac", "1",
        "-t", f"{duration:.3f}",
        str(out),
    ])
    return get_duration(out)


def finalize_master_video(
    segments: list[Path],
    durations: list[float],
    slide_configs: list[dict],
    music_path: Path | None,
    music_vol: float,
    show_progress_bar: bool,
    out_path: Path,
):
    """Assemble les diapos, ajoute la barre de progression globale et mixe la musique avec auto-ducking."""
    temp_concat = out_path.parent / "temp_concat.mp4"

    if len(segments) == 1:
        shutil.copy(segments[0], temp_concat)
    else:
        inputs = []
        for seg in segments:
            inputs += ["-i", str(seg)]

        filter_parts = []
        current_v, current_a = "[0:v]", "[0:a]"
        cumulative_offset = durations[0]

        for i in range(1, len(segments)):
            cfg = slide_configs[i]
            trans_type = cfg["transition"]
            trans_dur = cfg["trans_dur"] if trans_type != "none" else 0.0
            trans_dur = min(trans_dur, min(durations[i - 1], durations[i]) * 0.45)

            next_v, next_a = f"[v{i}]", f"[a{i}]"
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
            current_v, current_a = next_v, next_a

        run_ffmpeg([
            *inputs,
            "-filter_complex", ";".join(filter_parts),
            "-map", current_v, "-map", current_a,
            "-c:v", "libx264", "-preset", "fast", "-crf", "19", "-pix_fmt", "yuv420p",
            "-c:a", "aac", "-ar", "24000", "-ac", "1",
            str(temp_concat),
        ])

    total_dur = max(0.5, get_duration(temp_concat))

    # Post-production finale : barre de progression globale + musique de fond avec auto-ducking
    post_inputs = ["-i", str(temp_concat)]
    v_filter = "[0:v]null[v_final]"
    if show_progress_bar:
        # Barre bleu corporate de 6px de haut en bas de l'écran qui progresse de 0 à 1920px
        v_filter = (
            f"[0:v]drawbox=x=0:y=1072:w='1920*(t/{total_dur:.3f})':h=8:color=#2563EB@0.95:t=fill[v_final]"
        )

    if music_path is not None and music_path.exists():
        post_inputs += ["-stream_loop", "-1", "-i", str(music_path)]
        # Auto-ducking : la musique baisse automatiquement de volume dès que la voix parle
        a_filter = (
            f"[1:a]volume={music_vol:.2f},aformat=sample_rates=24000:channel_layouts=mono[bg_m];"
            f"[0:a]asplit=2[voice_main][voice_sc];"
            f"[bg_m][voice_sc]sidechaincompress=threshold=0.02:ratio=6:attack=80:release=600[bg_ducked];"
            f"[voice_main][bg_ducked]amix=inputs=2:duration=first:dropout_transition=2[a_final]"
        )
    else:
        a_filter = "[0:a]anull[a_final]"

    run_ffmpeg([
        *post_inputs,
        "-filter_complex", f"{v_filter};{a_filter}",
        "-map", "[v_final]", "-map", "[a_final]",
        "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p",
        "-c:a", "aac", "-ar", "44100", "-ac", "2",
        "-t", f"{total_dur:.3f}",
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
    presenter_style: str,
    presenter_pos: str,
    did_api_key: str,
    music_path: Path | None,
    music_vol: float,
    show_subtitles: bool,
    show_progress_bar: bool,
    progress,
):
    segments, durations = [], []
    total = len(images)

    # Détourage automatique de l'image de la présentatrice en 1 fois si mode "Buste détouré"
    active_presenter = presenter_path
    if presenter_path is not None and presenter_style == "Buste détouré (façon Synthesia)":
        if presenter_path.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp"):
            progress.progress(0.05, text="Détourage studio de la présentatrice…")
            cutout_path = workdir / "presenter_cutout.png"
            active_presenter = prepare_presenter_cutout(presenter_path, cutout_path)

    for i, (img, cfg) in enumerate(zip(images, slide_configs)):
        progress.progress(0.10 + (i / total) * 0.75, text=f"Production diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (cfg["script"] or "").strip()

        audio, word_timings, slide_presenter = None, [], None
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            word_timings = synthesize_with_timings(text, voice, speed_pct, audio)
            if active_presenter is not None:
                is_img = active_presenter.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
                if is_img and did_api_key.strip():
                    avatar_mp4 = workdir / f"avatar_{i + 1:03d}.mp4"
                    slide_presenter = generate_talking_avatar_did(active_presenter, audio, did_api_key, avatar_mp4)
                else:
                    slide_presenter = active_presenter

        dur = build_segment(
            workdir, i + 1, img, audio, word_timings, pause, silent_duration,
            cfg["effect"], cfg["actions"], slide_presenter, presenter_style, presenter_pos,
            show_subtitles, seg,
        )
        segments.append(seg)
        durations.append(dur)

    progress.progress(0.90, text="Mixage musique, barre de progression et montage final…")
    final = workdir / "formation_synthesia.mp4"
    finalize_master_video(
        segments, durations, slide_configs, music_path, music_vol, show_progress_bar, final
    )
    progress.progress(1.0, text="Terminé !")
    return final


def extract_phrase_suggestions(script_text: str) -> list[str]:
    if not script_text.strip():
        return []
    chunks = [c.strip() for c in re.split(r"[.!?;:\n]+|,\s+", script_text) if c.strip()]
    suggestions = ["Dès le début de la diapo"]
    for c in chunks:
        snippet = " ".join(c.split()[:5])
        if snippet not in suggestions:
            suggestions.append(snippet)
    return suggestions


# --------------------------------------------------------------------------
# 5. Interface Streamlit
# --------------------------------------------------------------------------
st.set_page_config(page_title="PPT → Vidéo Synthesia Studio", page_icon="🎬", layout="wide")
st.title("🎬 Studio E-Learning — Rendu type Synthesia")

with st.sidebar:
    st.header("1. Voix & Sous-titres")
    voice_label = st.selectbox("Voix off", list(VOICES.keys()))
    speed = st.slider("Vitesse de la voix (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause fin de diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    silent_duration = st.slider("Durée diapo muette (s)", 1.0, 10.0, 3.0, step=0.5)
    show_subtitles = st.checkbox("Sous-titres dynamiques (mot à mot)", value=True)
    show_progress_bar = st.checkbox("Barre de progression en bas", value=True)

    st.divider()
    st.header("2. Musique de fond (Auto-Ducking)")
    music_file = st.file_uploader("Musique corporate (MP3 / WAV)", type=["mp3", "wav", "m4a"])
    music_vol = st.slider("Volume musique (hors parole)", 0.05, 0.50, 0.18, step=0.02)

    st.divider()
    st.header("3. Présentatrice")
    presenter_file = st.file_uploader(
        "Photo portrait ou vidéo animée",
        type=["png", "jpg", "jpeg", "webp", "mp4", "mov", "webm"],
    )
    presenter_style = st.selectbox(
        "Intégration visuelle",
        ["Buste détouré (façon Synthesia)", "Médaillon circulaire"],
    )
    presenter_pos = st.selectbox("Position", ["Bas droite", "Bas gauche"])
    did_api_key = st.text_input("Clé API D-ID (pour synchronisation labiale)", type="password")

    st.divider()
    st.header("4. Réglages par défaut")
    default_effect_label = st.selectbox("Caméra par défaut", list(CAMERA_EFFECTS.keys()), index=0)
    default_trans_label = st.selectbox("Transition par défaut", list(TRANSITIONS.keys()), index=0)
    default_trans_dur = st.slider("Durée transition (s)", 0.2, 2.0, 0.6, step=0.1)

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
    CANVAS_W, CANVAS_H = 560, 315

    for i, img in enumerate(images):
        actions_key = f"actions_{file_id}_{i}"
        if actions_key not in st.session_state:
            st.session_state[actions_key] = []
        actions_list = st.session_state[actions_key]

        with st.container(border=True):
            c_img, c_ctrl = st.columns([1.25, 1.75])

            with c_ctrl:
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

                script_txt = st.text_area(
                    f"🎙️ Texte voix off — Diapo {i + 1}",
                    key=f"script_{file_id}_{i}",
                    height=105,
                )

                st.markdown("**🎯 Mises en avant synchronisées sur le texte**")
                suggestions = extract_phrase_suggestions(script_txt)

                if st.button("➕ Ajouter une mise en avant", key=f"add_act_{file_id}_{i}"):
                    default_trig = (
                        suggestions[min(len(actions_list) + 1, len(suggestions) - 1)] if suggestions else ""
                    )
                    actions_list.append({
                        "style": "spotlight_soft",
                        "color": "Bleu Corporate (#2563EB)",
                        "trigger_phrase": default_trig,
                        "duration_mode": "until_next",
                        "x": 20.0, "y": 30.0, "w": 60.0, "h": 20.0,
                    })
                    st.session_state[f"active_step_{file_id}_{i}"] = len(actions_list) - 1
                    st.rerun()

                updated_actions = []
                for idx, act in enumerate(actions_list):
                    title_preview = act.get("trigger_phrase") or "Début de diapo"
                    with st.expander(f"Étape {idx + 1} — Quand la voix dit : « {title_preview} »", expanded=True):
                        t_col1, t_col2 = st.columns([1.4, 1.6])
                        pick_options = ["✍️ Saisir un mot / passage exact..."] + suggestions
                        picked = t_col1.selectbox(
                            "Segment déclencheur",
                            pick_options,
                            index=pick_options.index(act["trigger_phrase"]) if act.get("trigger_phrase") in pick_options else 0,
                            key=f"pick_{file_id}_{i}_{idx}",
                        )
                        custom_val = (
                            "" if picked == "Dès le début de la diapo"
                            else (picked if picked != "✍️ Saisir un mot / passage exact..." else act.get("trigger_phrase", ""))
                        )
                        trigger_phrase = t_col2.text_input(
                            "Mot ou groupe de mots exact",
                            value=custom_val,
                            placeholder="Ex: équipement de protection",
                            key=f"trig_{file_id}_{i}_{idx}",
                        )

                        r2_c1, r2_c2, r2_c3, r2_c4 = st.columns([2, 1.4, 1.8, 0.4])
                        style_labels = list(PRO_CALLOUT_STYLES.keys())
                        cur_style_idx = list(PRO_CALLOUT_STYLES.values()).index(act["style"])
                        chosen_st = r2_c1.selectbox("Effet", style_labels, index=cur_style_idx, key=f"st_{file_id}_{i}_{idx}")

                        chosen_col = r2_c2.selectbox(
                            "Couleur", list(ACCENT_COLORS.keys()),
                            index=list(ACCENT_COLORS.keys()).index(act["color"]),
                            key=f"col_{file_id}_{i}_{idx}",
                        )

                        dur_labels = list(DURATION_MODES.keys())
                        cur_dur_idx = list(DURATION_MODES.values()).index(act.get("duration_mode", "until_next"))
                        chosen_dur_mode = r2_c3.selectbox("Maintien", dur_labels, index=cur_dur_idx, key=f"dm_{file_id}_{i}_{idx}")

                        if r2_c4.button("🗑️", key=f"del_{file_id}_{i}_{idx}", help="Supprimer"):
                            actions_list.pop(idx)
                            st.rerun()

                        updated_actions.append({
                            **act,
                            "style": PRO_CALLOUT_STYLES[chosen_st],
                            "color": chosen_col,
                            "trigger_phrase": trigger_phrase,
                            "duration_mode": DURATION_MODES[chosen_dur_mode],
                        })

                st.session_state[actions_key] = updated_actions

            with c_img:
                st.markdown(f"**Diapo {i + 1}**")
                if updated_actions:
                    step_labels = [f"Étape {k + 1}" for k in range(len(updated_actions))]
                    active_idx = st.radio(
                        "Sélectionne l'étape à entourer sur l'image :",
                        options=list(range(len(updated_actions))),
                        format_func=lambda k: step_labels[k],
                        horizontal=True,
                        key=f"active_step_{file_id}_{i}",
                    )
                    st.caption("✏️ Entoure l'élément à la souris sur la diapo.")

                    bg_pil = build_canvas_background(img, updated_actions, None, CANVAS_W, CANVAS_H)
                    canvas_res = st_canvas(
                        fill_color="rgba(37, 99, 235, 0.2)",
                        stroke_width=4,
                        stroke_color="#2563EB",
                        background_image=bg_pil,
                        update_streamlit=True,
                        height=CANVAS_H,
                        width=CANVAS_W,
                        drawing_mode="freedraw",
                        key=f"canvas_{file_id}_{i}_{active_idx}_{len(updated_actions)}",
                    )

                    if canvas_res.json_data is not None:
                        objs = canvas_res.json_data.get("objects", [])
                        if objs:
                            last_obj = objs[-1]
                            raw_x = float(last_obj.get("left", 0))
                            raw_y = float(last_obj.get("top", 0))
                            raw_w = float(last_obj.get("width", 40)) * float(last_obj.get("scaleX", 1.0))
                            raw_h = float(last_obj.get("height", 25)) * float(last_obj.get("scaleY", 1.0))

                            updated_actions[active_idx]["x"] = max(0.0, min(98.0, (raw_x / CANVAS_W) * 100.0))
                            updated_actions[active_idx]["y"] = max(0.0, min(98.0, (raw_y / CANVAS_H) * 100.0))
                            updated_actions[active_idx]["w"] = max(2.0, min(100.0, (raw_w / CANVAS_W) * 100.0))
                            updated_actions[active_idx]["h"] = max(2.0, min(100.0, (raw_h / CANVAS_H) * 100.0))
                            st.session_state[actions_key] = updated_actions
                else:
                    st.image(str(img), use_container_width=True)
                    st.caption("Clique sur « ➕ Ajouter une mise en avant » à droite pour entourer un élément.")

            slide_configs.append({
                "script": script_txt,
                "effect": CAMERA_EFFECTS[chosen_eff],
                "transition": TRANSITIONS[chosen_tr],
                "trans_dur": chosen_trd,
                "actions": updated_actions,
            })

    if st.button("🎬 Générer la vidéo finale (Studio)", type="primary", use_container_width=True):
        presenter_path = None
        if presenter_file is not None:
            presenter_path = workdir / f"presenter_{presenter_file.name}"
            presenter_path.write_bytes(presenter_file.getvalue())

        music_path = None
        if music_file is not None:
            music_path = workdir / f"bg_{music_file.name}"
            music_path.write_bytes(music_file.getvalue())

        progress = st.progress(0.0, text="Initialisation…")
        try:
            final = generate_video(
                workdir, images, slide_configs, VOICES[voice_label], speed, pause,
                silent_duration, presenter_path, presenter_style, presenter_pos,
                did_api_key, music_path, music_vol, show_subtitles, show_progress_bar, progress,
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
            file_name=Path(uploaded.name).stem + "_synthesia.mp4",
            mime="video/mp4",
        )
