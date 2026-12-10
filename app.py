"""
PPT2Video Synthesia Edition - Studio E-Learning Automatisé.
- Rédaction automatique des scripts voix off dès l'import du PPTX (par Vision IA sur les images/schémas + reformulation fluide)
- Double moteur d'extraction PPTX : LibreOffice HD ou Moteur Python natif (images, formes, tableaux, textes)
- Présentatrice parlante (SadTalker gratuit ou D-ID) + détourage studio
- Banque intégrée de musiques libres de droits avec Auto-Ducking
- Sous-titres dynamiques karaoké + Mises en avant tracées à la souris
"""

import asyncio
import hashlib
import io
import os
import re
import shutil
import subprocess
import tempfile
import textwrap
import time
from pathlib import Path

import edge_tts
import fitz  # PyMuPDF
import imageio_ffmpeg
import requests
import streamlit as st
from google import genai
from gradio_client import Client, handle_file
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from rembg import remove as remove_bg
from streamlit_drawable_canvas import st_canvas

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()

VOICES = {
    "Denise (femme, France - chaleureuse)": "fr-FR-DeniseNeural",
    "Vivienne (femme, France - dynamique)": "fr-FR-VivienneMultilingualNeural",
    "Eloise (femme, France - posée)": "fr-FR-EloiseNeural",
    "Henri (homme, France - formateur)": "fr-FR-HenriNeural",
    "Remy (homme, France - moderne)": "fr-FR-RemyMultilingualNeural",
}

ROYALTY_FREE_MUSIC_BANK = {
    "Aucune musique": None,
    "Corporate Moderne & Positif (recommandé formation)": "https://www.soundhelix.com/examples/mp3/SoundHelix-Song-1.mp3",
    "Tech & Innovation (rythme léger)": "https://www.soundhelix.com/examples/mp3/SoundHelix-Song-2.mp3",
    "Doux & Pédagogique (concentration)": "https://www.soundhelix.com/examples/mp3/SoundHelix-Song-3.mp3",
    "Énergie & Dynamisme (sécurité / terrain)": "https://www.soundhelix.com/examples/mp3/SoundHelix-Song-8.mp3",
    "Ambient Calme & Épuré": "https://www.soundhelix.com/examples/mp3/SoundHelix-Song-10.mp3",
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
# 1. Extraction des documents (LibreOffice OU Secours 100 % Python natif)
# --------------------------------------------------------------------------
def find_soffice():
    path = shutil.which("soffice") or shutil.which("libreoffice")
    if path:
        return path
    for c in [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    ]:
        if os.path.exists(c):
            return c
    return None


def pptx_to_pdf(pptx_path: Path, outdir: Path) -> Path | None:
    soffice = find_soffice()
    if not soffice:
        return None
    try:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx_path)],
            check=True, timeout=600, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        pdf_out = outdir / (pptx_path.stem + ".pdf")
        return pdf_out if pdf_out.exists() else None
    except Exception:
        return None


def _get_python_font(size_px: int, bold: bool = False):
    candidates = (
        [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            r"C:\Windows\Fonts\arialbd.ttf",
        ]
        if bold
        else [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            r"C:\Windows\Fonts\arial.ttf",
        ]
    )
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, max(12, size_px))
            except Exception:
                pass
    return ImageFont.load_default()


def _extract_rgb_color(color_format, default=(30, 41, 59)):
    try:
        if color_format and color_format.type is not None and color_format.rgb:
            rgb = color_format.rgb
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return default


def _render_shape_recursive(shape, canvas: Image.Image, draw: ImageDraw.Draw, sx: float, sy: float, lines_acc: list):
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            _render_shape_recursive(child, canvas, draw, sx, sy, lines_acc)
        return

    left = int((shape.left or 0) * sx)
    top = int((shape.top or 0) * sy)
    width = max(1, int((shape.width or 0) * sx))
    height = max(1, int((shape.height or 0) * sy))

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGBA")
            pic = pic.resize((width, height), Image.Resampling.LANCZOS)
            canvas.paste(pic, (left, top), pic)
        except Exception:
            pass
        return

    try:
        if shape.fill and shape.fill.type == 1:
            bg_rgb = _extract_rgb_color(shape.fill.fore_color, default=None)
            if bg_rgb:
                draw.rounded_rectangle([left, top, left + width, top + height], radius=8, fill=(*bg_rgb, 255))
    except Exception:
        pass

    if shape.has_table:
        table = shape.table
        rows, cols = len(table.rows), len(table.columns)
        if rows > 0 and cols > 0:
            cell_w, cell_h = width // cols, height // rows
            font_tbl = _get_python_font(max(14, min(22, cell_h // 3)))
            for r_idx, row in enumerate(table.rows):
                row_items = []
                for c_idx, cell in enumerate(row.cells):
                    cx1, cy1 = left + c_idx * cell_w, top + r_idx * cell_h
                    fill_c = (241, 245, 249, 255) if r_idx == 0 else (255, 255, 255, 255)
                    draw.rectangle([cx1, cy1, cx1 + cell_w, cy1 + cell_h], fill=fill_c, outline=(203, 213, 225, 255), width=2)
                    c_txt = " ".join(cell.text.split())
                    if c_txt:
                        row_items.append(c_txt)
                        wrapped = textwrap.fill(c_txt, width=max(8, cell_w // 11))
                        draw.multiline_text((cx1 + 8, cy1 + 6), wrapped, fill=(15, 23, 42, 255), font=font_tbl)
                if row_items:
                    lines_acc.append(" : ".join(row_items))
        return

    if shape.has_text_frame:
        cur_y = top + 6
        for para in shape.text_frame.paragraphs:
            p_text = para.text.strip()
            if not p_text:
                cur_y += 14
                continue
            lines_acc.append(p_text)

            font_pt = 20
            is_bold = False
            txt_rgb = (30, 41, 59)
            if para.runs:
                r0 = para.runs[0]
                if r0.font.size:
                    font_pt = int(r0.font.size.pt)
                is_bold = bool(r0.font.bold)
                txt_rgb = _extract_rgb_color(r0.font.color, default=(30, 41, 59))

            px_size = max(16, min(68, int(font_pt * 1.45)))
            font = _get_python_font(px_size, bold=is_bold)
            prefix = "• " if para.level > 0 else ""
            full_line = prefix + p_text

            avg_char_w = max(7, px_size * 0.54)
            wrap_chars = max(12, int((width - 16) / avg_char_w))
            wrapped = textwrap.fill(full_line, width=wrap_chars)

            draw.multiline_text(
                (left + 8 + para.level * 20, cur_y),
                wrapped,
                fill=(*txt_rgb, 255),
                font=font,
                spacing=6,
            )
            bbox = draw.multiline_textbbox((0, 0), wrapped, font=font, spacing=6)
            cur_y += (bbox[3] - bbox[1]) + 10


def pptx_to_slides_pure_python(pptx_path: Path, outdir: Path):
    prs = Presentation(str(pptx_path))
    W, H = 1920, 1080
    slide_w = prs.slide_width or 9144000
    slide_h = prs.slide_height or 6858000
    sx, sy = W / slide_w, H / slide_h

    images, structured_lines, notes = [], [], []

    for i, slide in enumerate(prs.slides):
        note_txt = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        notes.append(note_txt)

        bg_color = (255, 255, 255, 255)
        try:
            if slide.background and slide.background.fill and slide.background.fill.type == 1:
                rgb = _extract_rgb_color(slide.background.fill.fore_color, default=(255, 255, 255))
                bg_color = (*rgb, 255)
        except Exception:
            pass

        canvas = Image.new("RGBA", (W, H), bg_color)
        draw = ImageDraw.Draw(canvas)
        slide_lines = []

        for shape in slide.shapes:
            _render_shape_recursive(shape, canvas, draw, sx, sy, slide_lines)

        img_path = outdir / f"slide_{i + 1:03d}.png"
        canvas.convert("RGB").save(str(img_path), format="PNG")
        images.append(img_path)
        structured_lines.append(slide_lines)

    return images, structured_lines, notes


def read_pptx_notes_and_lines(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    notes, all_lines = [], []
    for s in prs.slides:
        notes.append(s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else "")
        lines = []
        for sh in s.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    if p.text.strip():
                        lines.append(p.text.strip())
        all_lines.append(lines)
    return notes, all_lines


def pdf_to_slides(pdf_path: Path, outdir: Path):
    images, structured_lines = [], []
    doc = fitz.open(str(pdf_path))
    for i, page in enumerate(doc):
        zoom = 2560 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = outdir / f"slide_{i + 1:03d}.png"
        pix.save(str(img))
        images.append(img)
        lines = [" ".join(ln.split()) for ln in page.get_text().splitlines() if ln.strip()]
        structured_lines.append(lines)
    doc.close()
    return images, structured_lines


def build_natural_sentences_fallback(structured_lines: list[list[str]], notes: list[str] | None) -> list[str]:
    """Transforme les listes de puces sèches en vraies phrases fluides si aucune clé API IA n'est fournie."""
    total = len(structured_lines)
    scripts = []

    for i, lines in enumerate(structured_lines):
        if notes and i < len(notes) and notes[i].strip():
            scripts.append(notes[i].strip())
            continue

        clean_lines = [re.sub(r"^[•\-\*▪►]+\s*", "", ln).strip() for ln in lines if ln.strip()]
        if not clean_lines:
            scripts.append("Observons attentivement les éléments visuels présentés sur cette diapositive.")
            continue

        title = clean_lines[0].rstrip(".:")
        points = [p.rstrip(".") for p in clean_lines[1:] if len(p) > 2]

        if i == 0:
            intro = f"Bienvenue dans cette formation consacrée à {title.lower()}."
        elif i == total - 1:
            intro = f"Pour conclure cette présentation, faisons le point sur {title.lower()}."
        else:
            intro = f"Abordons maintenant un point essentiel : {title}."

        if not points:
            scripts.append(intro)
            continue

        # Articulation grammaticale des points clés en phrases complètes
        formatted_pts = []
        connectors = [
            "Tout d'abord, il est important de noter que",
            "Ensuite, gardez à l'esprit",
            "De plus,",
            "Par ailleurs,",
            "Enfin,",
        ]
        for idx, pt in enumerate(points):
            pt_lower = pt[0].lower() + pt[1:] if len(pt) > 1 else pt.lower()
            conn = connectors[min(idx, len(connectors) - 1)]
            # Évite les doublons de "que"
            if conn.endswith("que") and pt_lower.startswith(("que ", "qu'")):
                conn = conn[:-4]
            formatted_pts.append(f"{conn} {pt_lower}.")

        scripts.append(f"{intro} {' '.join(formatted_pts)}")

    return scripts


def prepare_document(uploaded):
    workdir = Path(tempfile.mkdtemp(prefix="ppt2video_"))
    src = workdir / uploaded.name
    src.write_bytes(uploaded.getvalue())

    notes = None
    engine_used = "PDF natif"

    if src.suffix.lower() in (".pptx", ".pptm"):
        pdf = pptx_to_pdf(src, workdir)
        if pdf is not None:
            notes, structured_lines = read_pptx_notes_and_lines(src)
            images, _ = pdf_to_slides(pdf, workdir)
            engine_used = "LibreOffice HD"
        else:
            images, structured_lines, notes = pptx_to_slides_pure_python(src, workdir)
            engine_used = "Moteur Python natif"
    elif src.suffix.lower() == ".pdf":
        images, structured_lines = pdf_to_slides(src, workdir)
    else:
        raise RuntimeError("Format non pris en charge (PPTX ou PDF uniquement).")

    fallback_scripts = build_natural_sentences_fallback(structured_lines, notes)
    return workdir, images, fallback_scripts, structured_lines, notes, engine_used


# --------------------------------------------------------------------------
# 2. Rédaction Pédagogique par Vision IA (Analyse des images & schémas)
# --------------------------------------------------------------------------
def generate_pedagogical_scripts_with_vision(
    images: list[Path],
    structured_lines: list[list[str]],
    notes: list[str] | None,
    gemini_api_key: str,
    training_context: str,
) -> list[str]:
    client = genai.Client(api_key=gemini_api_key.strip())
    total = len(images)
    generated_scripts = []

    for i, img_path in enumerate(images):
        pil_img = Image.open(img_path)
        note_hint = notes[i] if (notes and i < len(notes) and notes[i]) else "Aucune note présentateur."
        raw_txt = " | ".join(structured_lines[i]) if i < len(structured_lines) else ""

        position_hint = (
            "PREMIÈRE diapositive (introduction : souhaite la bienvenue, annonce clairement l'objectif du module et commente le visuel d'ouverture)."
            if i == 0
            else (
                "DERNIÈRE diapositive (conclusion : synthétise les messages clés à retenir sur le terrain et clôture chaleureusement)."
                if i == total - 1
                else f"Diapositive {i + 1} sur {total} (assure une transition naturelle avec la diapositive précédente)."
            )
        )

        prompt = f"""Tu es un formateur professionnel et concepteur e-learning expert (style Synthesia / LinkedIn Learning).
Regarde attentivement l'image de la diapositive {i + 1}/{total} ci-jointe et rédige le script oral complet de la voix off.

Contexte de la formation : {training_context or "Formation professionnelle en entreprise"}
Rôle de la diapo : {position_hint}
Notes du formateur : {note_hint}
Textes présents sur la diapo : {raw_txt}

RÈGLES IMPÉRATIVES :
1. NE TE CONTENTE JAMAIS DU TEXTE SEUL : analyse en priorité les IMAGES, PHOTOS, SCHÉMAS, ICONES, GRAPHIQUES ou PICTOGRAMMES visibles sur la diapositive, et explique-les concrètement à l'apprenant (ex: "Comme on le voit sur l'illustration...", "Ce schéma montre clairement que...").
2. INTERDICTION DE LIRE LES PUCES MOT À MOT : transforme toutes les idées en vraies phrases complètes, structurées, naturelles et pédagogiques, comme un formateur qui s'adresse directement à son auditoire ("vous").
3. Utilise une ponctuation riche et naturelle pour guider l'intonation de la voix off.
4. Écris UNIQUEMENT le texte destiné à être lu à voix haute : aucun titre, aucun astérisque, aucun tiret, aucune indication entre parenthèses.
5. Longueur idéale : 45 à 95 mots par diapositive."""

        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[pil_img, prompt],
        )
        script_clean = (response.text or "").strip()
        generated_scripts.append(script_clean if script_clean else raw_txt)

    return generated_scripts


def get_music_file(selected_track: str, uploaded_music, workdir: Path) -> Path | None:
    if uploaded_music is not None:
        m_path = workdir / f"custom_{uploaded_music.name}"
        m_path.write_bytes(uploaded_music.getvalue())
        return m_path

    url = ROYALTY_FREE_MUSIC_BANK.get(selected_track)
    if not url:
        return None

    cache_dir = Path(tempfile.gettempdir()) / "ppt2video_music_cache"
    cache_dir.mkdir(exist_ok=True)
    cached_file = cache_dir / f"{hashlib.md5(url.encode()).hexdigest()}.mp3"

    if not cached_file.exists():
        resp = requests.get(url, timeout=30)
        resp.raise_for_status()
        cached_file.write_bytes(resp.content)
    return cached_file


# --------------------------------------------------------------------------
# 3. Moteur Graphique & Animation Réelle de la Présentatrice
# --------------------------------------------------------------------------
def prepare_presenter_cutout(image_path: Path, out_png: Path) -> Path:
    raw_bytes = image_path.read_bytes()
    cutout_bytes = remove_bg(raw_bytes)
    out_png.write_bytes(cutout_bytes)
    return out_png


def generate_talking_avatar_free_hf(image_path: Path, audio_path: Path, out_mp4: Path) -> Path:
    spaces = ["vinthony/SadTalker", "fffiloni/SadTalker"]
    last_err = None
    for space_id in spaces:
        try:
            client = Client(space_id)
            result = client.predict(
                source_image=handle_file(str(image_path)),
                driven_audio=handle_file(str(audio_path)),
                preprocess="crop",
                still_mode=True,
                use_enhancer=False,
                batch_size=2,
                size_of_image=256,
                pose_style=0,
                api_name="/test",
            )
            video_file = result[0] if isinstance(result, (list, tuple)) else result
            if isinstance(video_file, dict) and "video" in video_file:
                video_file = video_file["video"]
            shutil.copy(str(video_file), str(out_mp4))
            return out_mp4
        except Exception as e:
            last_err = e
            continue
    raise RuntimeError(f"Serveurs gratuits d'animation faciale saturés ({last_err}). Utilise une clé D-ID ou réessaie dans 1 min.")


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

    payload = {"source_url": image_url, "script": {"type": "audio", "audio_url": audio_url}, "config": {"fluent": True}}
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
        font = _get_python_font(30, bold=True)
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
# 4. Synthèse Vocale + Sous-Titres Dynamiques (.ASS)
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
    header = """[Script Info]
ScriptType: v4.00+
PlayResX: 1920
PlayResY: 1080

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,DejaVu Sans,40,&H00FFFFFF,&H0000FFFF,&H001E293B,&H990F172A,-1,0,0,0,100,100,0,0,3,14,0,2,280,280,45,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    if not word_timings:
        out_ass.write_text(header, encoding="utf-8")
        return

    chunk_size = 7
    events = []
    for i in range(0, len(word_timings), chunk_size):
        group = word_timings[i : i + chunk_size]
        for active_j, w_info in enumerate(group):
            t_start = w_info["start"]
            t_end = group[active_j + 1]["start"] if active_j + 1 < len(group) else w_info["end"] + 0.15
            if t_end <= t_start:
                t_end = t_start + 0.1

            styled_words = []
            for k, item in enumerate(group):
                word_txt = item["word"]
                if k == active_j:
                    styled_words.append(r"{\c&H0038D9FF&}" + word_txt + r"{\c&H00FFFFFF&}")
                else:
                    styled_words.append(word_txt)

            events.append(f"Dialogue: 0,{_fmt_ass_time(t_start)},{_fmt_ass_time(t_end)},Default,,0,0,0,,{' '.join(styled_words)}")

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


# --------------------------------------------------------------------------
# 5. Moteur Vidéo FFmpeg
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

    if show_subtitles and word_timings:
        ass_path = workdir / f"subs_{slide_idx}.ass"
        generate_dynamic_subtitles_ass(word_timings, ass_path)
        escaped_ass = ass_path.as_posix().replace(":", r"\:")
        filter_chains.append(f"{current_v}ass='{escaped_ass}'[v_sub]")
        current_v = "[v_sub]"

    if presenter_media is not None and presenter_media.exists():
        is_image = presenter_media.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
        if is_image:
            inputs += ["-loop", "1", "-framerate", "25", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        else:
            inputs += ["-stream_loop", "-1", "-t", f"{duration:.3f}", "-i", str(presenter_media)]
        pres_idx = next_input_idx

        if presenter_style == "Buste détouré (façon Synthesia)":
            xy = "W-w-30:H-h" if presenter_pos == "Bas droite" else "30:H-h"
            if not is_image:
                filter_chains.append(f"[{pres_idx}:v]scale=-1:360,format=yuva420p[pres_cut]")
            else:
                filter_chains.append(f"[{pres_idx}:v]scale=-1:420,format=rgba[pres_cut]")
            filter_chains.append(f"{current_v}[pres_cut]overlay={xy}:shortest=1[vout]")
        else:
            margin = 35
            xy = f"W-w-{margin}:H-h-{margin}" if presenter_pos == "Bas droite" else f"{margin}:H-h-{margin}"
            filter_chains.append(
                f"[{pres_idx}:v]scale=270:270:force_original_aspect_ratio=increase,crop=270:270,"
                f"format=yuva420p,geq=lum='p(X,Y)':cb='cb(X,Y)':cr='cr(X,Y)':"
                f"a='if(lte((X-135)*(X-135)+(Y-135)*(Y-135),133*133),255,0)'[pip]"
            )
            filter_chains.append(f"{current_
