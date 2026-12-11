"""
PPT2Video Synthesia Edition - Studio E-Learning Automatisé (version corrigée).
- Scénarisation globale de tout le module par IA Vision (Gemini) + moteur local de secours
- Double moteur d'extraction PPTX : LibreOffice HD ou moteur Python natif
- Présentatrice : photo fixe, buste détouré, animation SadTalker (gratuit) ou D-ID (échec = photo fixe)
- Voix robuste (nouvelles tentatives + voix de secours) et sous-titres toujours synchronisés
- Musique libre de droits avec auto-ducking, barre de progression
"""

import asyncio
import hashlib
import io
import json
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
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from streamlit_drawable_canvas import st_canvas

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
FALLBACK_VOICE_SLIDES = []  # diapos pour lesquelles la voix de secours a servi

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

PRESENTER_STYLES = ["Médaillon rond", "Buste détouré (façon Synthesia)"]
AVATAR_ENGINES = [
    "Photo fixe (rapide, recommandé)",
    "Image fixe détourée uniquement",
    "Animation parlante gratuite (HuggingFace SadTalker)",
    "Animation parlante Pro (API D-ID)",
]


# --------------------------------------------------------------------------
# 1. Extraction des documents (LibreOffice OU Moteur 100 % Python natif)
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


def _humanize_bullet_grammatically(bullet: str, is_first: bool, is_last: bool) -> str:
    """Transforme une puce télégraphique en une phrase française grammaticalement juste et naturelle."""
    b = bullet.strip().rstrip(".")
    if not b:
        return ""

    if any(b.lower().startswith(p) for p in ("il ", "elle ", "nous ", "vous ", "on ", "chaque ", "tout ", "toute ", "les ", "le ", "la ", "l'", "un ", "une ", "des ", "en ", "pour ", "avant ", "après ", "lorsque ", "si ")):
        return b[0].upper() + b[1:] + "."

    first_word = b.split()[0].lower()
    if re.search(r"(er|ir|re|oir)$", first_word) and first_word not in ("danger", "atelier", "chantier", "dossier", "fichier", "papier", "casier", "escalier", "palier", "métier"):
        inf_lower = b[0].lower() + b[1:]
        if is_first:
            return f"La première étape consiste à {inf_lower}."
        if is_last:
            return f"Veillez également à {inf_lower}."
        return f"Il est indispensable de {inf_lower}."

    if ":" in b:
        left_p, right_p = [x.strip() for x in b.split(":", 1)]
        if left_p and right_p:
            r_low = right_p[0].lower() + right_p[1:] if len(right_p) > 1 else right_p.lower()
            return f"Concernant {left_p.lower()}, retenez que cela correspond à {r_low}."

    b_low = b[0].lower() + b[1:] if len(b) > 1 else b.lower()
    if is_first:
        return f"Le premier point clé porte sur {b_low}."
    if is_last:
        return f"Un dernier élément déterminant concerne {b_low}."
    return f"Une attention particulière doit aussi être portée sur {b_low}."


def build_natural_sentences_fallback(structured_lines: list[list[str]], notes: list[str] | None) -> list[str]:
    """Génère un discours varié et grammaticalement correct sans jamais répéter le même début de phrase."""
    total = len(structured_lines)
    scripts = []

    slide_openers = [
        lambda t: f"Penchons-nous sur un aspect fondamental : {t}.",
        lambda t: f"Regardons maintenant ce qu'il faut maîtriser autour de {t.lower()}.",
        lambda t: f"{t} constitue une étape déterminante sur le terrain.",
        lambda t: f"Pourquoi {t.lower()} est-il si important dans notre quotidien ?",
        lambda t: f"Faisons un zoom précis sur {t.lower()}.",
        lambda t: f"Voici les règles essentielles relatives à {t.lower()}.",
    ]

    for i, lines in enumerate(structured_lines):
        if notes and i < len(notes) and notes[i].strip():
            scripts.append(notes[i].strip())
            continue

        clean_lines = [re.sub(r"^[•\-\*▪►✓✔]+\s*", "", ln).strip() for ln in lines if ln.strip()]
        if not clean_lines:
            scripts.append("Prenons un instant pour observer le schéma affiché à l'écran et en comprendre la logique.")
            continue

        title = clean_lines[0].rstrip(".:")
        points = [p for p in clean_lines[1:] if len(p) > 2]

        if i == 0:
            intro = f"Bienvenue dans ce module consacré à {title.lower()}. Découvrons ensemble les points essentiels à appliquer."
        elif i == total - 1:
            intro = f"Pour clôturer cette séquence sur {title.lower()}, gardons en tête les réflexes clés à adopter immédiatement."
        else:
            opener_fn = slide_openers[i % len(slide_openers)]
            intro = opener_fn(title)

        if not points:
            scripts.append(intro)
            continue

        sentences = [intro]
        for idx, pt in enumerate(points):
            sent = _humanize_bullet_grammatically(pt, is_first=(idx == 0), is_last=(idx == len(points) - 1 and len(points) > 1))
            if sent:
                sentences.append(sent)

        scripts.append(" ".join(sentences))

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
# 2. Scénarisation Globale par IA Vision (Tout le module en cohérence)
# --------------------------------------------------------------------------
def generate_pedagogical_scripts_with_vision(
    images: list[Path],
    structured_lines: list[list[str]],
    notes: list[str] | None,
    gemini_api_key: str,
    training_context: str,
    gemini_model: str = "gemini-flash-latest",
) -> list[str]:
    """Envoie TOUTES les diapositives ensemble à Gemini Vision pour rédiger un scénario cohérent, varié et percutant."""
    from google import genai  # import tardif : l'appli démarre même si le paquet est absent
    from google.genai import types as genai_types

    client = genai.Client(api_key=gemini_api_key.strip())
    total = len(images)

    contents = []
    slide_meta = []
    for i, img_path in enumerate(images):
        pil_img = Image.open(img_path).convert("RGB")
        pil_img.thumbnail((1024, 1024))  # images allégées : plus rapide et dans les quotas gratuits
        contents.append(f"--- DIAPOSITIVE {i + 1} sur {total} ---")
        contents.append(pil_img)
        note_hint = notes[i] if (notes and i < len(notes) and notes[i]) else ""
        raw_txt = " | ".join(structured_lines[i]) if i < len(structured_lines) else ""
        slide_meta.append(f"Slide {i + 1}: texte='{raw_txt}' | notes='{note_hint}'")

    master_prompt = f"""Tu es un concepteur pédagogique et présentateur e-learning de très haut niveau (niveau Synthesia / MasterClass / formation industrielle exigeante).
Tu viens de recevoir l'intégralité des {total} diapositives de la formation.

Contexte de la formation : {training_context or "Formation professionnelle en entreprise"}
Métadonnées extraites :
{chr(10).join(slide_meta)}

TA MISSION :
Rédige le script oral complet de la présentatrice pour chacune des {total} diapositives, comme un vrai cours captivant, fluide et incarné.

EXIGENCES DE QUALITÉ ABSOLUES :
1. **ZÉRO RÉPÉTITION D'ACCROCHE** : Deux diapositives ne doivent JAMAIS commencer par la même structure de phrase. Varie tes entrées en matière : question directe au spectateur, mise en situation concrète sur le terrain, constat marquant, enchaînement logique avec la diapo précédente, interpellation sur un détail visuel.
2. **EXPLOITATION VISUELLE APPROFONDIE** : Regarde chaque image, schéma, photo, pictogramme, icône, couleur ou tableau. Commente explicitement ce que l'apprenant voit à l'écran (ex: "Regardez la zone encadrée sur ce schéma...", "Comme l'illustre cette photo terrain...", "Ce comparatif met en évidence..."). Ne te limite jamais au texte écrit.
3. **FRANÇAIS NATUREL, PROFESSIONNEL ET ORAL** : Rédige des phrases complètes, élégantes, rythmées, sans jargon robotique, sans lire les puces mot à mot. Adresse-toi directement à l'apprenant ("vous").
4. **PRÊT POUR LA SYNTHÈSE VOCALE** : Aucun symbole markdown (*, #, -), aucune didascalie entre parenthèses, pas de "Diapositive 1". Uniquement les mots prononcés.
5. **FIDÉLITÉ** : N'invente aucune règle, aucun chiffre et aucune consigne de sécurité absents des diapositives.
6. **FORMAT DE SORTIE STRICT** : Réponds uniquement avec un objet JSON valide de la forme :
{{"scripts": ["texte diapo 1", "texte diapo 2", ...]}} avec exactement {total} éléments."""

    contents.append(master_prompt)

    response = client.models.generate_content(
        model=gemini_model or "gemini-flash-latest",
        contents=contents,
        config=genai_types.GenerateContentConfig(response_mime_type="application/json"),
    )
    raw_out = (response.text or "").strip()
    raw_out = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_out, flags=re.MULTILINE).strip()

    parsed = json.loads(raw_out)
    scripts_list = parsed.get("scripts", []) if isinstance(parsed, dict) else parsed

    final_scripts = []
    fallback = build_natural_sentences_fallback(structured_lines, notes)
    for i in range(total):
        if i < len(scripts_list) and str(scripts_list[i]).strip():
            final_scripts.append(str(scripts_list[i]).strip())
        else:
            final_scripts.append(fallback[i])
    return final_scripts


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
# 3. Moteur Graphique & Animation de la Présentatrice
# --------------------------------------------------------------------------
def prepare_presenter_cutout(image_path: Path, out_png: Path) -> Path:
    from rembg import remove as remove_bg  # import tardif (modèle téléchargé au premier usage)

    out_png.write_bytes(remove_bg(image_path.read_bytes()))
    return out_png


def generate_talking_avatar_free_hf(image_path: Path, audio_path: Path, out_mp4: Path) -> Path:
    from gradio_client import Client, handle_file  # import tardif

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
    raise RuntimeError(f"Serveurs gratuits d'animation faciale saturés ({last_err}).")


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

    for _ in range(150):  # 5 minutes maximum
        status_res = requests.get(f"https://api.d-id.com/talks/{talk_id}", headers=headers, timeout=30).json()
        if status_res.get("status") == "done":
            out_mp4.write_bytes(requests.get(status_res["result_url"], timeout=60).content)
            return out_mp4
        elif status_res.get("status") == "error":
            raise RuntimeError(f"Erreur D-ID : {status_res}")
        time.sleep(2)
    raise RuntimeError("D-ID : délai dépassé.")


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
# 4. Synthèse vocale robuste + minutage des mots + sous-titres dynamiques (.ASS)
# --------------------------------------------------------------------------
def _split_sentences(text: str) -> list[str]:
    return [p.strip() for p in re.split(r"(?<=[.!?…;])\s+|\n+", text.strip()) if p.strip()]


def _chunk_text(text: str, limit: int = 400) -> list[str]:
    """Morceaux courts : le service de voix coupe la connexion sur les longs textes."""
    chunks, cur = [], ""
    for s in _split_sentences(text):
        if cur and len(cur) + len(s) + 1 > limit:
            chunks.append(cur)
            cur = s
        else:
            cur = f"{cur} {s}".strip()
    if cur:
        chunks.append(cur)
    return chunks or [text]


async def _tts_once(text: str, voice: str, rate: str, out_path: Path, boundary):
    try:
        comm = edge_tts.Communicate(text, voice, rate=rate, **({"boundary": boundary} if boundary else {}))
    except TypeError:
        comm = edge_tts.Communicate(text, voice, rate=rate)
    events, got_audio = [], False
    with open(out_path, "wb") as f:
        async for ch in comm.stream():
            if ch["type"] == "audio":
                got_audio = True
                f.write(ch["data"])
            elif ch["type"] == "WordBoundary":
                events.append((ch["offset"] / 1e7, ch.get("duration", 0) / 1e7, ch.get("text", ""), "W"))
            elif ch["type"] == "SentenceBoundary":
                events.append((ch["offset"] / 1e7, ch.get("duration", 0) / 1e7, ch.get("text", ""), "S"))
    if not got_audio:
        raise RuntimeError("Aucun son reçu")
    return events


def build_word_timings(text: str, events: list, audio_dur: float) -> list[dict]:
    """Minutage mot à mot : réel si le service le fournit, sinon réparti proportionnellement (jamais vide)."""
    words_ev = [e for e in events if e[3] == "W" and e[2].strip()]
    if words_ev:
        return [{"word": t, "start": s, "end": s + d} for s, d, t, _ in words_ev]
    sent_ev = [e for e in events if e[3] == "S" and e[2].strip()]
    spans = []
    if sent_ev:
        for k, (s, d, t, _) in enumerate(sent_ev):
            end = s + d if d > 0 else (sent_ev[k + 1][0] if k + 1 < len(sent_ev) else audio_dur)
            spans.append((s, end, t))
    else:
        spans = [(0.0, audio_dur, text)]
    out = []
    for s, e, t in spans:
        ws = t.split()
        if not ws:
            continue
        tot = sum(len(w) + 1 for w in ws)
        pos = s
        for w in ws:
            dl = (e - s) * (len(w) + 1) / tot
            out.append({"word": w, "start": pos, "end": pos + dl})
            pos += dl
    return out


def synthesize_with_timings(text: str, voice: str, speed_pct: int, out_path: Path, slide_no: int = 0) -> list[dict]:
    rate = f"{speed_pct:+d}%"
    parts, events, offset, used_fallback = [], [], 0.0, False
    for n, chunk in enumerate(_chunk_text(text)):
        part = out_path.with_name(f"{out_path.stem}_p{n}.mp3")
        ev, err = None, None
        for attempt in range(4):  # 1er essai mot à mot, les suivants en mode simple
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
                ev, used_fallback = [], True
            except Exception as e2:
                raise RuntimeError(
                    "La voix n'a pas pu être générée (service Microsoft puis service de secours). "
                    f"Réessaie dans quelques minutes. Détail : {err} / {e2}"
                )
        events += [(offset + t, d, tx, k) for t, d, tx, k in ev]
        offset += get_duration(part)
        parts.append(part)
    with open(out_path, "wb") as f:
        for p in parts:
            f.write(p.read_bytes())
    if used_fallback:
        FALLBACK_VOICE_SLIDES.append(slide_no)
    return build_word_timings(text, events, get_duration(out_path))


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
                word_txt = item["word"].replace("{", "(").replace("}", ")")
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

    post_inputs = ["-i", str(temp_concat)]
    if show_progress_bar:
        # barre qui avance avec le temps (le filtre drawbox ne connaît pas la variable de temps)
        v_filter = (
            "color=c=0x2563EB:s=1920x8:r=25[pbar];"
            f"[0:v][pbar]overlay=x='-w+w*t/{total_dur:.3f}':y=1072:shortest=1[v_final]"
        )
    else:
        v_filter = "[0:v]null[v_final]"

    if music_path is not None and music_path.exists():
        post_inputs += ["-stream_loop", "-1", "-i", str(music_path)]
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
    avatar_engine: str,
    did_api_key: str,
    music_path: Path | None,
    music_vol: float,
    show_subtitles: bool,
    show_progress_bar: bool,
    progress,
):
    """Retourne (chemin de la vidéo, liste d'avertissements)."""
    FALLBACK_VOICE_SLIDES.clear()
    warnings_out = []
    segments, durations = [], []
    total = len(images)

    active_presenter = presenter_path
    is_presenter_img = (
        presenter_path is not None
        and presenter_path.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp")
    )

    if is_presenter_img and presenter_style == "Buste détouré (façon Synthesia)" and avatar_engine == "Image fixe détourée uniquement":
        progress.progress(0.05, text="Détourage studio de la présentatrice…")
        try:
            active_presenter = prepare_presenter_cutout(presenter_path, workdir / "presenter_cutout.png")
        except Exception as e:
            warnings_out.append(f"Détourage impossible ({type(e).__name__}) : photo d'origine utilisée.")
            active_presenter = presenter_path

    avatar_ok = True  # après un premier échec d'animation, on n'insiste pas sur les diapos suivantes
    for i, (img, cfg) in enumerate(zip(images, slide_configs)):
        progress.progress(0.10 + (i / total) * 0.75, text=f"Production diapo {i + 1}/{total}…")
        seg = workdir / f"seg_{i + 1:03d}.mp4"
        text = (cfg["script"] or "").strip()

        audio, word_timings, slide_presenter = None, [], None
        if text:
            audio = workdir / f"voice_{i + 1:03d}.mp3"
            word_timings = synthesize_with_timings(text, voice, speed_pct, audio, i + 1)

        if active_presenter is not None:
            slide_presenter = active_presenter
            wants_anim = is_presenter_img and audio is not None and (
                avatar_engine == "Animation parlante gratuite (HuggingFace SadTalker)"
                or (avatar_engine == "Animation parlante Pro (API D-ID)" and did_api_key.strip())
            )
            if wants_anim and avatar_ok:
                progress.progress(0.10 + (i / total) * 0.75, text=f"Animation de la présentatrice — diapo {i + 1}/{total}…")
                avatar_mp4 = workdir / f"avatar_{i + 1:03d}.mp4"
                try:
                    if avatar_engine.startswith("Animation parlante gratuite"):
                        slide_presenter = generate_talking_avatar_free_hf(active_presenter, audio, avatar_mp4)
                    else:
                        slide_presenter = generate_talking_avatar_did(active_presenter, audio, did_api_key, avatar_mp4)
                except Exception as e:
                    avatar_ok = False
                    slide_presenter = active_presenter
                    warnings_out.append(
                        f"Animation parlante indisponible dès la diapo {i + 1} ({str(e)[:120]}) : photo fixe utilisée."
                    )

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
    if FALLBACK_VOICE_SLIDES:
        warnings_out.append(
            "Voix de secours (Google) utilisée sur les diapos : " + ", ".join(map(str, sorted(set(FALLBACK_VOICE_SLIDES))))
            + ". Relance plus tard pour retrouver la voix choisie."
        )
    progress.progress(1.0, text="Terminé !")
    return final, warnings_out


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
# 6. Interface Streamlit
# --------------------------------------------------------------------------
st.set_page_config(page_title="PPT → Vidéo Synthesia Studio", page_icon="🎬", layout="wide")
st.title("🎬 Studio E-Learning — Rendu type Synthesia")

secret_gemini_key = ""
try:
    secret_gemini_key = st.secrets.get("GEMINI_API_KEY", "")
except Exception:
    secret_gemini_key = os.environ.get("GEMINI_API_KEY", "")

with st.sidebar:
    st.header("1. Rédaction IA des scripts (Vision)")
    gemini_api_key = st.text_input(
        "Clé API Google Gemini (gratuit sur aistudio.google.com)",
        value=secret_gemini_key,
        type="password",
        help="Scénarise l'ensemble du module en analysant les visuels de toutes les diapositives. "
             "Les diapositives sont alors envoyées à Google.",
    )
    gemini_model = st.text_input("Modèle Gemini", value="gemini-flash-latest")
    training_context = st.text_input(
        "Thème / public de la formation",
        placeholder="Ex: Accueil sécurité chantier - règles EPI et consignation",
    )

    st.divider()
    st.header("2. Voix & Habillage")
    voice_label = st.selectbox("Voix off", list(VOICES.keys()))
    speed = st.slider("Vitesse de la voix (%)", -30, 30, 0, step=5)
    pause = st.slider("Pause fin de diapo (s)", 0.0, 3.0, 0.8, step=0.1)
    silent_duration = st.slider("Durée diapo muette (s)", 1.0, 10.0, 3.0, step=0.5)
    show_subtitles = st.checkbox("Sous-titres dynamiques (mot à mot)", value=True)
    show_progress_bar = st.checkbox("Barre de progression en bas", value=True)

    st.divider()
    st.header("3. Banque de Musique")
    selected_music = st.selectbox("Ambiance musicale intégrée", list(ROYALTY_FREE_MUSIC_BANK.keys()), index=0,
                                  help="Vérifie la licence des morceaux avant toute diffusion officielle.")
    custom_music_file = st.file_uploader("Ou importe ton propre MP3", type=["mp3", "wav", "m4a"])
    music_vol = st.slider("Volume musique (auto-ducking actif)", 0.05, 0.50, 0.20, step=0.02)

    st.divider()
    st.header("4. Présentatrice")
    presenter_file = st.file_uploader(
        "Photo portrait (JPG/PNG) ou vidéo déjà animée",
        type=["png", "jpg", "jpeg", "webp", "mp4", "mov", "webm"],
    )
    presenter_style = st.selectbox("Style d'affichage", PRESENTER_STYLES, index=0,
                                   help="« Buste détouré » nécessite le mode « Image fixe détourée uniquement ».")
    presenter_pos = st.selectbox("Position", ["Bas droite", "Bas gauche"])
    avatar_engine = st.selectbox("Mode d'animation de la photo", AVATAR_ENGINES, index=0)
    did_api_key = ""
    if avatar_engine == "Animation parlante Pro (API D-ID)":
        did_api_key = st.text_input("Clé API D-ID", type="password")
    if avatar_engine == "Animation parlante gratuite (HuggingFace SadTalker)":
        st.caption("⚠️ Serveurs gratuits : plusieurs minutes par diapo, parfois indisponibles. "
                   "En cas d'échec, la photo fixe est utilisée automatiquement.")

    st.divider()
    st.header("5. Réglages par défaut")
    default_effect_label = st.selectbox("Caméra par défaut", list(CAMERA_EFFECTS.keys()), index=0,
                                        help="Les mouvements de caméra décalent les mises en avant : garde « Statique ».")
    default_trans_label = st.selectbox("Transition par défaut", list(TRANSITIONS.keys()), index=0)
    default_trans_dur = st.slider("Durée transition (s)", 0.2, 2.0, 0.6, step=0.1)

uploaded = st.file_uploader("Charge ton PowerPoint (.pptx) ou ton PDF", type=["pptx", "pptm", "pdf"])

if uploaded:
    file_id = hashlib.md5(uploaded.getvalue()).hexdigest()
    if st.session_state.get("file_id") != file_id:
        for k in ("file_id", "workdir", "images", "video", "structured_lines", "notes", "engine_used", "ai_analyzed"):
            st.session_state.pop(k, None)
        with st.spinner("Extraction des diapositives…"):
            try:
                workdir, images, fallback_scripts, structured_lines, notes, engine_used = prepare_document(uploaded)
            except Exception as e:
                st.error(str(e))
                st.stop()

        initial_scripts = fallback_scripts
        ai_done = False

        if gemini_api_key.strip():
            with st.spinner("Scénarisation complète du module par analyse visuelle (IA)…"):
                try:
                    initial_scripts = generate_pedagogical_scripts_with_vision(
                        images, structured_lines, notes, gemini_api_key, training_context, gemini_model
                    )
                    ai_done = True
                except Exception as e:
                    st.warning(f"Scénarisation IA indisponible ({e}) — reformulation locale appliquée.")

        st.session_state.update(
            file_id=file_id, workdir=workdir, images=images,
            structured_lines=structured_lines, notes=notes,
            engine_used=engine_used, ai_analyzed=ai_done,
        )
        for i, s in enumerate(initial_scripts):
            st.session_state[f"script_{file_id}_{i}"] = s
            st.session_state[f"actions_{file_id}_{i}"] = []

    images = st.session_state["images"]
    workdir = st.session_state["workdir"]

    if st.session_state.get("ai_analyzed"):
        st.success(
            f"✅ **{len(images)} diapositives** extraites ({st.session_state.get('engine_used')}) — "
            "Scénario global rédigé par **analyse visuelle complète**."
        )
    else:
        st.warning(
            "⚠️ **Mode local actif** : pour une rédaction de niveau studio qui analyse réellement les **images et schémas** de tes slides, "
            "renseigne ta clé gratuite **Google Gemini** dans le panneau gauche (étape 1) puis clique sur le bouton ci-dessous."
        )

    col_ai_btn, col_ai_info = st.columns([1.6, 2.4])
    if col_ai_btn.button("✨ Scénariser tout le module par analyse visuelle (IA)", type="secondary", use_container_width=True):
        if not gemini_api_key.strip():
            st.warning("Renseigne d'abord ta clé API Google Gemini dans le menu de gauche (étape 1).")
        else:
            with st.spinner("Analyse visuelle de l'ensemble du diaporama et écriture du scénario…"):
                try:
                    smart_scripts = generate_pedagogical_scripts_with_vision(
                        images,
                        st.session_state["structured_lines"],
                        st.session_state["notes"],
                        gemini_api_key,
                        training_context,
                        gemini_model,
                    )
                    for i, sc in enumerate(smart_scripts):
                        st.session_state[f"script_{file_id}_{i}"] = sc
                    st.session_state["ai_analyzed"] = True
                    st.rerun()
                except Exception as e:
                    st.error(f"Erreur lors de l'analyse visuelle : {e}")
    col_ai_info.caption(
        "Analyse l'ensemble du support d'un seul tenant pour varier les accroches, commenter les visuels et créer un vrai fil conducteur."
    )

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
                    height=120,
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
        try:
            music_path = get_music_file(selected_music, custom_music_file, workdir)
        except Exception as e:
            st.warning(f"Musique indisponible ({type(e).__name__}) : vidéo générée sans musique.")

        progress = st.progress(0.0, text="Initialisation…")
        try:
            final, gen_warnings = generate_video(
                workdir, images, slide_configs, VOICES[voice_label], speed, pause,
                silent_duration, presenter_path, presenter_style, presenter_pos,
                avatar_engine, did_api_key, music_path, music_vol, show_subtitles,
                show_progress_bar, progress,
            )
            st.session_state["video"] = final.read_bytes()
            for w in gen_warnings:
                st.warning(w)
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
