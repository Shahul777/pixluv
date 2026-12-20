"""Basa - Web-based Pre-Printing Workflow"""

import io
import os
import uuid
import shutil
import logging
import tempfile
from pathlib import Path


from flask import Flask, render_template, request, send_file, jsonify
from werkzeug.utils import secure_filename

from PIL import Image, ExifTags, ImageCms,ImageFile, ImageOps,ImageEnhance, ImageFilter, ImageStat
ImageFile.LOAD_TRUNCATED_IMAGES = True
from reportlab.lib.units import inch
from reportlab.lib.colors import CMYKColor
from reportlab.pdfgen import canvas
from PIL import ImageEnhance
from PIL import ImageFilter
from PIL import ImageStat
from natsort import natsorted
from concurrent.futures import ThreadPoolExecutor
try:
    import pillow_heif
    pillow_heif.register_heif_opener()
    HEIC_SUPPORTED = True
except ImportError:
    HEIC_SUPPORTED = False

try:
    import rawpy

    DNG_SUPPORTED = True
except ImportError:
    DNG_SUPPORTED = False

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-8s %(message)s")
log = logging.getLogger("basa-web")
def _install_fast_a85() -> None:
    """ReportLab ASCII85-encodes every image with a pure-Python loop when its
    optional C extension is missing.  That loop dominates PDF time and holds
    the GIL (stalling the web server).  Swap in a numpy encoder that produces
    exactly the same text; any problem falls back to ReportLab's own."""
    try:
        import base64
        import numpy as np
        from reportlab.lib import rl_accel
        from reportlab.pdfbase import pdfdoc, pdfutils
        from reportlab.pdfgen import pdfimages
    except Exception:
        return

    original = rl_accel.asciiBase85Encode
    if getattr(original, "__module__", "") != "reportlab.lib.rl_accel":
        return  # C accelerator already active

    def fast_a85(data):
        if not isinstance(data, (bytes, bytearray)):
            return original(data)
        try:
            n_whole = len(data) // 4
            words = np.frombuffer(data, dtype=">u4", count=n_whole).astype(np.uint32)
            digits = np.empty((n_whole, 5), dtype=np.uint8)
            rem = words.copy()
            for col in range(4, -1, -1):
                digits[:, col] = rem % 85 + 33
                rem //= 85
            zero = words == 0
            digits[zero, 0] = ord("z")
            keep = np.ones((n_whole, 5), dtype=bool)
            keep[zero, 1:] = False
            tail = bytes(data[n_whole * 4:])
            tail_enc = base64.a85encode(tail) if tail else b""
            return (digits[keep].tobytes() + tail_enc).decode("latin-1") + "~>"
        except Exception:
            return original(data)

    sample = bytes(range(256)) * 3 + b"\0\0\0\0\0\0\0\xff\xff\x01"
    if fast_a85(sample) != original(sample):
        log.warning("Fast ASCII85 self-check failed; using ReportLab default")
        return
    for mod in (rl_accel, pdfdoc, pdfutils, pdfimages):
        if getattr(mod, "asciiBase85Encode", None) is original:
            mod.asciiBase85Encode = fast_a85


_install_fast_a85()


def lower_thread_priority() -> None:
    """Thread-pool initializer: run background work below normal priority so
    the preview / web server threads always get the CPU first (Windows)."""
    if os.name != "nt":
        return
    try:
        import ctypes
        k32 = ctypes.windll.kernel32
        k32.SetThreadPriority(k32.GetCurrentThread(), -1)  # BELOW_NORMAL
    except Exception:
        pass


# Shared pool for per-photo processing inside a PDF
_IMG_WORKERS = min(8, max(2, (os.cpu_count() or 4) - 1))
_img_executor = ThreadPoolExecutor(max_workers=_IMG_WORKERS,
                                   thread_name_prefix="img-proc",
                                   initializer=lower_thread_priority)

_preview_img_executor = ThreadPoolExecutor(max_workers=_IMG_WORKERS,
                                           thread_name_prefix="pv-img")


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 600 * 1024 * 1024

SUPPORTED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}
if HEIC_SUPPORTED:
    SUPPORTED_EXTENSIONS |= {".heic", ".heif"}

if DNG_SUPPORTED:
    SUPPORTED_EXTENSIONS |= {".dng"}
PAGE_W = 13.0
PAGE_H = 19.0

CUT_MARK_LEN = 0.25
INNER_CUT_MARK_LEN = 0.10
CUT_MARK_THICKNESS = 0.75
CUT_MARK_COLOR = CMYKColor(0, 0, 0, 1.0)
INNER_CUT_MARK_THICKNESS = 0.4
INNER_CUT_MARK_COLOR = CMYKColor(0,0,0,0.60)
LABEL_COLOR = CMYKColor(0, 0, 0, 1.0)
LABEL_FONT = "Helvetica"
LABEL_SIZE = 14

JPEG_QUALITY = 100

LAYOUTS = {
    "4x3_polaroid_18": {
        "label": "4x3 Polaroid (18 per sheet)",
        "cols": 3, "rows": 6, "max_images": 18,
        "cell_w": 4.0, "cell_h": 3.0,
        "grid_left": 0.5, "grid_bottom": 0.5,
        "photo_w": 3.0, "photo_h": 2.5,
        "offset_x": 0.75, "offset_y": 0.25,
        "frame_w_px": 750, "frame_h_px": 900,
        "rotate": True, "label_y": 0.25,
    },
    "3x2_polaroid_36": {
        "label": "3x2 Polaroid (36 per sheet)",
        "cols": 4, "rows": 9, "max_images": 36,
        "cell_w": 3.0, "cell_h": 2.0,
        "grid_left": 0.5, "grid_bottom": 0.5,
        "photo_w": 2.25, "photo_h": 1.7,
        "offset_x": 0.57, "offset_y": 0.15,
        "frame_w_px": 510, "frame_h_px": 675,
        "rotate": True, "label_y": 0.08,
    },
    "3x3_square_24": {
        "label": "3x3 Square (24 per sheet)",
        "cols": 4, "rows": 6, "max_images": 24,
        "cell_w": 3.0, "cell_h": 3.0,
        "grid_left": 0.5, "grid_bottom": 0.5,
        "photo_w": 2.6, "photo_h": 2.6,
        "offset_x": 0.2, "offset_y": 0.2,
        "frame_w_px": 780, "frame_h_px": 780,
        "rotate": False, "label_y": 0.08,
    },
    "4x6_frame_9": {
        "label": "4x6 Frame (9 per sheet)",
        "cols": 3, "rows": 3, "max_images": 9,
        "cell_w": 4.0, "cell_h": 6.0,
        "grid_left": 0.5, "grid_bottom": 0.5,
        "photo_w": 3.7, "photo_h": 5.7,
        "offset_x": 0.15, "offset_y": 0.15,
        "frame_w_px": 1110, "frame_h_px": 1710,
        "rotate": False, "label_y": 0.25,
    },
#     "magnet_18": {
#     "label": "3.75x2.75 Magnet (18 per sheet)",
#     "cols": 3, "rows": 6, "max_images": 18,
#     "cell_w": 3.75, "cell_h": 2.75,
#     "grid_left": 0.875, "grid_bottom": 1.25,
#     "photo_w": 2.92, "photo_h": 2.47,
#     "offset_x": 0.69, "offset_y": 0.14,
#     "frame_w_px": 741, "frame_h_px": 873,
#     "rotate": True, "label_y": 0.25,
# },
 "magnet_18": {
    "label": "3.75x2.75 Magnet (18 per sheet)",
    "cols": 3, "rows": 6, "max_images": 18,
    "cell_w": 4.2, "cell_h": 3.0,
    "grid_left": 0.2, "grid_bottom": 0.5,
    "photo_w": 3.55, "photo_h": 2.69,
    "offset_x": 0.50, "offset_y": 0.15,
    "frame_w_px": 807, "frame_h_px": 1065,
    "rotate": True, "label_y": 0.25,
},
"4x4_square_12": {
    "label": "4x4 Square (12 per sheet)",
    "cols": 3, "rows": 4, "max_images": 12,
    "cell_w": 4.0, "cell_h": 4.0,
    "grid_left": 0.5, "grid_bottom": 1.5,
    "photo_w": 3.46, "photo_h": 3.46,
    "offset_x": 0.27, "offset_y": 0.27,
    "frame_w_px": 1038, "frame_h_px": 1038,
    "rotate": False, "label_y": 0.25,
},

"5x7_frame_4": {
    "label": "5x7 Frame (4 per sheet)",
    "cols": 2, "rows": 2, "max_images": 4,
    "cell_w": 5.0, "cell_h": 7.0,
    "grid_left": 1.5, "grid_bottom": 2.5,
    "photo_w": 4.64, "photo_h": 6.64,
    "offset_x": 0.18, "offset_y": 0.18,
    "frame_w_px": 1392, "frame_h_px": 1992,
    "rotate": False, "label_y": 0.25,
},
"poster_4x6": {
        "label": "4x6 Poster (1 per page, full bleed)",
        "cols": 1, "rows": 1, "max_images": 100,
        "cell_w": 4.0, "cell_h": 6.0,
        "grid_left": 0, "grid_bottom": 0,
        "photo_w": 4.0, "photo_h": 6.0,
        "offset_x": 0, "offset_y": 0,
        "frame_w_px": 1200, "frame_h_px": 1800,
        "rotate": False, "label_y": 0,
        "is_poster": True,
    },
}

def _apply_exif_orientation(img: Image.Image) -> Image.Image:
    try:
        exif = img.getexif()
        orientation_tag = None
        for tag, name in ExifTags.TAGS.items():
            if name == "Orientation":
                orientation_tag = tag
                break
        
        if orientation_tag and orientation_tag in exif:
            orientation = exif[orientation_tag]
            rotations = {3: 180, 6: 270, 8: 90}
            if orientation in rotations:
                img = img.rotate(rotations[orientation], expand=True)
            elif orientation in (2, 4, 5, 7):
                img = img.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
                if orientation == 4:
                    img = img.rotate(180, expand=True)
                elif orientation == 5:
                    img = img.rotate(270, expand=True)
                elif orientation == 7:
                    img = img.rotate(90, expand=True)
    except Exception:
        pass
    return img

import threading

_CMYK_PROFILE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ISOcoated_v2_eci.icc")
_CMS_LOCK = threading.Lock()
_CMS_CACHE: dict = {}


def _get_cms_resources() -> dict:
    """Thread-safe lazy cache of ICC profiles and compiled LittleCMS transforms."""
    if _CMS_CACHE.get("ready"):
        return _CMS_CACHE
    with _CMS_LOCK:
        if _CMS_CACHE.get("ready"):
            return _CMS_CACHE
        p_srgb = ImageCms.createProfile("sRGB")
        p_lab = ImageCms.createProfile("LAB")
        bpc = ImageCms.Flags.BLACKPOINTCOMPENSATION
        res: dict = {
            "ready": True,
            "srgb_profile": p_srgb,
            "srgb_bytes": ImageCms.ImageCmsProfile(p_srgb).tobytes(),
            "lab_profile": p_lab,
            "t_srgb_lab": ImageCms.buildTransform(p_srgb, p_lab, "RGB", "LAB", renderingIntent=1, flags=bpc),
            "t_lab_srgb": ImageCms.buildTransform(p_lab, p_srgb, "LAB", "RGB", renderingIntent=1, flags=bpc),
            "cmyk_profile": None,
            "t_srgb_cmyk": None,
            "t_cmyk_srgb": None,
        }
        if os.path.exists(_CMYK_PROFILE_PATH):
            try:
                p_cmyk = ImageCms.getOpenProfile(_CMYK_PROFILE_PATH)
                res["cmyk_profile"] = p_cmyk
                res["t_srgb_cmyk"] = ImageCms.buildTransform(p_srgb, p_cmyk, "RGB", "CMYK", renderingIntent=1, flags=bpc)
                res["t_cmyk_srgb"] = ImageCms.buildTransform(p_cmyk, p_srgb, "CMYK", "RGB", renderingIntent=1, flags=bpc)
            except Exception as exc:
                log.warning("Could not prebuild CMYK ICC transforms: %s", exc)
        _CMS_CACHE.update(res)
        return _CMS_CACHE


def _normalize_to_srgb(img: Image.Image) -> Image.Image:
    """Convert any customer upload (Display P3, AdobeRGB, CMYK, RGBA, Gray) cleanly into sRGB
    using its embedded ICC profile BEFORE resize/crop/rotate/flatten strip or alter metadata."""
    cms = _get_cms_resources()
    srgb_prof = cms["srgb_profile"]
    srgb_bytes = cms["srgb_bytes"]
    bpc = ImageCms.Flags.BLACKPOINTCOMPENSATION
    embedded_icc = img.info.get("icc_profile")

    try:
        # 1. Pre-converted CMYK customer image -> convert via its ICC (or ISOcoated) to sRGB
        if img.mode == "CMYK":
            if embedded_icc:
                src_prof = ImageCms.ImageCmsProfile(io.BytesIO(embedded_icc))
                out = ImageCms.profileToProfile(img, src_prof, srgb_prof, renderingIntent=1, outputMode="RGB", flags=bpc)
            elif cms["t_cmyk_srgb"] is not None:
                out = ImageCms.applyTransform(img, cms["t_cmyk_srgb"])
            else:
                out = img.convert("RGB")
            out.info["icc_profile"] = srgb_bytes
            return out

        # 2. Images with transparency -> preserve wide-gamut RGB color before white matte composite
        has_alpha = img.mode in ("RGBA", "LA", "PA") or (img.mode == "P" and "transparency" in img.info)
        if has_alpha:
            rgba = img.convert("RGBA") if img.mode != "RGBA" else img
            r, g, b, alpha = rgba.split()
            rgb = Image.merge("RGB", (r, g, b))
            if embedded_icc and embedded_icc != srgb_bytes:
                try:
                    src_prof = ImageCms.ImageCmsProfile(io.BytesIO(embedded_icc))
                    rgb = ImageCms.profileToProfile(rgb, src_prof, srgb_prof, renderingIntent=1, outputMode="RGB", flags=bpc)
                except Exception:
                    pass
            white = Image.new("RGB", rgb.size, (255, 255, 255))
            white.paste(rgb, mask=alpha)
            white.info["icc_profile"] = srgb_bytes
            return white

        # 3. Palette / Grayscale / 16-bit modes
        if img.mode != "RGB":
            if embedded_icc:
                try:
                    src_prof = ImageCms.ImageCmsProfile(io.BytesIO(embedded_icc))
                    out = ImageCms.profileToProfile(img, src_prof, srgb_prof, renderingIntent=1, outputMode="RGB", flags=bpc)
                    out.info["icc_profile"] = srgb_bytes
                    return out
                except Exception:
                    pass
            out = img.convert("RGB")
            out.info["icc_profile"] = srgb_bytes
            return out

        # 4. RGB with non-sRGB embedded ICC profile (e.g., iPhone Display P3, Adobe RGB)
        if embedded_icc and embedded_icc != srgb_bytes:
            try:
                src_prof = ImageCms.ImageCmsProfile(io.BytesIO(embedded_icc))
                desc = (ImageCms.getProfileDescription(src_prof) or "").lower()
                if "srgb" not in desc:
                    out = ImageCms.profileToProfile(img, src_prof, srgb_prof, renderingIntent=1, outputMode="RGB", flags=bpc)
                    out.info["icc_profile"] = srgb_bytes
                    return out
            except Exception as exc:
                log.debug("Source ICC -> sRGB conversion skipped: %s", exc)

        img.info["icc_profile"] = srgb_bytes
        return img
    except Exception as exc:
        log.warning("Color normalization fallback for mode %s: %s", img.mode, exc)
        out = img.convert("RGB") if img.mode != "RGB" else img.copy()
        out.info["icc_profile"] = srgb_bytes
        return out


def _flatten_alpha(img: Image.Image) -> Image.Image:
    icc = img.info.get("icc_profile")
    if img.mode in ("RGBA", "LA", "PA"):
        background = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "RGBA":
            background.paste(img, mask=img.split()[3])
        else:
            background.paste(img.convert("RGBA"), mask=img.convert("RGBA").split()[3])
        if icc:
            background.info["icc_profile"] = icc
        return background
    return img
def _fill_frame(img: Image.Image, frame_w: int, frame_h: int,
                offset_x: float = 0.5, offset_y: float = 0.5,
                zoom: float = 1.0) -> Image.Image:
    """Scale image to cover the frame, apply extra zoom, then crop."""
    icc = img.info.get("icc_profile")
    img_w, img_h = img.size
    base_scale = max(frame_w / img_w, frame_h / img_h)
    scale = base_scale * max(1.0, zoom)
    new_w = round(img_w * scale)
    new_h = round(img_h * scale)
    img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    crop_x = round((new_w - frame_w) * max(0.0, min(1.0, offset_x)))
    crop_y = round((new_h - frame_h) * max(0.0, min(1.0, offset_y)))
    img = img.crop((crop_x, crop_y, crop_x + frame_w, crop_y + frame_h))
    if icc:
        img.info["icc_profile"] = icc
    return img


def _open_image(filepath: str) -> Image.Image:
    """Open an image file, handling DNG raw files via rawpy."""
    if Path(filepath).suffix.lower() == ".dng" and DNG_SUPPORTED:
        with rawpy.imread(filepath) as raw:
            rgb = raw.postprocess(use_camera_wb=True)
        return Image.fromarray(rgb)
    return Image.open(filepath)
def _fit_to_frame(img: Image.Image, frame_w: int, frame_h: int,
                  blur_bg: bool = False) -> Image.Image:
    icc = img.info.get("icc_profile")
    img_w, img_h = img.size
    scale = min(frame_w / img_w, frame_h / img_h)
    new_w = round(img_w * scale)
    new_h = round(img_h * scale)
    if blur_bg and (new_w < frame_w or new_h < frame_h):
        # Ambilight / pillarbox blur: expand cover crop behind the fitted photo
        background = _fill_frame(img.copy(), frame_w, frame_h, 0.5, 0.5, 1.0)
        bw_small = max(64, round(frame_w * 0.35))
        bh_small = max(64, round(frame_h * 0.35))
        background = background.resize((bw_small, bh_small), Image.Resampling.BILINEAR)
        blur_radius = max(10, round(min(frame_w, frame_h) * 0.018))
        background = background.filter(ImageFilter.GaussianBlur(radius=blur_radius))
        background = background.resize((frame_w, frame_h), Image.Resampling.BICUBIC)
        background = ImageEnhance.Brightness(background).enhance(0.90)
    else:
        background = Image.new("RGB", (frame_w, frame_h), (255, 255, 255))
    img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    off_x = (frame_w - new_w) // 2
    off_y = (frame_h - new_h) // 2
    background.paste(img, (off_x, off_y))
    if icc:
        background.info["icc_profile"] = icc
    return background

def convert_to_cmyk_properly(img: Image.Image, apply_print_brightness: bool = True) -> Image.Image:
    cms = _get_cms_resources()
    cmyk_profile_path = _CMYK_PROFILE_PATH

    if apply_print_brightness and img.mode == "RGB":
        img = _brighten_photo(img)

    if cms["t_srgb_cmyk"] is not None or os.path.exists(cmyk_profile_path):
        try:
            embedded_profile = img.info.get("icc_profile")
            # Fast cached path when input is already sRGB-normalized
            if cms["t_srgb_cmyk"] is not None and (not embedded_profile or embedded_profile == cms["srgb_bytes"]):
                return ImageCms.applyTransform(img, cms["t_srgb_cmyk"])

            if embedded_profile:
                source_profile = ImageCms.ImageCmsProfile(io.BytesIO(embedded_profile))
            else:
                source_profile = cms["srgb_profile"]
            target_profile = cms["cmyk_profile"] or ImageCms.getOpenProfile(cmyk_profile_path)
            return ImageCms.profileToProfile(
                img,
                source_profile,
                target_profile,
                renderingIntent=ImageCms.Intent.RELATIVE_COLORIMETRIC,
                outputMode="CMYK",
                flags=ImageCms.Flags.BLACKPOINTCOMPENSATION,
            )
        except Exception as e:
            log.error(f"ICC Profile conversion failed: {e}. Falling back to naive conversion.")
            return img.convert("CMYK")
    else:
        log.warning(f"ICC profile '{cmyk_profile_path}' not found in script directory. Using naive conversion.")
        return img.convert("CMYK")


def process_image(filepath: str, out_path: str, layout: dict,
                  offset_x: float = 0.5, offset_y: float = 0.5,
                  mode: str = "fill", rotation: int = 0,
                  zoom: float = 1.0, blur: bool = False) -> None:
    img = _open_image(filepath)
    img = _apply_exif_orientation(img)
    img = _normalize_to_srgb(img)
    # User-requested clockwise rotation (0, 90, 180, 270)
    rotation = int(rotation) % 360 if rotation else 0
    srgb_icc = img.info.get("icc_profile")

    if layout["rotate"]:
        w, h = img.size
        if w > h:
            img = img.rotate(-90, expand=True)
            if rotation in (90, 180, 270):
                img = img.rotate(-rotation, expand=True)
        else:
            if rotation in (90, 180, 270):
                img = img.rotate(-rotation, expand=True)
        if mode == "fit":
            img = _fit_to_frame(img, layout["frame_w_px"], layout["frame_h_px"], blur_bg=bool(blur))
        else:
            fill_ox = offset_y
            fill_oy = 1.0 - offset_x
            img = _fill_frame(img, layout["frame_w_px"], layout["frame_h_px"],
                              fill_ox, fill_oy, zoom)
        img = img.rotate(-90, expand=True)
    else:
        if rotation in (90, 180, 270):
            img = img.rotate(-rotation, expand=True)
        if mode == "fit":
            img = _fit_to_frame(img, layout["frame_w_px"], layout["frame_h_px"], blur_bg=bool(blur))
        else:
            img = _fill_frame(img, layout["frame_w_px"], layout["frame_h_px"],
                              offset_x, offset_y, zoom)

    if srgb_icc and "icc_profile" not in img.info:
        img.info["icc_profile"] = srgb_icc

    img = convert_to_cmyk_properly(img, apply_print_brightness=True)
    img.save(out_path, "JPEG", quality=JPEG_QUALITY, subsampling=0)

def _create_placeholder(out_path: str, layout: dict) -> None:
    fw, fh = layout["frame_w_px"], layout["frame_h_px"]
    if layout["rotate"]:
        img = Image.new("RGB", (fh, fw), (230, 230, 230))
    else:
        img = Image.new("RGB", (fw, fh), (230, 230, 230))
    img = convert_to_cmyk_properly(img, apply_print_brightness=False)
    img.save(out_path, "JPEG", quality=JPEG_QUALITY)
PHOTO_BRIGHTNEN_ENABLED       = True
PHOTO_BASE_SHADOW_LIFT_L      = 1.5     # Gentle black-crush protection (~1.5 L*) for already-bright prints
PHOTO_DARK_SHADOW_EXTRA_L     = 10.5    # Max additional shadow/midtone L* lift for underexposed phone photos


def _brighten_photo(img: Image.Image) -> Image.Image:
    """Hue-preserving, zero-contrast-distortion CIE L*a*b* lightness pass for print output.

    Why CIE L* only:
    - Does NOT touch contrast or saturation (prevents reddish cast on warm/skin tones).
    - Leaves a* and b* chrominance channels untouched so hues remain exact.
    - Leaves bright/already-well-exposed highlights untouched (pure whites stay CMYK 0,0,0,0).
    - Lifts only genuine dark/underexposed shadows & dim midtones out of coated-paper ink crush.
    """
    if not PHOTO_BRIGHTNEN_ENABLED or img.mode != "RGB":
        return img
    try:
        import numpy as np

        cms = _get_cms_resources()
        lab_img = ImageCms.applyTransform(img, cms["t_srgb_lab"])
        lab_arr = np.array(lab_img, dtype=np.uint8)
        l_chan = lab_arr[:, :, 0]

        # Sample at ~160px grid so stats take <0.3ms regardless of megapixels
        step = max(1, min(lab_arr.shape[0], lab_arr.shape[1]) // 160)
        l_pct_sample = l_chan[::step, ::step].astype(np.float32) * (100.0 / 255.0)
        mean_l = float(l_pct_sample.mean())
        p25_l = float(np.percentile(l_pct_sample, 25))
        p50_l = float(np.percentile(l_pct_sample, 50))
        p75_l = float(np.percentile(l_pct_sample, 75))
        p90_l = float(np.percentile(l_pct_sample, 90))

        underexp_score = (
            max(0.0, (50.0 - p50_l) / 28.0) * 0.50
            + max(0.0, (64.0 - p75_l) / 30.0) * 0.30
            + max(0.0, (52.0 - mean_l) / 28.0) * 0.30
        )
        # Guard against high-contrast dark-backdrop shots (concert/flash portrait) turning gray
        if p90_l >= 62.0 and (p90_l - p25_l) >= 44.0:
            underexp_score = min(underexp_score, 0.35)
        underexp_score = min(1.0, max(0.0, underexp_score))

        strength_l = PHOTO_BASE_SHADOW_LIFT_L + PHOTO_DARK_SHADOW_EXTRA_L * underexp_score
        hi_lock = 60.0 if underexp_score < 0.2 else 82.0

        l_axis = np.arange(256, dtype=np.float32) * (100.0 / 255.0)
        t = np.clip(l_axis / hi_lock, 0.0, 1.0)
        # Anchor pure black (t=0 -> 0) and highlights (t=1 -> 0), peak smoothly in lower midtones
        shape = np.power(t, 0.90) * np.power(1.0 - t, 2.3)
        max_s = float(shape.max()) or 1.0
        delta_l = strength_l * (shape / max_s)
        lut = np.clip(np.rint((l_axis + delta_l) * (255.0 / 100.0)), 0, 255).astype(np.uint8)
        lut[255] = 255

        new_l = lut[l_chan]
        changed = new_l != l_chan
        if not np.any(changed):
            return img

        out_lab = lab_arr.copy()
        out_lab[:, :, 0] = new_l
        lifted_rgb = np.array(
            ImageCms.applyTransform(Image.fromarray(out_lab, mode="LAB"), cms["t_lab_srgb"]),
            dtype=np.uint8,
        )
        orig_rgb = np.array(img, dtype=np.uint8)
        # Preserve exact original RGB for unadjusted highlights & pure whites (avoids 8-bit Lab rounding)
        merged_rgb = np.where(changed[:, :, None], lifted_rgb, orig_rgb)
        out_img = Image.fromarray(merged_rgb, mode="RGB")
        out_img.info["icc_profile"] = cms["srgb_bytes"]
        return out_img
    except Exception:
        log.exception("Brightness pass failed; using original image")
        return img
def _draw_cut_marks(c: canvas.Canvas, layout: dict, layout_key:str = "") -> None:
    c.setStrokeColor(CUT_MARK_COLOR)
    c.setLineWidth(CUT_MARK_THICKNESS)
    cols, rows = layout["cols"], layout["rows"]
    cell_w, cell_h = layout["cell_w"], layout["cell_h"]
    grid_left, grid_bottom = layout["grid_left"], layout["grid_bottom"]
    mark = CUT_MARK_LEN * inch
    inner = INNER_CUT_MARK_LEN * inch
    grid_right = grid_left + cols * cell_w
    grid_top = grid_bottom + rows * cell_h
    for row in range(rows + 1):
        y = (grid_bottom + row * cell_h) * inch
        lx = grid_left * inch
        rx = grid_right * inch
        c.line(lx - mark, y, lx, y)
        c.line(rx, y, rx + mark, y)
    for col in range(cols + 1):
        x = (grid_left + col * cell_w) * inch
        by = grid_bottom * inch
        ty = grid_top * inch
        c.line(x, by - mark, x, by)
        c.line(x, ty, x, ty + mark)
    # Inner cut marks for 3x3 and 3x2 variants
    if layout_key.startswith("3x3") or layout_key.startswith("3x2") or layout_key.startswith("magnet"):
        c.setStrokeColor(INNER_CUT_MARK_COLOR)
        c.setLineWidth(INNER_CUT_MARK_THICKNESS)
    # Interior intersections: small cross marks
        for col in range(1, cols):
            for row in range(1, rows):
                x = (grid_left + col * cell_w) * inch
                y = (grid_bottom + row * cell_h) * inch
                c.line(x - inner, y, x + inner, y)   # horizontal
                c.line(x, y - inner, x, y + inner)   # vertical


def _draw_order_label(c: canvas.Canvas, order_name: str, label_y: float) -> None:
    c.setFillColor(LABEL_COLOR)
    c.setFont(LABEL_FONT, LABEL_SIZE)
    c.drawCentredString((PAGE_W / 2.0) * inch, label_y * inch, order_name)

def generate_pdf(image_paths: list[str], output_path: str, order_name: str, layout: dict, layout_key: str = "",
offsets: list[dict] | None = None) -> None:
    tmp_dir = tempfile.mkdtemp(prefix="basa_web_")
    tmp_files: list[str] = []

    cols, rows = layout["cols"], layout["rows"]
    grid_left, grid_bottom = layout["grid_left"], layout["grid_bottom"]
    cell_w, cell_h = layout["cell_w"], layout["cell_h"]
    photo_w, photo_h = layout["photo_w"], layout["photo_h"]
    ox, oy = layout["offset_x"], layout["offset_y"]
    max_slots = cols * rows

    try:
        def _process_one(idx: int, src: str):
            tmp_path = os.path.join(tmp_dir, f"img_{idx:02d}.jpg")
            off = (offsets[idx] if offsets and idx < len(offsets)
                else {"x": 0.5, "y": 0.5, "mode": "fill", "rotation":0,"zoom": 1.0})
            try:
                process_image(src, tmp_path, layout,
                          off.get("x", 0.5), off.get("y", 0.5),
                          mode=off.get("mode", "fill"),
                          rotation=off.get("rotation", 0),
                          zoom=off.get("zoom", 1.0),
                          blur=bool(off.get("blur", False)))
                return tmp_path
            except Exception:
                log.exception("Skipping corrupted image: %s", src)
                return None


        futures = [_img_executor.submit(_process_one, idx, src)
            for idx, src in enumerate(image_paths)]
        processed: list[str] = []
        for fut in futures:
            tmp_path = fut.result()
            if tmp_path is not None:
                tmp_files.append(tmp_path)
                processed.append(tmp_path)

     

        while len(processed) < max_slots:
            ph_path = os.path.join(tmp_dir, f"placeholder_{len(processed):02d}.jpg")
            _create_placeholder(ph_path, layout)
            tmp_files.append(ph_path)
            processed.append(ph_path)

        c = canvas.Canvas(output_path, pagesize=(PAGE_W * inch, PAGE_H * inch))

        for seq, tmp_path in enumerate(processed):
            col = seq % cols
            row_from_top = seq // cols
            row = (rows - 1) - row_from_top

            cell_x = (grid_left + col * cell_w) * inch
            cell_y = (grid_bottom + row * cell_h) * inch
            photo_x = cell_x + ox * inch
            photo_y = cell_y + oy * inch

            c.drawImage(tmp_path, photo_x, photo_y,
                        width=photo_w * inch, height=photo_h * inch,
                        preserveAspectRatio=True)

        _draw_cut_marks(c, layout,layout_key)
        _draw_order_label(c, order_name, layout["label_y"])
        c.save()
    
    finally:
        for f in tmp_files:
            try:
                os.remove(f)
            except OSError:
                pass
        try:
            os.rmdir(tmp_dir)
        except OSError:
            pass




POSTER_W = 4.0   # inches
POSTER_H = 6.0   # inches
POSTER_DPI = 300
POSTER_PX_W = round(POSTER_W * POSTER_DPI) # 1200
POSTER_PX_H = round(POSTER_H * POSTER_DPI) # 1800

def generate_poster_pdf(image_paths: list[str], output_path: str,
                        offsets: list[dict] | None = None) -> None:
    """Generate a multi-page PDF with one image per 4x6 inch page (CMYK, full bleed)."""
    tmp_dir = tempfile.mkdtemp(prefix="basa_poster_")
    tmp_files: list[str] = []

    try:
        c = canvas.Canvas(output_path, pagesize=(POSTER_W * inch, POSTER_H * inch))

        for idx, src in enumerate(image_paths):
            try:
                img = _open_image(src)
                img = _apply_exif_orientation(img)
                img = _normalize_to_srgb(img)

                off = (offsets[idx] if offsets and idx < len(offsets)
                       else {"x": 0.5, "y": 0.5, "zoom": 1.0, "rotation": 0})

                rotation = int(off.get("rotation", 0)) % 360
                if rotation in (90, 180, 270):
                    img = img.rotate(-rotation, expand=True)

                # Fill the entire 4x6 frame with user offsets (or fit with optional Ambilight blur)
                if off.get("mode") == "fit":
                    img = _fit_to_frame(img, POSTER_PX_W, POSTER_PX_H,
                                        blur_bg=bool(off.get("blur", False)))
                else:
                    img = _fill_frame(img, POSTER_PX_W, POSTER_PX_H,
                                      off.get("x", 0.5), off.get("y", 0.5),
                                      off.get("zoom", 1.0))

                # Convert to CMYK
                img = convert_to_cmyk_properly(img, apply_print_brightness=True)

                tmp_path = os.path.join(tmp_dir, f"poster_{idx:04d}.jpg")
                img.save(tmp_path, "JPEG", quality=JPEG_QUALITY, subsampling=0)
                tmp_files.append(tmp_path)

                # Draw image filling the entire page (no margins)
                c.drawImage(tmp_path, 0, 0,
                            width=POSTER_W * inch, height=POSTER_H * inch)
                c.showPage()

            except Exception:
                log.exception("Skipping corrupted image in poster: %s", src)

        c.save()

    finally:
        for f in tmp_files:
            try:
                os.remove(f)
            except OSError:
                pass
        try:
            os.rmdir(tmp_dir)
        except OSError:
            pass
def prepare_preview(image_paths: list[str], layout: dict,
                    max_cell_px: int = 200) -> list[dict]:

    fw, fh = layout["frame_w_px"], layout["frame_h_px"]

    def _one(idx: int, src: str):
        try:
            # img = Image.open(src)
            img = _open_image(src)
            img = _apply_exif_orientation(img)
            img = _flatten_alpha(img)
            if img.mode != "RGB":
                img = img.convert("RGB")
            if layout["rotate"]:
                w, h = img.size
                if w > h:
                    img = img.rotate(-90, expand=True)

            # --- Compute overflow at full resolution (for ratio) ---
            img_w, img_h = img.size
            scale = max(fw / img_w, fh / img_h)
            full_w = round(img_w * scale)
            full_h = round(img_h * scale)
            ov_x_full = full_w - fw  # overflow in full-res pixels
            ov_y_full = full_h - fh

            # --- Downsample to thumbnail size ---
            # Determine the thumbnail frame size (the visible area)
            if layout["rotate"]:
                # After -90° rotation: displayed frame is fh x fw
                disp_w, disp_h = fh, fw
            else:
                disp_w, disp_h = fw, fh
            thumb_scale = min(max_cell_px / disp_w, max_cell_px / disp_h)
            if thumb_scale >= 1.0:
                thumb_scale = 1.0  # don't upscale

            # Scale the oversized image down to thumbnail proportions
            thumb_w = round(full_w * thumb_scale)
            thumb_h = round(full_h * thumb_scale)
            img = img.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            thumb_frame_w = round(fw * thumb_scale)
            thumb_frame_h = round(fh * thumb_scale)
            overflow_x = thumb_w - thumb_frame_w
            overflow_y = thumb_h - thumb_frame_h

            if layout["rotate"]:
                img = img.rotate(-90, expand=True)
                overflow_x, overflow_y = overflow_y, overflow_x

            return {
                "index": idx,
                "img": img,
                "overflow_x": overflow_x,
                "overflow_y": overflow_y,
            }
        except Exception:
            log.exception("Preview: skipping corrupted image %s", src)
            return None
    futures = [_preview_img_executor.submit(_one, idx, src) for idx, src in enumerate(image_paths)]

    return [r for r in (f.result() for f in futures) if r is not None]

@app.route("/")
def index():
    return render_template("index.html", layouts=LAYOUTS)

@app.route("/generate", methods=["POST"])
def generate():
    layout_key = request.form.get("layout", "4x3_polaroid_18")
    if layout_key not in LAYOUTS:
        return jsonify({"error": "Invalid layout"}), 400
    layout = LAYOUTS[layout_key]

    order_name = request.form.get("order_name", "").strip()
    if not order_name:
        order_name = "Order"
    order_name = secure_filename(order_name) or "Order"

    files = request.files.getlist("images")
    if not files or len(files) == 0:
        return jsonify({"error": "No images uploaded"}), 400

    valid_files = [f for f in files if f.filename and
                   Path(f.filename).suffix.lower() in SUPPORTED_EXTENSIONS]

    if not valid_files:
        return jsonify({"error": "No supported image files found"}), 400

    if len(valid_files) > layout["max_images"]:
        return jsonify({
            "error": f"Too many images. This layout supports max {layout['max_images']} photos, "
                     f"but you uploaded {len(valid_files)}."
        }), 400

    work_dir = tempfile.mkdtemp(prefix="basa_upload_")
    try:
        saved_paths: list[str] = []
        for f in natsorted(valid_files, key=lambda x: x.filename.lower()):
            safe_name = secure_filename(f.filename)
            if not safe_name:
                continue
            dest = os.path.join(work_dir, safe_name)
            f.save(dest)
            saved_paths.append(dest)

        if not saved_paths:
            return jsonify({"error": "Failed to save uploaded files"}), 500
        import json
        offsets = None
        offsets_raw = request.form.get("offsets", "")
        if offsets_raw:
            try:
                offsets = json.loads(offsets_raw)
            except (json.JSONDecodeError, TypeError):
                offsets = None

        pdf_path = os.path.join(work_dir, f"{order_name}.pdf")
    
        if layout.get("is_poster"):
            generate_poster_pdf(saved_paths, pdf_path, offsets)
        else:
            generate_pdf(saved_paths, pdf_path, order_name, layout, offsets=offsets)
        buf = io.BytesIO()
        with open(pdf_path,"rb") as f:
            buf.write(f.read())
        buf.seek(0)
        shutil.rmtree(work_dir, ignore_errors=True)

        return send_file(
            buf,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=f"{order_name}.pdf",
        )
    except Exception as e:
        log.exception("PDF generation failed")
        shutil.rmtree(work_dir,ignore_errors=True)
        return jsonify({"error": str(e)}), 500
    
if __name__ == "__main__":
    import socket
    hostname = socket.gethostname()
    local_ip = socket.gethostbyname(hostname)
    print(f"\n  Basa Web App running at:")
    print(f"  Local:   http://127.0.0.1:5000")
    print(f"  Mobile:  http://{local_ip}:5000\n")
    app.run(host="0.0.0.0", port=5000, debug=False)