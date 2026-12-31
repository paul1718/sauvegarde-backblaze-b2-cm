import io
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple, Any
from PIL import Image, ImageOps

try:
    from PIL import ImageCms
except Exception:
    ImageCms = None  # type: ignore[assignment]


# Profils officiels WebP (mesurés sur le côté le plus grand)
WEBP_VARIANTS: Tuple[Dict[str, Any], ...] = (
    {
        "suffix": "_400",
        "ext": ".webp",
        "format": "WEBP",
        "content_type": "image/webp",
        "label": "Miniature",
        "max_dim": 400,
        "min_kb": 10,
        "max_kb": 20,
        "default_quality": 78,
    },
    {
        "suffix": "_800",
        "ext": ".webp",
        "format": "WEBP",
        "content_type": "image/webp",
        "label": "Moyenne",
        "max_dim": 800,
        "min_kb": 40,
        "max_kb": 60,
        "default_quality": 80,
    },
    {
        "suffix": "_1600",
        "ext": ".webp",
        "format": "WEBP",
        "content_type": "image/webp",
        "label": "Grande",
        "max_dim": 1600,
        "min_kb": 100,
        "max_kb": 180,
        "default_quality": 82,
    },
)

# 4e variante officielle : JPEG 1200x630 center-crop sRGB (Facebook Graph API / Pabbly Connect)
JPEG_VARIANT: Dict[str, Any] = {
    "suffix": "_1200",
    "ext": ".jpg",
    "format": "JPEG",
    "content_type": "image/jpeg",
    "label": "Social JPEG",
    "width": 1200,
    "height": 630,
    "max_dim": 1200,
    "min_kb": 120,
    "max_kb": 250,
    "default_quality": 80,
}

# Ensemble des 4 variantes générées dans le bucket `camerounmaison-images`
ALL_OPTIMIZED_VARIANTS: Tuple[Dict[str, Any], ...] = WEBP_VARIANTS + (JPEG_VARIANT,)

_SRGB_ICC_BYTES: Optional[bytes] = None
if ImageCms is not None:
    try:
        _SRGB_ICC_BYTES = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
    except Exception:
        _SRGB_ICC_BYTES = None


def make_variant_b2_key(original_b2_key: str, suffix: str, ext: str = ".webp") -> str:
    """
    Construit la clé B2 d'une variante en conservant exactement le dossier
    et l'arborescence relative du bucket principal.
    Exemples :
      'TAV_204/1 B881 Salon.jpg' + '_400', '.webp' -> 'TAV_204/1 B881 Salon_400.webp'
      'TAV_204/1 B881 Salon.jpg' + '_1200', '.jpg' -> 'TAV_204/1 B881 Salon_1200.jpg'
    """
    norm_ext = ext if ext.startswith(".") else f".{ext}"
    parts = original_b2_key.rsplit("/", 1)
    if len(parts) == 2:
        parent_prefix, filename = parts
        stem = Path(filename).stem
        return f"{parent_prefix}/{stem}{suffix}{norm_ext}"
    stem = Path(original_b2_key).stem
    return f"{stem}{suffix}{norm_ext}"


def make_webp_b2_key(original_b2_key: str, suffix: str) -> str:
    """Alias rétrocompatible construisant la clé B2 pour une variante WebP ou JPEG (_1200)."""
    ext = ".jpg" if suffix == JPEG_VARIANT["suffix"] else ".webp"
    return make_variant_b2_key(original_b2_key, suffix, ext=ext)


def _prepare_image_mode(img: Image.Image) -> Image.Image:
    """Corrige l'orientation EXIF et convertit l'image dans un mode compatible WebP."""
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA"):
        return img.convert("RGBA")
    if img.mode == "P":
        if "transparency" in img.info:
            return img.convert("RGBA")
        return img.convert("RGB")
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def _prepare_srgb_for_jpeg(img: Image.Image, source_icc: Optional[bytes] = None) -> Image.Image:
    """
    Prépare une image en RGB sRGB pour export JPEG standard :
    - Si l'image possède de la transparence (RGBA), l'aplatit sur un fond blanc propre.
    - Convertit le profil ICC source vers sRGB si un profil colorimétrique est embarqué.
    """
    if img.mode == "RGBA":
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[3])
        rgb = bg
    elif img.mode != "RGB":
        rgb = img.convert("RGB")
    else:
        rgb = img.copy()

    if source_icc and ImageCms is not None:
        try:
            src_prof = ImageCms.ImageCmsProfile(io.BytesIO(source_icc))
            dst_prof = ImageCms.createProfile("sRGB")
            converted = ImageCms.profileToProfile(rgb, src_prof, dst_prof, outputMode="RGB")
            if converted is not None:
                rgb = converted
        except Exception:
            pass
    return rgb


def _encode_webp_bytes(img: Image.Image, quality: int, method: int = 4) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="WEBP", quality=quality, method=method)
    return buf.getvalue()


def _encode_jpeg_bytes(img: Image.Image, quality: int) -> bytes:
    buf = io.BytesIO()
    save_kwargs: Dict[str, Any] = {
        "format": "JPEG",
        "quality": quality,
        "optimize": True,
        "progressive": False,
    }
    if _SRGB_ICC_BYTES:
        save_kwargs["icc_profile"] = _SRGB_ICC_BYTES
    img.save(buf, **save_kwargs)
    return buf.getvalue()


def _resize_longest_side(img: Image.Image, target_dim: int) -> Image.Image:
    """
    Redimensionne l'image pour que son côté le plus grand soit exactement `target_dim` px
    (en conservant strictement le ratio d'aspect), afin que les 3 tailles
    (_400, _800, _1600) soient toujours distinctes même pour une photo source <= 800 px.
    """
    w, h = img.size
    longest = max(w, h)
    if longest == target_dim:
        return img.copy()
    scale = target_dim / float(longest)
    new_w = max(1, int(round(w * scale)))
    new_h = max(1, int(round(h * scale)))
    return img.resize((new_w, new_h), Image.Resampling.LANCZOS)


def _center_crop_exact(img: Image.Image, target_w: int, target_h: int) -> Image.Image:
    """Redimensionne et recadre au centre (center crop) exactement en `target_w × target_h` px."""
    return ImageOps.fit(
        img,
        (target_w, target_h),
        method=Image.Resampling.LANCZOS,
        centering=(0.5, 0.5),
    )


def _encode_target_size(
    encoder_fn,
    min_kb: int,
    max_kb: int,
    default_quality: int = 80,
    min_q: int = 15,
    max_q: int = 95,
) -> Tuple[bytes, int]:
    """
    Encode une image via `encoder_fn(quality)` en ajustant automatiquement la qualité
    pour viser la plage de poids cible `[min_kb, max_kb]` Ko tout en maximisant la qualité visuelle.
    Retourne `(encoded_bytes, quality_used)`.
    """
    min_bytes = min_kb * 1024
    max_bytes = max_kb * 1024

    best_bytes = encoder_fn(default_quality)
    best_q = default_quality
    size = len(best_bytes)

    if min_bytes <= size <= max_bytes:
        return best_bytes, best_q

    if size > max_bytes:
        low, high = min_q, default_quality - 1
        candidate_under: Optional[Tuple[bytes, int]] = None
        smallest_seen: Tuple[bytes, int] = (best_bytes, best_q)

        for _ in range(6):
            if low > high:
                break
            mid = (low + high) // 2
            data = encoder_fn(mid)
            d_len = len(data)
            if d_len < len(smallest_seen[0]):
                smallest_seen = (data, mid)

            if d_len <= max_bytes:
                candidate_under = (data, mid)
                if d_len >= min_bytes:
                    return data, mid
                low = mid + 1
            else:
                high = mid - 1

        if candidate_under is not None:
            return candidate_under

        q_last = max(10, min_q - 5)
        data_last = encoder_fn(q_last)
        if len(data_last) < len(smallest_seen[0]):
            return data_last, q_last
        return smallest_seen

    # size < min_bytes : on augmente la qualité sans dépasser max_bytes
    low, high = default_quality + 1, max_q
    best_under: Tuple[bytes, int] = (best_bytes, best_q)

    for _ in range(5):
        if low > high:
            break
        mid = (low + high) // 2
        data = encoder_fn(mid)
        d_len = len(data)
        if d_len <= max_bytes:
            best_under = (data, mid)
            if d_len >= min_bytes:
                return data, mid
            low = mid + 1
        else:
            high = mid - 1

    return best_under


def convert_image_to_webp_variants(
    local_path: Path,
    only_suffixes: Optional[Set[str]] = None,
    include_jpeg: bool = True,
) -> List[Dict[str, Any]]:
    """
    Convertit une image locale en 4 variantes optimisées :
    - Miniature  : 400 px (côté le plus grand), WebP, cible 10 à 20 Ko    -> suffix '_400',  ext '.webp'
    - Moyenne    : 800 px (côté le plus grand), WebP, cible 40 à 60 Ko    -> suffix '_800',  ext '.webp'
    - Grande     : 1600 px (côté le plus grand), WebP, cible 100 à 180 Ko -> suffix '_1600', ext '.webp'
    - Social JPG : 1200 × 630 px (center crop), JPEG sRGB, cible 120 à 250 Ko -> suffix '_1200', ext '.jpg'

    Si `only_suffixes` est fourni, ne génère que les suffixes demandés.
    Retourne une liste de dicts :
    `{"suffix", "ext", "content_type", "label", "max_dim", "width", "height", "quality", "data"}`
    """
    results: List[Dict[str, Any]] = []
    profiles = ALL_OPTIMIZED_VARIANTS if include_jpeg else WEBP_VARIANTS

    with Image.open(local_path) as raw_img:
        source_icc = raw_img.info.get("icc_profile")
        base_img = _prepare_image_mode(raw_img)

        for profile in profiles:
            suffix = profile["suffix"]
            if only_suffixes is not None and suffix not in only_suffixes:
                continue

            if profile["format"] == "JPEG":
                srgb_img = _prepare_srgb_for_jpeg(base_img, source_icc=source_icc)
                cropped = _center_crop_exact(
                    srgb_img,
                    int(profile["width"]),
                    int(profile["height"]),
                )
                encoded_bytes, quality_used = _encode_target_size(
                    lambda q, im=cropped: _encode_jpeg_bytes(im, quality=q),
                    min_kb=int(profile["min_kb"]),
                    max_kb=int(profile["max_kb"]),
                    default_quality=int(profile["default_quality"]),
                    min_q=35,
                    max_q=95,
                )
                out_w, out_h = cropped.width, cropped.height
            else:
                resized = _resize_longest_side(base_img, int(profile["max_dim"]))
                encoded_bytes, quality_used = _encode_target_size(
                    lambda q, im=resized: _encode_webp_bytes(im, quality=q),
                    min_kb=int(profile["min_kb"]),
                    max_kb=int(profile["max_kb"]),
                    default_quality=int(profile["default_quality"]),
                    min_q=15,
                    max_q=95,
                )
                out_w, out_h = resized.width, resized.height

            results.append(
                {
                    "suffix": suffix,
                    "ext": profile["ext"],
                    "content_type": profile["content_type"],
                    "label": profile["label"],
                    "max_dim": int(profile["max_dim"]),
                    "width": out_w,
                    "height": out_h,
                    "quality": quality_used,
                    "data": encoded_bytes,
                }
            )

    return results
