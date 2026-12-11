import io
from pathlib import Path
from typing import Dict, List, Tuple, Any
from PIL import Image, ImageOps


# Profils officiels WebP (mesurés sur le côté le plus grand)
WEBP_VARIANTS: Tuple[Dict[str, Any], ...] = (
    {
        "suffix": "_400",
        "label": "Miniature",
        "max_dim": 400,
        "min_kb": 10,
        "max_kb": 20,
        "default_quality": 78,
    },
    {
        "suffix": "_800",
        "label": "Moyenne",
        "max_dim": 800,
        "min_kb": 40,
        "max_kb": 60,
        "default_quality": 80,
    },
    {
        "suffix": "_1600",
        "label": "Grande",
        "max_dim": 1600,
        "min_kb": 100,
        "max_kb": 180,
        "default_quality": 82,
    },
)


def make_webp_b2_key(original_b2_key: str, suffix: str) -> str:
    """
    Construit la clé B2 WebP correspondante en conservant exactement le dossier
    et l'arborescence relative du bucket principal.
    Exemple : 'TAV_204/salon.jpg' + '_400' -> 'TAV_204/salon_400.webp'
    """
    parts = original_b2_key.rsplit("/", 1)
    if len(parts) == 2:
        parent_prefix, filename = parts
        stem = Path(filename).stem
        return f"{parent_prefix}/{stem}{suffix}.webp"
    stem = Path(original_b2_key).stem
    return f"{stem}{suffix}.webp"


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


def _encode_webp_bytes(img: Image.Image, quality: int, method: int = 4) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="WEBP", quality=quality, method=method)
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


def _encode_webp_target_size(
    img: Image.Image,
    min_kb: int,
    max_kb: int,
    default_quality: int = 80,
) -> Tuple[bytes, int]:
    """
    Encode `img` en WebP en ajustant automatiquement la qualité pour viser
    la plage de poids cible `[min_kb, max_kb]` Ko tout en maximisant la qualité visuelle.
    Retourne `(webp_bytes, quality_used)`.
    """
    min_bytes = min_kb * 1024
    max_bytes = max_kb * 1024

    best_bytes = _encode_webp_bytes(img, quality=default_quality)
    best_q = default_quality
    size = len(best_bytes)

    if min_bytes <= size <= max_bytes:
        return best_bytes, best_q

    if size > max_bytes:
        # Recherche dichotomique vers le bas pour passer sous max_bytes avec la meilleure qualité possible
        low, high = 15, default_quality - 1
        candidate_under: Tuple[bytes, int] | None = None
        smallest_seen: Tuple[bytes, int] = (best_bytes, best_q)

        for _ in range(6):
            if low > high:
                break
            mid = (low + high) // 2
            data = _encode_webp_bytes(img, quality=mid)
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

        # Dernier recours si même qualité 15 dépasse légèrement (image extrêmement bruitée)
        q_last = 10
        data_last = _encode_webp_bytes(img, quality=q_last)
        if len(data_last) < len(smallest_seen[0]):
            return data_last, q_last
        return smallest_seen

    # size < min_bytes : on peut augmenter la qualité pour s'approcher de la plage cible sans dépasser max_bytes
    low, high = default_quality + 1, 95
    best_under: Tuple[bytes, int] = (best_bytes, best_q)

    for _ in range(5):
        if low > high:
            break
        mid = (low + high) // 2
        data = _encode_webp_bytes(img, quality=mid)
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
    only_suffixes: set[str] | None = None,
) -> List[Dict[str, Any]]:
    """
    Convertit une image locale en 3 variantes WebP :
    - Miniature : 400 px (côté le plus grand), cible 10 à 20 Ko  -> suffix '_400'
    - Moyenne   : 800 px (côté le plus grand), cible 40 à 60 Ko  -> suffix '_800'
    - Grande    : 1600 px (côté le plus grand), cible 100 à 180 Ko -> suffix '_1600'

    Si `only_suffixes` est fourni, ne génère que les suffixes demandés.
    Retourne une liste de dicts :
    `{"suffix", "label", "max_dim", "width", "height", "quality", "data"}`
    """
    results: List[Dict[str, Any]] = []
    with Image.open(local_path) as raw_img:
        base_img = _prepare_image_mode(raw_img)

        for profile in WEBP_VARIANTS:
            suffix = profile["suffix"]
            if only_suffixes is not None and suffix not in only_suffixes:
                continue

            resized = _resize_longest_side(base_img, int(profile["max_dim"]))
            webp_bytes, quality_used = _encode_webp_target_size(
                resized,
                min_kb=int(profile["min_kb"]),
                max_kb=int(profile["max_kb"]),
                default_quality=int(profile["default_quality"]),
            )
            results.append(
                {
                    "suffix": suffix,
                    "label": profile["label"],
                    "max_dim": int(profile["max_dim"]),
                    "width": resized.width,
                    "height": resized.height,
                    "quality": quality_used,
                    "data": webp_bytes,
                }
            )

    return results
