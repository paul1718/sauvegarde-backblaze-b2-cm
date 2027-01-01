import os
import re
import socket
import time
import threading
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple, Set, Any
from urllib.parse import quote, urlsplit, urlunsplit

from b2sdk.v2 import InMemoryAccountInfo, B2Api
from b2sdk.v2.exception import B2Error

from image_optimizer import (
    ALL_OPTIMIZED_VARIANTS,
    WEBP_VARIANTS,
    JPEG_VARIANT,
    make_variant_b2_key,
    make_webp_b2_key,
    convert_image_to_webp_variants,
)


IMAGE_EXTENSIONS: Set[str] = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
VIDEO_EXTENSIONS: Set[str] = {".mp4", ".avi", ".mov", ".mkv", ".webm"}
DOC_EXTENSIONS: Set[str] = {".txt", ".pdf", ".doc", ".docx", ".csv", ".rtf"}
ALL_ALLOWED_EXTENSIONS: Set[str] = IMAGE_EXTENSIONS | VIDEO_EXTENSIONS | DOC_EXTENSIONS
MAX_ROOT_IMAGES: int = 10


def natural_sort_key(path: Path) -> List[object]:
    """Clé de tri naturel (ex: img2.jpg avant img10.jpg)."""
    return [
        int(text) if text.isdigit() else text.lower()
        for text in re.split(r"(\d+)", path.name)
    ]


def format_size(num_bytes: float) -> str:
    """Formate une taille en octets de manière lisible (Ko, Mo, Go, To)."""
    for unit in ["o", "Ko", "Mo", "Go", "To"]:
        if abs(num_bytes) < 1024.0:
            if unit == "o":
                return f"{int(num_bytes)} {unit}"
            return f"{num_bytes:.2f} {unit}"
        num_bytes /= 1024.0
    return f"{num_bytes:.2f} Po"


WEBP_PUBLIC_BASE_URL: str = "https://image.camerounmaison.com/"


def normalize_b2_url(raw_url: str) -> str:
    """S'assure que l'URL publique Backblaze B2 est proprement encodée (espaces, accents)."""
    parts = urlsplit(raw_url)
    if "%" not in parts.path:
        encoded_path = "/".join(quote(seg, safe="") for seg in parts.path.split("/"))
    else:
        encoded_path = parts.path
    return urlunsplit((parts.scheme, parts.netloc, encoded_path, parts.query, parts.fragment))


def format_webp_public_url(raw_url: str, bucket_name: str = "camerounmaison-images") -> str:
    """
    Normalise l'URL d'une image et remplace le préfixe Backblaze B2
    (ex: 'https://f005.backblazeb2.com/file/camerounmaison-images/' ou
    'https://f005.backblazeb2.com/file/Toutes-les-photos-CM/')
    par 'https://image.camerounmaison.com/'.
    """
    normalized = normalize_b2_url(raw_url)
    buckets = {b.strip() for b in (bucket_name, "camerounmaison-images", "Toutes-les-photos-CM") if b and b.strip()}
    buckets_pattern = "|".join(re.escape(b) for b in buckets)
    pattern = rf"^https?://[^/]+/file/(?:{buckets_pattern})/"
    return re.sub(pattern, WEBP_PUBLIC_BASE_URL, normalized, count=1, flags=re.IGNORECASE)


def is_tav_folder(excel_dossier_name: str, folder_path: Optional[Path] = None) -> bool:
    """Stub de rétrocompatibilité uniquement pour éviter un ImportError au démarrage d'anciens exécutables .exe."""
    return False


def resolve_matching_folder(parent_dir: Path, excel_dossier_name: str) -> Optional[Path]:
    """
    Recherche dans `parent_dir` le dossier correspondant à `excel_dossier_name` :
    1. Correspondance exacte directe (`parent_dir / excel_dossier_name`)
    2. Correspondance exacte insensible à la casse (ex: 'tv326' == 'TV326')
    3. Correspondance par préfixe : le nom du dossier sur le disque commence par le nom
       du dossier Excel suivi OBLIGATOIREMENT d'un espace (ex: 'TV326 - ...' ou 'TV326 ...').
       Il y a toujours un espace après le préfixe, ce qui évite formellement d'associer
       'TV326' avec 'TV3260' ou 'TV3261'.
    """
    clean_name = excel_dossier_name.strip()
    if not clean_name or not parent_dir.exists() or not parent_dir.is_dir():
        return None

    # 1. Correspondance directe exacte
    exact_path = parent_dir / clean_name
    if exact_path.exists() and exact_path.is_dir():
        return exact_path

    # 2. Liste triée des sous-dossiers
    prefix_lower = clean_name.lower()
    try:
        subdirs = [d for d in parent_dir.iterdir() if d.is_dir() and not d.name.startswith(".")]
    except Exception:
        return None

    subdirs.sort(key=natural_sort_key)

    # 3. Recherche de correspondance exacte insensible à la casse
    for d in subdirs:
        if d.name.strip().lower() == prefix_lower:
            return d

    # 4. Recherche par préfixe : il y a TOUJOURS un espace après le préfixe
    # (ex: 'tv326 ' permet d'associer 'TV326 - ...', mais JAMAIS 'TV3260')
    prefix_with_space = prefix_lower + " "
    for d in subdirs:
        if d.name.strip().lower().startswith(prefix_with_space):
            return d

    return None


def is_internet_connected(timeout: float = 3.0) -> bool:
    """
    Vérifie si la connexion Internet vers Backblaze B2 est active.
    """
    targets = [
        ("api.backblazeb2.com", 443),
        ("1.1.1.1", 443),
    ]
    for host, port in targets:
        try:
            with socket.create_connection((host, port), timeout=timeout):
                return True
        except OSError:
            continue
    return False


class UploadCancelledError(Exception):
    """Exception interne levée lorsque l'utilisateur demande l'arrêt."""
    pass


class B2UploaderService:
    """
    Service gérant la connexion à Backblaze B2, la résolution des dossiers par préfixe,
    la comparaison/mise à jour intelligente des dossiers déjà sauvegardés,
    et la pause/reprise automatique sur coupure Internet.
    """

    def __init__(
        self,
        key_id: str,
        app_key: str,
        bucket_name: str,
        log_callback: Optional[Callable[[str, str], None]] = None,
        status_callback: Optional[Callable[[str], None]] = None,
        pause_event: Optional[threading.Event] = None,
        stop_event: Optional[threading.Event] = None,
        webp_bucket_name: str = "",
    ) -> None:
        self.key_id = key_id.strip()
        self.app_key = app_key.strip()
        self.bucket_name = bucket_name.strip()
        self.webp_bucket_name = webp_bucket_name.strip()
        self.log_callback = log_callback
        self.status_callback = status_callback
        self.pause_event = pause_event or threading.Event()
        if pause_event is None:
            self.pause_event.set()
        self.stop_event = stop_event or threading.Event()

        self.info = InMemoryAccountInfo()
        self.b2_api = B2Api(self.info)
        self.bucket = None
        self.webp_bucket = None

    def _log(self, message: str, level: str = "INFO") -> None:
        if self.log_callback:
            self.log_callback(message, level)

    def _status(self, text: str) -> None:
        if self.status_callback:
            self.status_callback(text)

    def _check_pause_and_stop(self) -> None:
        if self.stop_event.is_set():
            raise UploadCancelledError("Sauvegarde interrompue par l'utilisateur.")
        if not self.pause_event.is_set():
            self._log("Sauvegarde en pause manuelle. En attente de reprise...", "WARN")
            while not self.pause_event.is_set():
                if self.stop_event.is_set():
                    raise UploadCancelledError("Sauvegarde interrompue par l'utilisateur.")
                time.sleep(0.25)
            self._log("Reprise de la sauvegarde...", "INFO")

    def _wait_for_internet_if_down(self, context_msg: str = "") -> bool:
        """
        Si la connexion Internet est coupée, met automatiquement la sauvegarde en pause
        et attend que la connexion revienne.
        """
        self._check_pause_and_stop()
        if is_internet_connected():
            return False

        prefix = f"({context_msg}) " if context_msg else ""
        self._log(
            f"📡 {prefix}Connexion Internet coupée. Mise en pause automatique en attente du retour d'Internet...",
            "WARN",
        )
        self._status("📡 Connexion Internet coupée — En pause automatique (reprise dès le retour du réseau)...")

        waited_seconds = 0
        while not is_internet_connected():
            self._check_pause_and_stop()
            self._sleep_interruptible(5.0)
            waited_seconds += 5
            if waited_seconds % 60 == 0:
                mins = waited_seconds // 60
                self._status(
                    f"📡 En attente de la connexion Internet ({mins} min écoulées)... Reprise automatique dès le retour."
                )

        self._log("🌐 Connexion Internet rétablie ! Reconnexion à Backblaze B2 et reprise automatique...", "SUCCESS")
        self._status("🌐 Connexion Internet rétablie ! Reprise du téléversement...")
        return True

    def connect(self, max_auth_retries: int = 5) -> None:
        last_error: Optional[Exception] = None
        attempt = 0
        while attempt < max_auth_retries:
            self._check_pause_and_stop()
            self._wait_for_internet_if_down("Connexion B2")

            attempt += 1
            try:
                self.info = InMemoryAccountInfo()
                self.b2_api = B2Api(self.info)
                self.b2_api.authorize_account("production", self.key_id, self.app_key)
                self.bucket = self.b2_api.get_bucket_by_name(self.bucket_name)
                if self.webp_bucket_name:
                    self.webp_bucket = self.b2_api.get_bucket_by_name(self.webp_bucket_name)
                else:
                    self.webp_bucket = None
                return
            except UploadCancelledError:
                raise
            except Exception as e:
                last_error = e
                err_str = str(e).lower()
                is_auth_rejection = any(
                    tok in err_str
                    for tok in ("unauthorized", "bad_auth_token", "invalid_account_id", "unsupported")
                )
                if not is_internet_connected() or (max_auth_retries > 1 and not is_auth_rejection):
                    if not is_internet_connected():
                        attempt = max(0, attempt - 1)
                        continue
                if attempt < max_auth_retries:
                    wait_sec = min(2 ** min(attempt, 4), 20)
                    self._log(
                        f"Tentative de connexion B2 ({attempt}/{max_auth_retries}) échouée : {e}. Nouvel essai dans {wait_sec}s...",
                        "WARN",
                    )
                    self._sleep_interruptible(wait_sec)
        raise ConnectionError(f"Impossible de se connecter à Backblaze B2 : {last_error}")

    def _sleep_interruptible(self, seconds: float) -> None:
        end_time = time.time() + seconds
        while time.time() < end_time:
            if self.stop_event.is_set():
                raise UploadCancelledError("Sauvegarde interrompue par l'utilisateur.")
            time.sleep(0.2)

    @staticmethod
    def scan_folder_files(folder_path: Path) -> List[Tuple[Path, str, bool]]:
        """
        Parcourt récursivement `folder_path` et tous ses sous-dossiers.
        Retourne une liste triée de tuples :
        (chemin_local_complet, chemin_relatif_b2, est_a_la_racine)
        Uniquement pour les fichiers ayant une extension autorisée (Images, Vidéos, Documents).
        """
        eligible_files: List[Tuple[Path, str, bool]] = []
        folder_name = folder_path.name

        for root, dirs, files in os.walk(folder_path):
            dirs.sort(key=lambda d: d.lower())
            root_path = Path(root)
            is_root = root_path.resolve() == folder_path.resolve()

            file_paths = [root_path / f for f in files]
            file_paths.sort(key=natural_sort_key)

            for file_path in file_paths:
                ext = file_path.suffix.lower()
                if ext in ALL_ALLOWED_EXTENSIONS:
                    rel_inside_folder = file_path.relative_to(folder_path).as_posix()
                    b2_key = f"{folder_name}/{rel_inside_folder}"
                    eligible_files.append((file_path, b2_key, is_root))

        return eligible_files

    def _fetch_existing_b2_files_detailed(
        self,
        folder_name: str,
        target_bucket: Optional[Any] = None,
    ) -> Dict[str, Dict[str, Any]]:
        """
        Récupère la liste détaillée des fichiers déjà présents sur B2 dans `folder_name/` :
        { b2_key: {"size": int, "file_id": str} }
        """
        existing: Dict[str, Dict[str, Any]] = {}
        bucket = target_bucket if target_bucket is not None else self.bucket
        if not bucket:
            return existing
        try:
            prefix = f"{folder_name}/"
            for file_version, _ in bucket.ls(folder_to_list=prefix, recursive=True):
                existing[file_version.file_name] = {
                    "size": int(file_version.size),
                    "file_id": str(file_version.id_),
                    "content_type": str(getattr(file_version, "content_type", "") or "").lower(),
                }
        except Exception:
            pass
        return existing

    def _upload_bytes_resilient(
        self,
        data: bytes,
        b2_key: str,
        content_type: str = "image/webp",
        display_name: str = "",
        max_consecutive_server_errors: int = 12,
    ) -> str:
        """
        Téléverse un buffer binaire (ex: variante WebP en mémoire) sur le deuxième bucket B2
        avec résilience complète aux coupures Internet.
        """
        self._check_pause_and_stop()
        label = display_name or b2_key
        consecutive_errors = 0
        last_err: Optional[Exception] = None

        while consecutive_errors < max_consecutive_server_errors:
            self._check_pause_and_stop()
            if self._wait_for_internet_if_down(label):
                try:
                    self.connect(max_auth_retries=5)
                except UploadCancelledError:
                    raise
                except Exception:
                    pass

            try:
                if self.webp_bucket is None:
                    self.connect(max_auth_retries=5)

                lower_key = b2_key.lower()
                if lower_key.endswith((".jpg", ".jpeg")):
                    effective_ct = "image/jpeg"
                elif lower_key.endswith(".webp"):
                    effective_ct = "image/webp"
                else:
                    effective_ct = content_type

                self.webp_bucket.upload_bytes(
                    data_bytes=data,
                    file_name=b2_key,
                    content_type=effective_ct,
                )
                raw_url = self.webp_bucket.get_download_url(b2_key)
                return format_webp_public_url(raw_url, self.webp_bucket_name)

            except UploadCancelledError:
                raise
            except (B2Error, OSError, Exception) as e:
                last_err = e
                if not is_internet_connected():
                    self._wait_for_internet_if_down(label)
                    try:
                        self.connect(max_auth_retries=5)
                    except UploadCancelledError:
                        raise
                    except Exception:
                        pass
                    continue

                consecutive_errors += 1
                wait_sec = min(3 * (2 ** min(consecutive_errors - 1, 4)), 45)
                self._log(
                    f"Micro-coupure ou erreur temporaire sur '{label}' "
                    f"(essai {consecutive_errors}/{max_consecutive_server_errors}) : {e}. "
                    f"Nouvelle tentative dans {wait_sec}s...",
                    "WARN",
                )
                self._sleep_interruptible(wait_sec)
                try:
                    self.connect(max_auth_retries=3)
                except UploadCancelledError:
                    raise
                except Exception:
                    pass

        raise RuntimeError(
            f"Échec du téléversement WebP de '{label}' après {max_consecutive_server_errors} essais : {last_err}"
        )

    def _upload_single_file_resilient(
        self,
        local_path: Path,
        b2_key: str,
        existing_b2_files: Dict[str, Dict[str, Any]],
        local_journal_files: Dict[str, Any],
        max_consecutive_server_errors: int = 12,
    ) -> Tuple[str, bool]:
        """
        Téléverse un fichier sur Backblaze B2 avec résilience totale aux coupures Internet.
        Retourne (url_publique, etait_deja_present_et_identique).
        """
        self._check_pause_and_stop()
        local_size = local_path.stat().st_size

        # Vérification directe sur le bucket Backblaze B2 (taille identique)
        if b2_key in existing_b2_files and existing_b2_files[b2_key]["size"] == local_size:
            raw_url = self.bucket.get_download_url(b2_key)
            return normalize_b2_url(raw_url), True

        consecutive_errors = 0
        last_err: Optional[Exception] = None

        while consecutive_errors < max_consecutive_server_errors:
            self._check_pause_and_stop()
            if self._wait_for_internet_if_down(local_path.name):
                try:
                    self.connect(max_auth_retries=5)
                except UploadCancelledError:
                    raise
                except Exception:
                    pass

            try:
                if self.bucket is None:
                    self.connect(max_auth_retries=5)

                self.bucket.upload_local_file(
                    local_file=str(local_path),
                    file_name=b2_key,
                )
                raw_url = self.bucket.get_download_url(b2_key)
                return normalize_b2_url(raw_url), False

            except UploadCancelledError:
                raise
            except (B2Error, OSError, Exception) as e:
                last_err = e
                if not is_internet_connected():
                    self._wait_for_internet_if_down(local_path.name)
                    try:
                        self.connect(max_auth_retries=5)
                    except UploadCancelledError:
                        raise
                    except Exception:
                        pass
                    continue

                consecutive_errors += 1
                wait_sec = min(3 * (2 ** min(consecutive_errors - 1, 4)), 45)
                self._log(
                    f"Micro-coupure ou erreur temporaire sur '{local_path.name}' "
                    f"(essai {consecutive_errors}/{max_consecutive_server_errors}) : {e}. "
                    f"Nouvelle tentative dans {wait_sec}s...",
                    "WARN",
                )
                self._sleep_interruptible(wait_sec)
                try:
                    self.connect(max_auth_retries=3)
                except UploadCancelledError:
                    raise
                except Exception:
                    pass

        raise RuntimeError(
            f"Échec du téléversement de '{local_path.name}' après {max_consecutive_server_errors} essais : {last_err}"
        )

    def upload_folder(
        self,
        folder_path: Path,
        local_journal_files: Optional[Dict[str, Any]] = None,
        on_file_uploaded: Optional[Callable[[int, Path, str, str], None]] = None,
        on_root_links_updated: Optional[Callable[[List[str], List[str], List[str], int, int], None]] = None,
        include_subfolder_videos: bool = False,
    ) -> Tuple[List[str], List[str], List[str], int, int, str]:
        """
        Compare le dossier source local `folder_path` avec le dossier sauvegardé sur B2 :
        - Si le dossier est déjà sauvegardé et 100% identique sur B2 : ne fait aucun téléversement,
          mais génère et retourne les liens des images racine (max 10) et vidéos (max 5, avec
          complément optionnel depuis les sous-dossiers si `include_subfolder_videos=True` et
          que le quota de 5 vidéos n'est pas atteint dans le dossier principal) (`sync_state = "identical"`).
        - Si le dossier a changé (nouveaux fichiers, fichiers modifiés ou fichiers supprimés localement) :
          met à jour le dossier sauvegardé sur B2 et retourne les liens pour l'Excel final (`sync_state = "updated"`).
        - Si c'est un nouveau dossier sur B2 : téléverse tout et retourne les liens (`sync_state = "created"`).
        """
        self._check_pause_and_stop()
        if not folder_path.exists() or not folder_path.is_dir():
            raise FileNotFoundError(f"Le dossier est introuvable : {folder_path}")

        eligible_files = self.scan_folder_files(folder_path)
        existing_b2 = self._fetch_existing_b2_files_detailed(folder_path.name)
        existing_webp_b2 = (
            self._fetch_existing_b2_files_detailed(folder_path.name, target_bucket=self.webp_bucket)
            if self.webp_bucket is not None
            else {}
        )
        journal_map = local_journal_files if isinstance(local_journal_files, dict) else {}

        was_already_on_b2 = len(existing_b2) > 0
        local_keys_sizes: Dict[str, int] = {
            b2_key: local_path.stat().st_size for local_path, b2_key, _ in eligible_files
        }

        # Détection des différences entre le dossier source local et le dossier sauvegardé sur B2
        changed_or_new_keys = [
            k for k, sz in local_keys_sizes.items()
            if k not in existing_b2 or existing_b2[k]["size"] != sz
        ]
        obsolete_b2_keys = [
            k for k in existing_b2.keys()
            if k not in local_keys_sizes
        ]

        # Détection des différences sur le deuxième bucket (si activé)
        # Seules les 10 premières images situées à la racine du dossier d'origine sont converties
        # en 4 variantes : _400.webp, _800.webp, _1600.webp et _1200.jpg (1200x630 sRGB)
        webp_target_keys: Set[str] = set()
        expected_webp_keys: Set[str] = set()
        if self.webp_bucket is not None:
            root_img_count = 0
            for local_path, b2_key, is_root in eligible_files:
                if is_root and local_path.suffix.lower() in IMAGE_EXTENSIONS:
                    webp_target_keys.add(b2_key)
                    for profile in ALL_OPTIMIZED_VARIANTS:
                        expected_webp_keys.add(
                            make_variant_b2_key(b2_key, profile["suffix"], ext=profile["ext"])
                        )
                    root_img_count += 1
                    if root_img_count >= MAX_ROOT_IMAGES:
                        break

        # Détecte aussi d'éventuelles variantes déjà sur B2 à réparer :
        # 1) Doublons de taille (_800 == _1600 ou _400 == _800)
        # 2) Mauvais en-tête MIME (ex: _1200.jpg enregistré en application/octet-stream au lieu de image/jpeg)
        duplicate_webp_keys: Set[str] = set()
        if self.webp_bucket is not None:
            for b2_key in webp_target_keys:
                k400 = make_webp_b2_key(b2_key, "_400")
                k800 = make_webp_b2_key(b2_key, "_800")
                k1600 = make_webp_b2_key(b2_key, "_1600")
                k1200 = make_variant_b2_key(b2_key, JPEG_VARIANT["suffix"], ext=JPEG_VARIANT["ext"])
                if (
                    k800 in existing_webp_b2
                    and k1600 in existing_webp_b2
                    and existing_webp_b2[k800]["size"] == existing_webp_b2[k1600]["size"]
                ):
                    duplicate_webp_keys.add(k1600)
                if (
                    k400 in existing_webp_b2
                    and k800 in existing_webp_b2
                    and existing_webp_b2[k400]["size"] == existing_webp_b2[k800]["size"]
                ):
                    duplicate_webp_keys.add(k800)
                if k1200 in existing_webp_b2:
                    ct_1200 = existing_webp_b2[k1200].get("content_type", "")
                    if ct_1200 and ct_1200 != "image/jpeg":
                        duplicate_webp_keys.add(k1200)

        missing_webp_keys = [
            k for k in expected_webp_keys if (k not in existing_webp_b2 or k in duplicate_webp_keys)
        ]
        obsolete_webp_keys = [k for k in existing_webp_b2.keys() if k not in expected_webp_keys]

        is_primary_identical = was_already_on_b2 and len(changed_or_new_keys) == 0 and len(obsolete_b2_keys) == 0
        is_webp_identical = (
            self.webp_bucket is None
            or (len(missing_webp_keys) == 0 and len(obsolete_webp_keys) == 0)
        )
        is_identical_to_saved = is_primary_identical and is_webp_identical

        if is_identical_to_saved:
            self._log(
                f"  ✓ Dossier '{folder_path.name}' déjà sauvegardé et 100% identique sur B2 : aucun téléversement nécessaire.",
                "INFO",
            )
            sync_state = "identical"
        elif was_already_on_b2:
            if is_primary_identical and not is_webp_identical:
                self._log(
                    f"  🔄 Dossier '{folder_path.name}' déjà à jour sur '{self.bucket_name}' — "
                    f"synchronisation WebP vers '{self.webp_bucket_name}' "
                    f"({len(missing_webp_keys)} variante(s) à créer, {len(obsolete_webp_keys)} obsolète(s))...",
                    "INFO",
                )
            else:
                self._log(
                    f"  🔄 Dossier '{folder_path.name}' modifié depuis la dernière sauvegarde "
                    f"({len(changed_or_new_keys)} fichier(s) à ajouter/mettre à jour, {len(obsolete_b2_keys)} fichier(s) obsolète(s)) : "
                    "mise à jour du dossier sur B2...",
                    "INFO",
                )
            sync_state = "updated"
            # Suppression des fichiers obsolètes sur le bucket principal B2
            for obs_key in obsolete_b2_keys:
                self._check_pause_and_stop()
                try:
                    file_id = existing_b2[obs_key]["file_id"]
                    self.bucket.delete_file_version(file_id, obs_key)
                    self._log(f"  🗑 Fichier supprimé du dossier B2 (absent de la source) : {obs_key}", "INFO")
                except Exception:
                    pass
        else:
            sync_state = "created"

        # Suppression des variantes WebP obsolètes sur le deuxième bucket (images supprimées de la source)
        if self.webp_bucket is not None and obsolete_webp_keys:
            for obs_webp_key in obsolete_webp_keys:
                self._check_pause_and_stop()
                try:
                    file_id = existing_webp_b2[obs_webp_key]["file_id"]
                    self.webp_bucket.delete_file_version(file_id, obs_webp_key)
                    self._log(
                        f"  🗑 Variante WebP obsolète supprimée de '{self.webp_bucket_name}' : {obs_webp_key}",
                        "INFO",
                    )
                except Exception:
                    pass

        root_image_links: List[str] = []
        root_video_links: List[str] = []
        webp_only_links: List[str] = []
        jpeg_image_links: List[str] = []
        total_files = len(eligible_files)
        total_bytes = 0

        for idx, (local_path, b2_key, is_root) in enumerate(eligible_files, start=1):
            self._check_pause_and_stop()
            file_size = local_path.stat().st_size
            ext = local_path.suffix.lower()

            url, already_present = self._upload_single_file_resilient(
                local_path=local_path,
                b2_key=b2_key,
                existing_b2_files=existing_b2,
                local_journal_files=journal_map,
            )
            total_bytes += file_size

            if not is_identical_to_saved:
                if already_present:
                    if not is_primary_identical:
                        self._log(
                            f"  ✓ [{idx}/{total_files}] Déjà à jour sur B2 : {b2_key} ({format_size(file_size)})",
                            "INFO",
                        )
                else:
                    self._log(
                        f"  ↑ [{idx}/{total_files}] Téléversé / Mis à jour : {b2_key} ({format_size(file_size)})",
                        "SUCCESS",
                    )

            root_updated = False

            # Génération et envoi des 4 variantes (_400.webp, _800.webp, _1600.webp, _1200.jpg)
            # dans le deuxième bucket uniquement pour les 10 premières images racine
            if self.webp_bucket is not None and b2_key in webp_target_keys:
                if not already_present:
                    needed_suffixes = {p["suffix"] for p in ALL_OPTIMIZED_VARIANTS}
                else:
                    needed_suffixes = {
                        p["suffix"]
                        for p in ALL_OPTIMIZED_VARIANTS
                        if (
                            make_variant_b2_key(b2_key, p["suffix"], ext=p["ext"]) not in existing_webp_b2
                            or make_variant_b2_key(b2_key, p["suffix"], ext=p["ext"]) in duplicate_webp_keys
                        )
                    }

                uploaded_variant_urls: Dict[str, str] = {}
                if needed_suffixes:
                    try:
                        variants = convert_image_to_webp_variants(
                            local_path,
                            only_suffixes=needed_suffixes,
                            include_jpeg=True,
                        )
                        summary_parts: List[str] = []
                        for var in variants:
                            self._check_pause_and_stop()
                            variant_key = make_variant_b2_key(b2_key, var["suffix"], ext=var["ext"])
                            variant_url = self._upload_bytes_resilient(
                                data=var["data"],
                                b2_key=variant_key,
                                content_type=var["content_type"],
                                display_name=f"{local_path.name} ({var['label']} {var['width']}x{var['height']})",
                            )
                            uploaded_variant_urls[var["suffix"]] = variant_url
                            dim_tag = (
                                f"{var['width']}x{var['height']} JPG"
                                if var["ext"] == ".jpg"
                                else f"{var['max_dim']}px WebP"
                            )
                            summary_parts.append(f"{dim_tag} ({format_size(len(var['data']))})")
                        if summary_parts:
                            self._log(
                                f"    ↳ Variantes [{self.webp_bucket_name}] : {local_path.name} → "
                                + ", ".join(summary_parts),
                                "SUCCESS",
                            )
                    except UploadCancelledError:
                        raise
                    except Exception as e:
                        self._log(
                            f"    ⚠ Conversion/envoi WebP/JPEG impossible pour '{local_path.name}' : {e}",
                            "WARN",
                        )

                # Collecte ordonnée des 3 liens WebP (_400, _800, _1600)
                for profile in WEBP_VARIANTS:
                    suffix = profile["suffix"]
                    webp_key = make_variant_b2_key(b2_key, suffix, ext=profile["ext"])
                    if suffix in uploaded_variant_urls:
                        webp_only_links.append(uploaded_variant_urls[suffix])
                        root_updated = True
                    elif webp_key in existing_webp_b2:
                        raw_webp_url = self.webp_bucket.get_download_url(webp_key)
                        webp_only_links.append(format_webp_public_url(raw_webp_url, self.webp_bucket_name))
                        root_updated = True

                # Collecte ordonnée du lien JPEG 1200x630 (_1200.jpg)
                jpeg_suffix = JPEG_VARIANT["suffix"]
                jpeg_key = make_variant_b2_key(b2_key, jpeg_suffix, ext=JPEG_VARIANT["ext"])
                if jpeg_suffix in uploaded_variant_urls:
                    jpeg_image_links.append(uploaded_variant_urls[jpeg_suffix])
                    root_updated = True
                elif jpeg_key in existing_webp_b2:
                    raw_jpeg_url = self.webp_bucket.get_download_url(jpeg_key)
                    jpeg_image_links.append(format_webp_public_url(raw_jpeg_url, self.webp_bucket_name))
                    root_updated = True

            if is_root:
                if ext in IMAGE_EXTENSIONS and len(root_image_links) < MAX_ROOT_IMAGES:
                    root_image_links.append(url)
                    root_updated = True
                elif ext in VIDEO_EXTENSIONS and len(root_video_links) < 5:
                    root_video_links.append(url)
                    root_updated = True
            elif include_subfolder_videos and ext in VIDEO_EXTENSIONS and len(root_video_links) < 5:
                root_video_links.append(url)
                root_updated = True

            # Cellule 'camerounmaison-image' : toutes les 3 tailles WebP + la 1ère image JPEG (_1200.jpg)
            camerounmaison_links = list(webp_only_links)
            if jpeg_image_links:
                camerounmaison_links.append(jpeg_image_links[0])

            # 10 colonnes suivantes (Image_1..Image_10) : les 10 premières images JPEG (_1200.jpg) en ordre
            excel_image_links = (
                jpeg_image_links[:MAX_ROOT_IMAGES]
                if self.webp_bucket is not None
                else root_image_links[:MAX_ROOT_IMAGES]
            )

            if on_file_uploaded:
                on_file_uploaded(file_size, local_path, b2_key, url)

            if (root_updated or idx == total_files) and on_root_links_updated:
                on_root_links_updated(excel_image_links, root_video_links, camerounmaison_links, idx, total_files)

        final_camerounmaison_links = list(webp_only_links)
        if jpeg_image_links:
            final_camerounmaison_links.append(jpeg_image_links[0])
        final_excel_image_links = (
            jpeg_image_links[:MAX_ROOT_IMAGES]
            if self.webp_bucket is not None
            else root_image_links[:MAX_ROOT_IMAGES]
        )
        return (
            final_excel_image_links,
            root_video_links,
            final_camerounmaison_links,
            total_files,
            total_bytes,
            sync_state,
        )
