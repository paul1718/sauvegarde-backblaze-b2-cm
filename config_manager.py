import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Dict, Any, Optional


def get_app_dir() -> Path:
    """Retourne le dossier de l'application (compatible script Python et exécutable PyInstaller)."""
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        if exe_dir.name == "BackblazeB2Uploader" and exe_dir.parent.name == "dist":
            proj_root = exe_dir.parent.parent
            if (proj_root / "app.py").exists() or (proj_root / "config.json").exists():
                return proj_root
        return exe_dir
    return Path(__file__).resolve().parent


def atomic_write_json(path: Path, data: Dict[str, Any]) -> None:
    """
    Écrit un fichier JSON de manière 100% atomique (anti-corruption en cas de coupure de courant).
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    bak_path = path.with_suffix(path.suffix + ".bak")

    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())

    if path.exists():
        try:
            shutil.copy2(path, bak_path)
        except Exception:
            pass

    os.replace(tmp_path, path)


def safe_read_json(path: Path) -> Optional[Dict[str, Any]]:
    """
    Lit un fichier JSON avec bascule automatique sur la sauvegarde `.bak`
    si le fichier principal a subi un dommage matériel.
    """
    bak_path = path.with_suffix(path.suffix + ".bak")
    for candidate in (path, bak_path):
        if candidate.exists():
            try:
                with open(candidate, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    if candidate == bak_path:
                        try:
                            shutil.copy2(bak_path, path)
                        except Exception:
                            pass
                    return loaded
            except Exception:
                continue
    return None


class ConfigManager:
    """Gère la persistance atomique des identifiants B2, du fichier Excel unique, des options de sauvegarde et de l'état de reprise."""

    DEFAULT_CONFIG: Dict[str, Any] = {
        "b2_key_id": "",
        "b2_app_key": "",
        "bucket_name": "",
        "webp_bucket_name": "camerounmaison-images",
        "parent_dir": "",
        "source_excel": "",
        "include_subfolder_videos": True,
        "auto_resume_after_power_loss": True,
    }

    def __init__(self) -> None:
        self.app_dir = get_app_dir()
        self.local_config_path = self.app_dir / "config.json"
        self.local_state_path = self.app_dir / "state_journal.json"

        appdata = os.environ.get("APPDATA")
        if appdata:
            self.appdata_dir = Path(appdata) / "BackblazeB2Uploader"
        else:
            self.appdata_dir = Path.home() / ".backblaze_b2_uploader"
        self.appdata_config_path = self.appdata_dir / "config.json"
        self.appdata_state_path = self.appdata_dir / "state_journal.json"

    def load(self) -> Dict[str, Any]:
        """Charge la configuration sauvegardée ou retourne les valeurs par défaut."""
        config = dict(self.DEFAULT_CONFIG)
        loaded = safe_read_json(self.local_config_path) or safe_read_json(self.appdata_config_path)
        if loaded:
            for key in self.DEFAULT_CONFIG:
                if key in loaded and loaded[key] is not None:
                    if isinstance(self.DEFAULT_CONFIG[key], bool):
                        config[key] = bool(loaded[key])
                    else:
                        config[key] = str(loaded[key])

        if not config["source_excel"]:
            default_src = self.app_dir / "dossiers.xlsx"
            if default_src.exists():
                config["source_excel"] = str(default_src)

        return config

    def save(self, data: Dict[str, Any]) -> None:
        """Sauvegarde atomique de la configuration sur le disque (local + AppData)."""
        existing = safe_read_json(self.local_config_path) or safe_read_json(self.appdata_config_path) or {}
        clean_data: Dict[str, Any] = {}
        for key, default_val in self.DEFAULT_CONFIG.items():
            val = data.get(key, existing.get(key, default_val))
            if isinstance(default_val, bool):
                clean_data[key] = bool(val)
            else:
                clean_data[key] = str(val).strip() if val is not None else ""

        for target in (self.local_config_path, self.appdata_config_path):
            try:
                atomic_write_json(target, clean_data)
            except Exception:
                pass

    # =========================================================================
    # Journal d'état anti-coupure de courant (state_journal.json)
    # =========================================================================
    def load_state_journal(self) -> Dict[str, Any]:
        default_state: Dict[str, Any] = {
            "active_session": False,
            "current_folder": "",
            "last_completed_row_in_run": 0,
            "updated_at": 0.0,
        }
        local_data = safe_read_json(self.local_state_path)
        appdata_data = safe_read_json(self.appdata_state_path)

        # Choisit la copie la plus récente (ou la seule disponible si un disque externe/D: met du temps à monter)
        loaded: Optional[Dict[str, Any]] = None
        if local_data and appdata_data:
            t_local = float(local_data.get("updated_at", 0.0) or 0.0)
            t_appdata = float(appdata_data.get("updated_at", 0.0) or 0.0)
            if t_appdata > t_local:
                loaded = appdata_data
            elif t_local > t_appdata:
                loaded = local_data
            else:
                # À égalité de timestamp, privilégie une session active pour ne jamais rater une reprise
                loaded = local_data if local_data.get("active_session") else appdata_data
        else:
            loaded = local_data or appdata_data

        if loaded:
            default_state["active_session"] = bool(loaded.get("active_session", False))
            default_state["current_folder"] = str(loaded.get("current_folder", ""))
            default_state["last_completed_row_in_run"] = int(loaded.get("last_completed_row_in_run", 0))
            default_state["updated_at"] = float(loaded.get("updated_at", 0.0) or 0.0)
        return default_state

    def save_state_journal(self, state: Dict[str, Any]) -> None:
        compact_state: Dict[str, Any] = {
            "active_session": bool(state.get("active_session", False)),
            "current_folder": str(state.get("current_folder", "")),
            "last_completed_row_in_run": int(state.get("last_completed_row_in_run", 0)),
            "updated_at": time.time(),
        }
        for target in (self.local_state_path, self.appdata_state_path):
            try:
                atomic_write_json(target, compact_state)
            except Exception:
                pass

    def mark_session_active(
        self,
        active: bool,
        current_folder: str = "",
        last_completed_row: Optional[int] = None,
    ) -> None:
        state = self.load_state_journal()
        state["active_session"] = active
        if current_folder or not active:
            state["current_folder"] = current_folder
        if last_completed_row is not None:
            state["last_completed_row_in_run"] = int(last_completed_row)
        elif not active:
            state["last_completed_row_in_run"] = 0
        self.save_state_journal(state)
        self.sync_windows_boot_resume(active)

    def get_launch_command(self, with_auto_boot_flag: bool = True) -> str:
        """Construit la commande de lancement automatique au démarrage de Windows."""
        exe_path = self.app_dir / "dist" / "BackblazeB2Uploader" / "BackblazeB2Uploader.exe"
        flag = " --auto-boot" if with_auto_boot_flag else ""
        if exe_path.exists():
            return f'"{exe_path}"{flag}'
        app_py = self.app_dir / "app.py"
        pythonw = Path(sys.executable).with_name("pythonw.exe")
        runner = pythonw if pythonw.exists() else Path(sys.executable)
        return f'"{runner}" "{app_py}"{flag}'

    def ensure_windows_run_registry(self) -> bool:
        """
        Enregistre l'application dans le démarrage automatique Windows (HKCU\\...\\Run)
        avec l'option --auto-boot :
        - Si le PC redémarre après une coupure de courant (active_session=True), l'application
          s'ouvre toute seule et reprend immédiatement là où elle s'était arrêtée.
        - Si aucune sauvegarde n'était en cours (active_session=False), --auto-boot se referme
          silencieusement sans ouvrir de fenêtre.
        """
        if os.name != "nt":
            return False
        try:
            import winreg
            cmd = self.get_launch_command(with_auto_boot_flag=True)
            key_path = r"Software\Microsoft\Windows\CurrentVersion\Run"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE) as reg_key:
                winreg.SetValueEx(reg_key, "BackblazeB2Uploader", 0, winreg.REG_SZ, cmd)
            return True
        except Exception:
            return False

    def ensure_windows_scheduled_task(self) -> bool:
        """
        Enregistre une tâche planifiée Windows (`BackblazeB2Uploader_AutoResume`)
        déclenchée automatiquement à l'ouverture de session (`ONLOGON`) comme 3e couche
        de sécurité en cas de coupure de courant.
        """
        if os.name != "nt":
            return False
        try:
            cmd = self.get_launch_command(with_auto_boot_flag=True)
            res = subprocess.run(
                [
                    "schtasks",
                    "/Create",
                    "/TN",
                    "BackblazeB2Uploader_AutoResume",
                    "/TR",
                    cmd,
                    "/SC",
                    "ONLOGON",
                    "/F",
                ],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=15,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            return res.returncode == 0
        except Exception:
            return False

    def _get_startup_dir(self) -> Optional[Path]:
        appdata = os.environ.get("APPDATA")
        if not appdata:
            return None
        startup_dir = Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
        if startup_dir.exists():
            return startup_dir
        return None

    def _get_startup_bat_path(self) -> Optional[Path]:
        startup_dir = self._get_startup_dir()
        if startup_dir is not None:
            return startup_dir / "BackblazeB2_AutoResume.bat"
        return None

    def _get_startup_vbs_path(self) -> Optional[Path]:
        startup_dir = self._get_startup_dir()
        if startup_dir is not None:
            return startup_dir / "BackblazeB2_AutoResume.vbs"
        return None

    def sync_windows_boot_resume(self, active: bool) -> None:
        """
        Active ou désactive le lanceur `.bat` dans le dossier Démarrage de Windows
        et garantit que la clé de registre Run ainsi que la tâche planifiée sont présentes.
        Ainsi, dès que la machine se rallume après une coupure de courant, Windows lance
        automatiquement l'application qui reprend exactement là où elle s'était arrêtée.
        """
        self.ensure_windows_run_registry()

        # Nettoie l'ancien lanceur .vbs (remplacé par .bat plus fiable sous Windows 10/11)
        old_vbs = self._get_startup_vbs_path()
        if old_vbs is not None and old_vbs.exists():
            try:
                old_vbs.unlink()
            except Exception:
                pass

        bat_path = self._get_startup_bat_path()
        if bat_path is None:
            return

        if active:
            cmd = self.get_launch_command(with_auto_boot_flag=True)
            bat_content = (
                "@echo off\r\n"
                f'cd /d "{self.app_dir}"\r\n'
                "timeout /t 8 /nobreak >nul\r\n"
                f'start "" {cmd}\r\n'
            )
            try:
                with open(bat_path, "w", encoding="utf-8") as f:
                    f.write(bat_content)
                    f.flush()
                    os.fsync(f.fileno())
            except Exception:
                pass
        else:
            if bat_path.exists():
                try:
                    bat_path.unlink()
                except Exception:
                    pass

    def record_uploaded_file(self, b2_key: str, file_size: int, url: str) -> None:
        """Conservé pour compatibilité ; l'état réel sur B2 fait foi sans alourdir state_journal.json."""
        return None
