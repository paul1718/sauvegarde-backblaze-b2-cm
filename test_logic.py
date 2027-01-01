import io
import os
import random
import tempfile
from pathlib import Path
from typing import Dict, Any, List, Tuple
import openpyxl
import pandas as pd
from PIL import Image, ImageDraw

from config_manager import ConfigManager
from excel_manager import ExcelManager, ALL_STANDARD_COLUMNS, WEBP_COLUMN
from b2_uploader import (
    B2UploaderService,
    resolve_matching_folder,
)
from image_optimizer import convert_image_to_webp_variants, make_webp_b2_key
from generate_icon import create_app_icon


class FakeB2FileVersion:
    def __init__(self, file_name: str, size: int, file_id: str, content_type: str = "") -> None:
        self.file_name = file_name
        self.size = size
        self.id_ = file_id
        self.content_type = content_type


class FakeB2Bucket:
    def __init__(self, bucket_name: str = "mon-bucket") -> None:
        self.bucket_name = bucket_name
        self.files: Dict[str, FakeB2FileVersion] = {}
        self.payloads: Dict[str, bytes] = {}
        self.content_types: Dict[str, str] = {}
        self.upload_calls: List[str] = []
        self.delete_calls: List[str] = []

    def ls(self, folder_to_list: str = "", recursive: bool = True) -> List[Tuple[FakeB2FileVersion, str]]:
        return [
            (fv, "")
            for name, fv in list(self.files.items())
            if name.startswith(folder_to_list)
        ]

    def upload_local_file(self, local_file: str, file_name: str) -> FakeB2FileVersion:
        raw = Path(local_file).read_bytes()
        sz = len(raw)
        fv = FakeB2FileVersion(file_name, sz, f"id_{len(self.files) + 1}")
        self.files[file_name] = fv
        self.payloads[file_name] = raw
        self.upload_calls.append(file_name)
        return fv

    def upload_bytes(
        self,
        data_bytes: bytes,
        file_name: str,
        content_type: str = "b2/x-auto",
    ) -> FakeB2FileVersion:
        sz = len(data_bytes)
        fv = FakeB2FileVersion(file_name, sz, f"id_{len(self.files) + 1}", content_type=content_type)
        self.files[file_name] = fv
        self.payloads[file_name] = data_bytes
        self.content_types[file_name] = content_type
        self.upload_calls.append(file_name)
        return fv

    def delete_file_version(self, file_id: str, file_name: str) -> None:
        self.files.pop(file_name, None)
        self.payloads.pop(file_name, None)
        self.content_types.pop(file_name, None)
        self.delete_calls.append(file_name)

    def get_download_url(self, file_name: str) -> str:
        return f"https://f000.backblazeb2.com/file/{self.bucket_name}/{file_name}"


def run_tests() -> None:
    create_app_icon()

    print("1. Test du fichier Excel unique déjà rempli (conservation des données existantes + colonnes suivantes)...")
    with tempfile.TemporaryDirectory() as tmpdir:
        parent = Path(tmpdir)
        folder_prefix = parent / "TAV_204 - Terrain Bastos (Lot 3)"
        folder_empty_tav = parent / "TAV_999 Parcelle_Vide"
        folder_empty_other = parent / "Anniversaire_Vide_2026"

        folder_prefix.mkdir()
        folder_empty_tav.mkdir()
        folder_empty_other.mkdir()

        # Création d'un fichier Excel initial déjà rempli avec une colonne métier "Quartier" et des liens existants
        excel_path = parent / "dossiers.xlsx"
        df_init = pd.DataFrame(
            [
                {
                    "Dossier": "Dossier_Autre_Disque",
                    "Quartier": "Odza",
                    "Statut": "Terminé",
                    "Image_1": "https://f000.backblazeb2.com/file/mon-bucket/Dossier_Autre_Disque/ancienne_img.jpg",
                },
                {
                    "Dossier": "TAV_204",
                    "Quartier": "Bastos",
                    "Statut": "Terminé",
                    "Image_1": "https://f000.backblazeb2.com/file/mon-bucket/old1.jpg",
                    "Image_2": "https://f000.backblazeb2.com/file/mon-bucket/old2_supprimee.jpg",
                },
                {
                    "Dossier": "TAV_999",
                    "Quartier": "Mendong",
                    "Statut": "",
                    "Image_1": "",
                },
                {
                    "Dossier": "Anniversaire",
                    "Quartier": "Biyem-Assi",
                    "Statut": "",
                    "Image_1": "",
                },
            ]
        )
        df_init.to_excel(excel_path, index=False)

        folders = ExcelManager.read_source_folders(str(excel_path))
        assert len(folders) == 4

        print("2. Test de la mise à jour des liens (modification / suppression de lien selon l'état actuel du dossier source)...")
        # Dans TAV_204, il n'y a désormais qu'une seule photo (photo_actuelle.jpg) et 1 vidéo (clip.mp4) :
        # L'ancien lien Image_2 doit donc être supprimé et Image_1 mis à jour !
        (folder_prefix / "photo_actuelle.jpg").write_bytes(b"new_img_bytes")
        (folder_prefix / "clip.mp4").write_bytes(b"new_vid_bytes")

        uploader = B2UploaderService("k", "a", "b")
        uploader.bucket = FakeB2Bucket()

        imgs, vids, _, _, _, _ = uploader.upload_folder(folder_prefix)
        ExcelManager.update_row_links(
            excel_path=str(excel_path),
            row_index=folders[1]["row_index"],
            dossier_name="TAV_204",
            image_links=imgs,
            video_links=vids,
            status="Terminé",
        )

        print("3. Test des dossiers vides et de la coloration en ROUGE de 'Dossier vide'...")
        # Dossier TAV_999 vide -> Aucun lien + "Dossier vide" en rouge
        ExcelManager.update_row_links(
            excel_path=str(excel_path),
            row_index=folders[2]["row_index"],
            dossier_name="TAV_999",
            image_links=[],
            video_links=[],
            status="Dossier vide",
        )

        # Dossier Anniversaire vide -> Aucun lien + "Dossier vide" en rouge
        ExcelManager.update_row_links(
            excel_path=str(excel_path),
            row_index=folders[3]["row_index"],
            dossier_name="Anniversaire",
            image_links=[],
            video_links=[],
            status="Dossier vide",
        )

        # Vérification complète du classeur Excel finalisé
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        col_map, _ = ExcelManager._ensure_columns(ws)

        # Vérifier que la colonne 'camerounmaison-image' a bien été insérée JUSTE APRÈS 'Statut'
        assert WEBP_COLUMN in col_map, "La colonne 'camerounmaison-image' doit exister !"
        assert col_map[WEBP_COLUMN] == col_map["Statut"] + 1, (
            f"La colonne '{WEBP_COLUMN}' doit être juste après 'Statut' "
            f"(Statut={col_map['Statut']}, {WEBP_COLUMN}={col_map[WEBP_COLUMN]})"
        )
        assert ws.cell(row=1, column=col_map[WEBP_COLUMN]).value == "camerounmaison-image"

        # 1) Vérifier que la ligne 2 (Dossier_Autre_Disque) et la colonne "Quartier" n'ont PAS été supprimées ni écrasées
        assert ws.cell(row=2, column=2).value == "Odza", "La colonne personnalisée Quartier doit être intacte !"
        assert (
            ws.cell(row=2, column=col_map["Image_1"]).value
            == "https://f000.backblazeb2.com/file/mon-bucket/Dossier_Autre_Disque/ancienne_img.jpg"
        ), "Les liens existants des dossiers non touchés doivent être préservés !"

        # 2) Vérifier que TAV_204 (ligne 3) a bien mis à jour Image_1, supprimé l'ancien Image_2, et ajouté Video_1
        assert ws.cell(row=3, column=col_map["Image_1"]).value == imgs[0]
        assert ws.cell(row=3, column=col_map["Image_2"]).value is None, "L'ancien lien Image_2 supprimé du dossier source doit être effacé !"
        assert ws.cell(row=3, column=col_map["Video_1"]).value == vids[0]

        # 3) Vérifier que TAV_999 (ligne 4) et Anniversaire (ligne 5) ont "Dossier vide" colorié en ROUGE (#E51B23)
        cell_statut_tav = ws.cell(row=4, column=col_map["Statut"])
        cell_statut_other = ws.cell(row=5, column=col_map["Statut"])
        assert cell_statut_tav.value == "Dossier vide"
        assert "E51B23" in str(cell_statut_tav.font.color.rgb), f"Couleur obtenue : {cell_statut_tav.font.color.rgb}"
        assert cell_statut_other.value == "Dossier vide"
        assert "E51B23" in str(cell_statut_other.font.color.rgb)
        assert ws.cell(row=4, column=col_map["Image_1"]).value is None
        assert ws.cell(row=5, column=col_map["Image_1"]).value is None
        wb.close()
        print("   -> OK : Fichier Excel unique, préservation des données, mise à jour/suppression de liens et 'Dossier vide' en rouge validés !")

        print("4. Test de simulation de coupure de courant brutale (fichier Excel tronqué + journal WAL en attente)...")
        # Simuler une écriture interrompue par une coupure électrique :
        # 1) On écrit une transaction dans le journal WAL
        ExcelManager._record_wal_entry(
            path=excel_path,
            row_index=folders[3]["row_index"],
            dossier_name="Anniversaire",
            image_links=["https://f000.backblazeb2.com/file/mon-bucket/Anniversaire/photo_secours.jpg"],
            video_links=[],
            status="Terminé",
        )
        # 2) On détruit/tronque le fichier Excel principal comme si le courant avait coupé en plein milieu d'un accès disque
        excel_path.write_bytes(b"\x00\x00COURANT_COUPE_BRUTALEMENT_FICHIER_TRONQUE")
        assert not ExcelManager._is_valid_xlsx_file(excel_path), "Le fichier tronqué doit être détecté comme invalide !"

        # 3) À la réouverture (ou à l'opération suivante), ExcelManager doit auto-réparer le fichier depuis le backup/miroir ET rejouer le WAL !
        recovered_folders = ExcelManager.read_source_folders(str(excel_path))
        assert ExcelManager._is_valid_xlsx_file(excel_path), "Le fichier Excel principal doit être intégralement restauré !"
        assert not ExcelManager._get_wal_path(excel_path).exists(), "Le journal WAL doit avoir été rejoué et nettoyé !"

        wb_rec = openpyxl.load_workbook(excel_path)
        ws_rec = wb_rec.active
        col_map_rec, _ = ExcelManager._ensure_columns(ws_rec)
        assert ws_rec.cell(row=5, column=col_map_rec["Statut"]).value == "Terminé"
        assert (
            ws_rec.cell(row=5, column=col_map_rec["Image_1"]).value
            == "https://f000.backblazeb2.com/file/mon-bucket/Anniversaire/photo_secours.jpg"
        )
        wb_rec.close()
        print("   -> OK : Auto-réparation après coupure de courant + rejeu automatique du journal WAL validés à 100% !")

        print("5. Test de l'enregistrement du lancement automatique Windows au rallumage du PC après coupure de courant...")
        cm = ConfigManager()
        assert cm.ensure_windows_run_registry(), "L'enregistrement dans le Registre Windows (HKCU Run) doit réussir !"
        cm.ensure_windows_scheduled_task()
        cm.mark_session_active(True, current_folder="TAV_204", last_completed_row=3)
        state_active = cm.load_state_journal()
        assert state_active["active_session"] is True
        assert state_active["current_folder"] == "TAV_204"
        assert state_active["last_completed_row_in_run"] == 3
        bat_startup = cm._get_startup_bat_path()
        if bat_startup is not None:
            assert bat_startup.exists(), "Le lanceur .bat dans le dossier Démarrage Windows doit être présent pendant une session active !"
        cm.mark_session_active(False)
        if bat_startup is not None:
            assert not bat_startup.exists(), "Le lanceur .bat doit être nettoyé une fois la sauvegarde terminée !"
        print("   -> OK : Lancement automatique au rallumage du PC (Registre + Démarrage .bat + Tâche planifiée) et reprise exacte validés !")

        print("6. Test de la résolution par préfixe avec espace obligatoire (ex: 'TV326' ne doit JAMAIS correspondre à 'TV3260')...")
        test_dir = parent / "test_prefixes"
        test_dir.mkdir()
        dir_tv3260 = test_dir / "TV3260"
        dir_tv3260_desc = test_dir / "TV3260 - Terrain B"
        dir_tv326_desc = test_dir / "TV326 - Terrain A"
        dir_tv326_exact = test_dir / "TV326"

        dir_tv3260.mkdir()
        dir_tv3260_desc.mkdir()

        # Si TV3260 et TV3260 - Terrain B sont seuls, TV326 ne doit RIEN matcher (pas de fausse association)
        assert resolve_matching_folder(test_dir, "TV326") is None, (
            "TV326 ne doit JAMAIS correspondre à TV3260 car il manque l'espace après le préfixe !"
        )

        # Dès qu'un dossier avec espace existe ('TV326 - Terrain A'), TV326 doit l'associer
        dir_tv326_desc.mkdir()
        res_prefix = resolve_matching_folder(test_dir, "TV326")
        assert res_prefix is not None and res_prefix.name == "TV326 - Terrain A"

        # Si le dossier exact 'TV326' existe aussi, il doit être prioritaire
        dir_tv326_exact.mkdir()
        res_exact = resolve_matching_folder(test_dir, "TV326")
        assert res_exact is not None and res_exact.name == "TV326"

        # Et TV3260 doit bien correspondre à TV3260
        res_tv3260 = resolve_matching_folder(test_dir, "TV3260")
        assert res_tv3260 is not None and res_tv3260.name == "TV3260"

        # Tests exhaustifs sur les exemples réels fournis par l'utilisateur :
        # Ex: TV42 ne doit JAMAIS correspondre à 'TV420 pas de photo'
        # Ex: TV155 ne doit JAMAIS correspondre à 'TV1550'
        # Ex: TV42 -> 'TV42' ou 'TV42 niofiofg'
        # Ex: TV420 -> 'TV420 pas de photo'
        # Ex: TV4 -> 'TV4' ou 'TV4 pas de photo'
        # Ex: TV4250 -> 'TV4250 pas de photo'
        # Ex: TV42502030 -> 'TV42502030 pas de photo'
        # Ex: TV42505948 -> 'TV42505948'
        user_test_dir = parent / "user_test_prefixes"
        user_test_dir.mkdir()
        for name in [
            "TV420 pas de photo",
            "TV1550",
            "TV42 niofiofg",
            "TV4 pas de photo",
            "TV4250 pas de photo",
            "TV42502030 pas de photo",
            "TV42505948",
        ]:
            (user_test_dir / name).mkdir()

        # TV42 ne doit PAS matcher TV420 pas de photo, mais TV42 niofiofg
        res_tv42 = resolve_matching_folder(user_test_dir, "TV42")
        assert res_tv42 is not None and res_tv42.name == "TV42 niofiofg"

        # TV155 ne doit PAS matcher TV1550 (manque espace)
        assert resolve_matching_folder(user_test_dir, "TV155") is None

        # TV420 doit matcher TV420 pas de photo
        res_tv420 = resolve_matching_folder(user_test_dir, "TV420")
        assert res_tv420 is not None and res_tv420.name == "TV420 pas de photo"

        # TV4 doit matcher TV4 pas de photo
        res_tv4 = resolve_matching_folder(user_test_dir, "TV4")
        assert res_tv4 is not None and res_tv4.name == "TV4 pas de photo"

        # Si on ajoute TV4 exact, il devient prioritaire sur TV4 pas de photo
        (user_test_dir / "TV4").mkdir()
        res_tv4_exact = resolve_matching_folder(user_test_dir, "TV4")
        assert res_tv4_exact is not None and res_tv4_exact.name == "TV4"

        # TV4250 doit matcher TV4250 pas de photo
        res_tv4250 = resolve_matching_folder(user_test_dir, "TV4250")
        assert res_tv4250 is not None and res_tv4250.name == "TV4250 pas de photo"

        # TV42502030 doit matcher TV42502030 pas de photo
        res_tv_long = resolve_matching_folder(user_test_dir, "TV42502030")
        assert res_tv_long is not None and res_tv_long.name == "TV42502030 pas de photo"

        # TV42505948 exact
        res_tv_exact_num = resolve_matching_folder(user_test_dir, "TV42505948")
        assert res_tv_exact_num is not None and res_tv_exact_num.name == "TV42505948"

        print("   -> OK : Règle de l'espace obligatoire après chaque préfixe validée à 100% sur TOUS les exemples !")

        print("7. Test de l'option vidéos sous-dossiers (complément jusqu'à 5 vidéos uniquement, jamais pour les images)...")
        vid_test_dir = parent / "Dossier_Videos_Test"
        vid_sub1 = vid_test_dir / "SousDossier_A"
        vid_sub2 = vid_test_dir / "SousDossier_B"
        vid_sub1.mkdir(parents=True)
        vid_sub2.mkdir(parents=True)

        # 1 image racine + 2 images sous-dossier (les images sous-dossier ne doivent JAMAIS être ajoutées aux liens)
        (vid_test_dir / "img_root1.jpg").write_bytes(b"img_r1")
        (vid_sub1 / "img_sub1.jpg").write_bytes(b"img_s1")
        (vid_sub2 / "img_sub2.jpg").write_bytes(b"img_s2")

        # 2 vidéos racine + 4 vidéos réparties dans les sous-dossiers
        (vid_test_dir / "v_root1.mp4").write_bytes(b"v_r1")
        (vid_test_dir / "v_root2.mp4").write_bytes(b"v_r2")
        (vid_sub1 / "v_sub1.mp4").write_bytes(b"v_s1")
        (vid_sub1 / "v_sub2.mp4").write_bytes(b"v_s2")
        (vid_sub2 / "v_sub3.mp4").write_bytes(b"v_s3")
        (vid_sub2 / "v_sub4.mp4").write_bytes(b"v_s4")

        uploader_vid = B2UploaderService("k", "a", "b")
        uploader_vid.bucket = FakeB2Bucket()

        # 7a) Option désactivée : uniquement les 2 vidéos racine
        imgs_off, vids_off, _, _, _, _ = uploader_vid.upload_folder(vid_test_dir, include_subfolder_videos=False)
        assert len(imgs_off) == 1 and imgs_off[0].endswith("img_root1.jpg")
        assert len(vids_off) == 2
        assert vids_off[0].endswith("v_root1.mp4") and vids_off[1].endswith("v_root2.mp4")

        # 7b) Option activée : les 2 vidéos racine en priorité + 3 vidéos des sous-dossiers = quota de 5 atteint
        #     Les images restent strictement limitées à la racine (1 seule image) !
        imgs_on, vids_on, _, _, _, _ = uploader_vid.upload_folder(vid_test_dir, include_subfolder_videos=True)
        assert len(imgs_on) == 1 and imgs_on[0].endswith("img_root1.jpg"), (
            "Les images des sous-dossiers ne doivent JAMAIS être ajoutées aux liens !"
        )
        assert len(vids_on) == 5, f"Attendu 5 vidéos, obtenu {len(vids_on)}"
        assert vids_on[0].endswith("v_root1.mp4")
        assert vids_on[1].endswith("v_root2.mp4")
        assert vids_on[2].endswith("SousDossier_A/v_sub1.mp4")
        assert vids_on[3].endswith("SousDossier_A/v_sub2.mp4")
        assert vids_on[4].endswith("SousDossier_B/v_sub3.mp4")

        # 7c) Si le dossier principal a déjà >= 5 vidéos, aucune vidéo de sous-dossier ne doit être ajoutée
        (vid_test_dir / "v_root3.mp4").write_bytes(b"v_r3")
        (vid_test_dir / "v_root4.mp4").write_bytes(b"v_r4")
        (vid_test_dir / "v_root5.mp4").write_bytes(b"v_r5")
        (vid_test_dir / "v_root6.mp4").write_bytes(b"v_r6")
        _, vids_full_root, _, _, _, _ = uploader_vid.upload_folder(vid_test_dir, include_subfolder_videos=True)
        assert len(vids_full_root) == 5
        assert all("SousDossier" not in u for u in vids_full_root), (
            "Si le quota de 5 vidéos est atteint à la racine, aucun lien de sous-dossier ne doit être pris !"
        )

        # 7d) Si le dossier principal n'a 0 vidéo mais des vidéos dans les sous-dossiers
        vid_only_sub_dir = parent / "Dossier_Videos_SousDossiers_Seuls"
        (vid_only_sub_dir / "Clips").mkdir(parents=True)
        (vid_only_sub_dir / "Clips" / "clip1.mp4").write_bytes(b"c1")
        (vid_only_sub_dir / "Clips" / "clip2.mov").write_bytes(b"c2")
        _, vids_sub_only, _, _, _, _ = uploader_vid.upload_folder(vid_only_sub_dir, include_subfolder_videos=True)
        assert len(vids_sub_only) == 2
        assert vids_sub_only[0].endswith("Clips/clip1.mp4") and vids_sub_only[1].endswith("Clips/clip2.mov")
        print("   -> OK : Complément des 5 liens vidéos depuis les sous-dossiers validé à 100% (uniquement pour les vidéos) !")

        print("8. Test du 2e bucket WebP 'camerounmaison-images' (uniquement les 10 premières images racine en 3 tailles : 400px, 800px, 1600px)...")
        webp_test_dir = parent / "TV_888 - Villa Bastos"
        webp_sub = webp_test_dir / "Interieur"
        webp_sub.mkdir(parents=True)

        # Génère une photo réaliste haute résolution avec détails/textures
        def _make_sample_photo(target: Path, w: int = 2400, h: int = 1600, seed: int = 42) -> None:
            rng = random.Random(seed)
            img = Image.new("RGB", (w, h), (180, 200, 220))
            draw = ImageDraw.Draw(img)
            for _ in range(450):
                x0 = rng.randint(0, w - 40)
                y0 = rng.randint(0, h - 40)
                x1 = x0 + rng.randint(20, 260)
                y1 = y0 + rng.randint(20, 260)
                color = (rng.randint(20, 240), rng.randint(20, 240), rng.randint(20, 240))
                draw.rectangle([x0, y0, min(x1, w), min(y1, h)], fill=color)
            img.save(target, format="JPEG", quality=92)

        # 12 images à la racine (seules les 10 premières : photo_1 .. photo_10 doivent être converties en WebP)
        for i in range(1, 13):
            w_dim, h_dim = (1600, 2400) if i == 2 else (2400, 1600)
            _make_sample_photo(webp_test_dir / f"photo_{i}.jpg", w_dim, h_dim, seed=40 + i)

        # 1 image en sous-dossier (NE DOIT PAS être convertie en WebP ni mise dans la colonne camerounmaison-images)
        photo_sub = webp_sub / "salon.png"
        _make_sample_photo(photo_sub, 1600, 2400, seed=99)
        (webp_test_dir / "visite.mp4").write_bytes(b"fake_video_data")
        (webp_test_dir / "notes.txt").write_bytes(b"fake_doc_data")

        primary_bucket = FakeB2Bucket("Toutes-les-photos-CM")
        webp_bucket = FakeB2Bucket("camerounmaison-images")

        uploader_dual = B2UploaderService(
            "k",
            "a",
            "Toutes-les-photos-CM",
            webp_bucket_name="camerounmaison-images",
        )
        uploader_dual.bucket = primary_bucket
        uploader_dual.webp_bucket = webp_bucket

        imgs_dual, vids_dual, webps_dual, total_dual, _, state_dual = uploader_dual.upload_folder(webp_test_dir)
        assert state_dual == "created"
        assert len(imgs_dual) == 10
        assert len(vids_dual) == 1
        assert len(webps_dual) == 31, f"Attendu 31 liens (30 WebP + 1er JPEG), obtenu {len(webps_dual)}"
        assert total_dual == 15  # 12 photos racine + 1 photo sous-dossier + 1 vidéo + 1 doc

        # Vérification de l'écriture dans la colonne Excel 'camerounmaison-image' (juste après 'Statut')
        # puis des 10 premières images JPEG (_1200.jpg) dans les 10 colonnes suivantes (Image_1..Image_10)
        excel_webp_path = parent / "test_camerounmaison_image.xlsx"
        ExcelManager.create_source_from_directory(str(excel_webp_path), str(parent))
        wb_tpl = openpyxl.load_workbook(excel_webp_path)
        ws_tpl = wb_tpl.active
        assert ws_tpl.cell(row=1, column=1).value == "Dossier"
        assert ws_tpl.cell(row=1, column=2).value == "Statut"
        assert ws_tpl.cell(row=1, column=3).value == "camerounmaison-image"
        assert ws_tpl.cell(row=1, column=4).value == "Image_1"
        wb_tpl.close()

        ExcelManager.update_row_links(
            excel_path=str(excel_webp_path),
            row_index=2,
            dossier_name="TV_888 - Villa Bastos",
            image_links=imgs_dual,
            video_links=vids_dual,
            status="Terminé",
            webp_links=webps_dual,
        )
        wb_check = openpyxl.load_workbook(excel_webp_path)
        ws_check = wb_check.active
        col_map_check, _ = ExcelManager._ensure_columns(ws_check)
        target_r = ExcelManager._find_target_row(ws_check, col_map_check["Dossier"], 2, "TV_888 - Villa Bastos")
        cell_webp_val = ws_check.cell(row=target_r, column=col_map_check["camerounmaison-image"]).value
        jpeg_cells = [
            ws_check.cell(row=target_r, column=col_map_check[f"Image_{i}"]).value
            for i in range(1, 11)
        ]
        wb_check.close()
        assert isinstance(cell_webp_val, str)
        parts_webp = cell_webp_val.split(",")
        assert len(parts_webp) == 31, f"Attendu 31 URLs (30 WebP + 1er JPEG) séparées par virgule, obtenu {len(parts_webp)}"
        assert all(u.startswith("https://image.camerounmaison.com/") for u in parts_webp), (
            f"Toutes les URLs doivent commencer par 'https://image.camerounmaison.com/' : {parts_webp[0]}"
        )
        assert all("backblazeb2.com" not in u for u in parts_webp), (
            "Aucun préfixe Backblaze B2 ne doit rester dans la colonne 'camerounmaison-image' !"
        )
        assert parts_webp[0].endswith("photo_1_400.webp")
        assert parts_webp[1].endswith("photo_1_800.webp")
        assert parts_webp[2].endswith("photo_1_1600.webp")
        assert parts_webp[27].endswith("photo_10_400.webp")
        assert parts_webp[28].endswith("photo_10_800.webp")
        assert parts_webp[29].endswith("photo_10_1600.webp")
        assert parts_webp[30].endswith("photo_1_1200.jpg"), (
            f"La 1ère image JPEG doit être incluse dans 'camerounmaison-image' : {parts_webp[30]}"
        )
        assert all("photo_11" not in u and "photo_12" not in u and "salon" not in u for u in parts_webp), (
            "Seules les 10 premières photos racine doivent être dans 'camerounmaison-image' !"
        )

        # Vérification des 10 cellules suivantes (Image_1..Image_10) : uniquement les 10 premières images JPEG en ordre
        for idx_j, j_url in enumerate(jpeg_cells, start=1):
            assert isinstance(j_url, str) and j_url.startswith("https://image.camerounmaison.com/"), (
                f"Image_{idx_j} doit utiliser le domaine public : {j_url}"
            )
            assert j_url.endswith(f"photo_{idx_j}_1200.jpg"), (
                f"Image_{idx_j} attendu photo_{idx_j}_1200.jpg, obtenu {j_url}"
            )

        # Bucket 1 contient les 15 fichiers originaux (tout le dossier est bien sauvegardé)
        assert len(primary_bucket.files) == 15
        # Bucket 2 ('camerounmaison-images') contient UNIQUEMENT les 10 premières images racine x 4 variantes = 40 fichiers !
        assert len(webp_bucket.files) == 40, f"Attendu 40 fichiers (30 WebP + 10 JPEG), obtenu {len(webp_bucket.files)}"
        assert all(
            "photo_11" not in k and "photo_12" not in k and "salon" not in k
            for k in webp_bucket.files.keys()
        ), "Les photos 11+, et les photos de sous-dossiers ne doivent PAS être converties !"

        # Vérification stricte du Content-Type MIME sur Backblaze B2
        for k, ct in webp_bucket.content_types.items():
            if k.endswith("_1200.jpg"):
                assert ct == "image/jpeg", f"{k} doit avoir Content-Type image/jpeg, obtenu {ct}"
            elif k.endswith(".webp"):
                assert ct == "image/webp", f"{k} doit avoir Content-Type image/webp, obtenu {ct}"

        # Vérification des variantes _1200.jpg (exactement 1200x630, JPEG RGB sRGB, <= 250 Ko)
        for jpeg_k in ("TV_888 - Villa Bastos/photo_1_1200.jpg", "TV_888 - Villa Bastos/photo_2_1200.jpg"):
            assert jpeg_k in webp_bucket.files, f"Clé JPEG manquante : {jpeg_k}"
            raw_jpg = webp_bucket.payloads[jpeg_k]
            jpg_kb = len(raw_jpg) / 1024.0
            with Image.open(io.BytesIO(raw_jpg)) as j_im:
                assert j_im.format == "JPEG", f"Format attendu JPEG, obtenu {j_im.format}"
                assert j_im.mode == "RGB", f"Mode attendu RGB, obtenu {j_im.mode}"
                assert j_im.size == (1200, 630), f"{jpeg_k}: dimensions attendues 1200x630, obtenu {j_im.size}"
            assert jpg_kb <= 250 * 1.05, f"{jpeg_k}: poids {jpg_kb:.1f} Ko dépasse 250 Ko"

        expected_specs = [
            ("TV_888 - Villa Bastos/photo_1_400.webp", 400, 20),
            ("TV_888 - Villa Bastos/photo_1_800.webp", 800, 60),
            ("TV_888 - Villa Bastos/photo_1_1600.webp", 1600, 180),
            ("TV_888 - Villa Bastos/photo_2_400.webp", 400, 20),
            ("TV_888 - Villa Bastos/photo_2_800.webp", 800, 60),
            ("TV_888 - Villa Bastos/photo_2_1600.webp", 1600, 180),
        ]
        for key, expected_longest, max_kb in expected_specs:
            assert key in webp_bucket.files, f"Clé WebP manquante : {key}"
            raw_webp = webp_bucket.payloads[key]
            size_kb = len(raw_webp) / 1024.0
            with Image.open(io.BytesIO(raw_webp)) as out_im:
                assert out_im.format == "WEBP", f"Format attendu WEBP, obtenu {out_im.format}"
                assert max(out_im.size) == expected_longest, (
                    f"{key}: côté le plus grand attendu {expected_longest}px, obtenu {out_im.size}"
                )
            assert size_kb <= max_kb * 1.05, (
                f"{key}: poids {size_kb:.1f} Ko dépasse la cible max ({max_kb} Ko)"
            )

        # Vérifier aussi que les préfixes f005.backblazeb2.com/file/camerounmaison-images/ ET Toutes-les-photos-CM/ sont remplacés
        from b2_uploader import format_webp_public_url
        sample_f005 = "https://f005.backblazeb2.com/file/camerounmaison-images/TV_888 - Villa Bastos/photo_1_400.webp"
        assert format_webp_public_url(sample_f005) == (
            "https://image.camerounmaison.com/TV_888%20-%20Villa%20Bastos/photo_1_400.webp"
        )
        sample_toutes = "https://f005.backblazeb2.com/file/Toutes-les-photos-CM/TV_888 - Villa Bastos/photo_1.jpg"
        assert format_webp_public_url(sample_toutes) == (
            "https://image.camerounmaison.com/TV_888%20-%20Villa%20Bastos/photo_1.jpg"
        )
        # Vérification dans ExcelManager : une URL Toutes-les-photos-CM passée dans Image_1 est bien réécrite vers https://image.camerounmaison.com/
        ExcelManager.update_row_links(
            excel_path=str(excel_webp_path),
            row_index=2,
            dossier_name="TV_888 - Villa Bastos",
            image_links=[sample_toutes],
            video_links=vids_dual,
            status="Terminé",
            webp_links=webps_dual,
        )
        wb_rw = openpyxl.load_workbook(excel_webp_path)
        ws_rw = wb_rw.active
        cm_rw, _ = ExcelManager._ensure_columns(ws_rw)
        tr_rw = ExcelManager._find_target_row(ws_rw, cm_rw["Dossier"], 2, "TV_888 - Villa Bastos")
        assert ws_rw.cell(row=tr_rw, column=cm_rw["Image_1"]).value == (
            "https://image.camerounmaison.com/TV_888 - Villa Bastos/photo_1.jpg"
        )
        wb_rw.close()

        # 8b) Régression : une petite photo source (ex: 720x540 ou 800x600) doit aussi produire
        #     4 variantes STRICTEMENT distinctes (400px, 800px, 1600px WebP + 1200x630 JPG) !
        small_photo = parent / "petite_whatsapp_720x540.jpg"
        _make_sample_photo(small_photo, 720, 540, seed=123)
        small_variants = convert_image_to_webp_variants(small_photo)
        assert len(small_variants) == 4
        by_suffix = {v["suffix"]: v for v in small_variants}
        assert max(by_suffix["_400"]["width"], by_suffix["_400"]["height"]) == 400
        assert max(by_suffix["_800"]["width"], by_suffix["_800"]["height"]) == 800
        assert max(by_suffix["_1600"]["width"], by_suffix["_1600"]["height"]) == 1600
        assert (by_suffix["_1200"]["width"], by_suffix["_1200"]["height"]) == (1200, 630)
        assert by_suffix["_1200"]["content_type"] == "image/jpeg"
        assert by_suffix["_800"]["data"] != by_suffix["_1600"]["data"], (
            "Les variantes _800 et _1600 ne doivent JAMAIS être identiques !"
        )
        assert by_suffix["_400"]["data"] != by_suffix["_800"]["data"]

        # 8c) Auto-réparation : si _800 et _1600 avaient la même taille sur B2, upload_folder régénère _1600
        #     et si un _1200.jpg avait un mauvais Content-Type (application/octet-stream), il est ré-uploadé en image/jpeg
        k800_p1 = "TV_888 - Villa Bastos/photo_1_800.webp"
        k1600_p1 = "TV_888 - Villa Bastos/photo_1_1600.webp"
        k1200_p1 = "TV_888 - Villa Bastos/photo_1_1200.jpg"
        webp_bucket.files[k1600_p1].size = webp_bucket.files[k800_p1].size
        webp_bucket.files[k1200_p1].content_type = "application/octet-stream"
        webp_bucket.upload_calls.clear()
        _, _, _, _, _, state_repair = uploader_dual.upload_folder(webp_test_dir)
        assert state_repair == "updated"
        assert k1600_p1 in webp_bucket.upload_calls, "La variante _1600 identique à _800 doit être auto-réparée !"
        assert k1200_p1 in webp_bucket.upload_calls, "Un _1200.jpg en application/octet-stream doit être ré-uploadé !"
        assert webp_bucket.content_types[k1200_p1] == "image/jpeg", "Le Content-Type réparé doit être image/jpeg !"

        # Re-lancement sans modification : 0 nouvel upload sur les deux buckets, mais les 31 URLs + 10 JPEG sont toujours retournées
        primary_bucket.upload_calls.clear()
        webp_bucket.upload_calls.clear()
        imgs_again, _, webps_again, _, _, state_again = uploader_dual.upload_folder(webp_test_dir)
        assert state_again == "identical"
        assert len(primary_bucket.upload_calls) == 0
        assert len(webp_bucket.upload_calls) == 0
        assert len(webps_again) == 31
        assert len(imgs_again) == 10

        # Suppression de photo_1.jpg en local -> ses 4 variantes sont supprimées et photo_11.jpg entre dans le top 10 !
        (webp_test_dir / "photo_1.jpg").unlink()
        imgs_del, _, webps_del, _, _, state_del = uploader_dual.upload_folder(webp_test_dir)
        assert state_del == "updated"
        assert len(webp_bucket.files) == 40
        assert len(webps_del) == 31
        assert len(imgs_del) == 10
        assert all("photo_1_" not in k for k in webp_bucket.files.keys())
        assert "TV_888 - Villa Bastos/photo_11_400.webp" in webp_bucket.files
        assert "TV_888 - Villa Bastos/photo_11_800.webp" in webp_bucket.files
        assert "TV_888 - Villa Bastos/photo_11_1600.webp" in webp_bucket.files
        assert "TV_888 - Villa Bastos/photo_11_1200.jpg" in webp_bucket.files
        assert webps_del[-1].endswith("photo_2_1200.jpg")

        # Cas où les 3 WebP existent déjà sur B2 mais la 4ème image (_1200.jpg) n'a PAS encore été générée :
        # doit générer et envoyer UNIQUEMENT les 10 fichiers _1200.jpg manquants (Content-Type: image/jpeg) !
        for k in list(webp_bucket.files.keys()):
            if k.endswith("_1200.jpg"):
                webp_bucket.files.pop(k, None)
                webp_bucket.payloads.pop(k, None)
                webp_bucket.content_types.pop(k, None)
        primary_bucket.upload_calls.clear()
        webp_bucket.upload_calls.clear()
        imgs_only_jpg, _, webps_only_jpg, _, _, state_only_jpg = uploader_dual.upload_folder(webp_test_dir)
        assert state_only_jpg == "updated"
        assert len(primary_bucket.upload_calls) == 0, "Les originaux déjà présents ne doivent pas être re-téléversés !"
        assert len(webp_bucket.upload_calls) == 10, f"Seules les 10 images _1200.jpg manquantes doivent être générées, obtenu {len(webp_bucket.upload_calls)}"
        assert all(k.endswith("_1200.jpg") for k in webp_bucket.upload_calls)
        assert all(webp_bucket.content_types[k] == "image/jpeg" for k in webp_bucket.upload_calls)
        assert len(imgs_only_jpg) == 10 and len(webps_only_jpg) == 31

        # Cas où le dossier est déjà sur le 1er bucket mais absent du 2e bucket -> génère les 40 variantes sans re-téléverser sur le 1er bucket
        webp_bucket.files.clear()
        webp_bucket.payloads.clear()
        webp_bucket.content_types.clear()
        primary_bucket.upload_calls.clear()
        webp_bucket.upload_calls.clear()
        imgs_backfill, _, webps_backfill, _, _, state_backfill = uploader_dual.upload_folder(webp_test_dir)
        assert state_backfill == "updated"
        assert len(primary_bucket.upload_calls) == 0, "Le 1er bucket ne doit pas re-téléverser les fichiers déjà présents !"
        assert len(webp_bucket.upload_calls) == 40, "Les 40 variantes manquantes (10 photos x 4 formats) doivent être créées sur le 2e bucket !"
        assert len(webps_backfill) == 31
        assert len(imgs_backfill) == 10
        print("   -> OK : 4 variantes (400/800/1600px WebP + 1200x630 JPG image/jpeg), colonne 'camerounmaison-image' + 10 JPEG suivants validés à 100% !")

    # Mise à jour du modèle dossiers.xlsx du projet avec les colonnes complètes s'il est vide
    proj_excel = Path(__file__).resolve().parent / "dossiers.xlsx"
    if proj_excel.exists():
        ExcelManager.read_source_folders(str(proj_excel))

    print("\nTOUS LES TESTS SONT PASSÉS AVEC SUCCÈS !")


if __name__ == "__main__":
    run_tests()
