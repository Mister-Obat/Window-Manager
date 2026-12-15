# Tech Stack Justification: Window Manager

## Runtime
- Python 3.11 (`pythonw` en usage desktop).
- UI via `tkinter` / `ttk`.

## Intégrations système
- `pywin32` (`win32gui`, `win32con`, `win32process`) pour enum/placement des fenêtres.
- `ctypes` + DWM API pour états cloaked / titlebar.
- `psutil` pour métadonnées process (`cmdline`, `cwd`, exe).

## Moteur applicatif
- Architecture modulaire `wm_engine/`:
  - `scanner`: découverte et collecte de fenêtres.
  - `matcher`: scoring/matching entre sauvegardé et courant.
  - `restorer`: lancement + placement + orchestration.
  - `storage` / `settings`: persistance JSON.
  - `automation`: extraction URL navigateur / path Explorer.

## Persistance
- `layouts.json`: scénarios sauvegardés (`windows` + `settings`).
- `settings.json`: paramètres globaux et slots UI.

## Contraintes techniques
- API Win32 non transactionnelle: nécessiter retries et timings courts.
- Certaines apps (Electron/Chromium) ont un cycle de rendu fragile après `SW_RESTORE` + repaint forcé.

## Statut des sources

Architecture recoupée le 2026-12-14 avec [engine.py](../wm_engine/engine.py), [requirements.txt](../requirements.txt) et [window_manager.pyw](../window_manager.pyw). Python 3.11 est une recommandation du README, pas une version imposée ni un environnement installé attesté. Voir [exploitation](exploitation.md) pour les effets, contrôles et limites de vérification.
