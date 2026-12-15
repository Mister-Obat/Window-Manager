# Restaurer Window Manager

## Machine vierge

Windows 10/11 et Python 3.11 avec Tkinter sont requis. Python 3.11.8 et les versions de `requirements-lock.txt` sont présents sur la machine d’audit; les commandes d’import et les contrôles sans interaction sont décrits ci-dessous. Le lock fixe aussi comtypes, dépendance de uiautomation; il ne contient pas de hashes de distributions.

```powershell
git clone https://github.com/Mister-Obat/Window-Manager.git
cd Window-Manager
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-lock.txt
.\.venv\Scripts\python.exe window_manager.pyw
```

Lancer depuis la racine du dépôt. Le batch `start_manager.bat` utilise le lanceur global `pyw`; pour utiliser le venv, employer la commande explicite ci-dessus. Il n’y a ni serveur, ni base de données, ni migration, ni clé de service nécessaire. Les navigateurs et applications que vous souhaitez restaurer doivent être installés séparément; leurs exécutables et chemins peuvent changer d’une machine à l’autre.

## Réglages vierges et données privées

L’application accepte l’absence de `settings.json` et `layouts.json` : paramètres par défaut et aucun scénario. Les exemples `{}` peuvent être copiés vers ces noms **uniquement s’ils sont absents**. Les exemples ne contiennent aucun titre, URL, chemin ou nom personnel.

Ces deux fichiers sont ignorés par Git. Ils contiennent les scénarios, titres de fenêtres, URL, lignes de commande, chemins et préférences. Sauvegarder leurs versions locales séparément dans un emplacement privé, idéalement chiffré, puis les recopier à la racine d’un clone, application fermée. GitHub ne permet pas de récupérer vos scénarios personnels. Après changement d’écrans ou de chemins, vérifier le scénario ou le recréer. Aucun modèle IA ou asset externe n’est nécessaire. `logo.ico` et `screenshot.png` sont inclus.

Caches Python, environnements virtuels, journaux, fichiers système Windows et builds sont exclus et régénérables. `private-backup/` est également ignoré; ce nom ne constitue pas à lui seul une sauvegarde indépendante.

## Contrôles sans effet sur les fenêtres

```powershell
.\.venv\Scripts\python.exe -m compileall -q window_manager.pyw wm_engine devtools
.\.venv\Scripts\python.exe -c "import tkinter, win32gui, win32con, win32process, psutil, uiautomation; import wm_engine.engine"
```

Ne pas lancer les scripts de devtools comme une suite de tests : certains inspectent les fenêtres ou leur contenu. La sauvegarde collecte le contexte de fenêtres; la restauration ouvre applications/dossiers/URL et déplace les fenêtres. La validation interactive reste à réaliser volontairement sur Windows : sauvegarde/restauration, minimisation, Electron/Chromium, écran modifié et applications lentes. L’option de démarrage modifie le démarrage Windows.

## Limites documentaires

Le README annonce AGPL-3.0 mais le fichier LICENSE est absent de la source reçue; cela reste à régulariser par le propriétaire. Aucun texte de licence ni droit sur les ressources n’a été inventé pour cette sauvegarde.
