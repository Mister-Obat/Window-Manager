# Règles locales et périmètre

Reprises des entrées AGENTS.md et .claude.md présentes avant synchronisation le 2026-12-14 (originaux sauvegardés hors projet). Les consignes communes nouvelles règlent la navigation; les exigences locales suivantes restent applicables.

- Avant de modifier le code, aligner la mémoire et les invariants; ancien quick-fix autorisé si évident et inférieur à 10 lignes. Une information manquante ou ambiguë appelle une proposition de mise à jour, pas une hypothèse cachée (une question maximum).
- Correctness > Verifiability > Speed > Elegance. Solutions éprouvées, maintenables, lisibles; pas d'abstraction ni d'optimisation prématurée, ni de code jouet sauf demande; supprimer le code mort dans le périmètre autorisé. Réutiliser les bibliothèques présentes; justifier toute nouvelle dépendance. Signaler les incertitudes.
- Effectuer les checks pertinents avant clôture et signaler les checks absents ou impossibles. Relire les fichiers importants avant édition et après une modification sensible. Reprendre une lecture ciblée si un résultat paraît tronqué. Pour un renommage, contrôler imports dynamiques, chaînes, références de types, exports, tests et mocks.
- Avant une commande lourde dans un IDE, lire sa configuration (.vscode/settings.json ou équivalent), vérifier interpréteur, cwd et environnement. Après crash, rediagnostiquer sans relance aveugle. Pour Python, préférer python -m aux lanceurs implicites.
- Ne pas lire les fichiers ouverts dans l'IDE sans demande explicite. Lire l'index puis les seules fiches utiles, en croisant plusieurs sources lorsque nécessaire.
- Ancienne préférence worktrees : dossier parent, projet-agent-01, projet-agent-02, etc. Elle cède aux instructions de session imposant un autre emplacement; aucun worktree créé pour cette opération documentaire.
- Toute évolution du restore est traçable dans [le suivi debug](debug/README.md). Tickets au-delà d'une session; clôture après validation utilisateur.

Cette intervention est documentaire : aucune modification du programme, des scénarios, des réglages ou des services, aucun lancement d'application ni recherche web. Cette restriction décrit l'autorisation de la mission du 2026-12-14, pas une interdiction permanente de faire évoluer le produit.
