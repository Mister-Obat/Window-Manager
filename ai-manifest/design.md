# Design Notes: Window Manager

## Principes UI
- Interface simple orientée actions: sauvegarder, restaurer, options.
- Feedback utilisateur immédiat via logs d'étapes (`Logger`).
- Le terminal de logs doit distinguer visuellement les niveaux (`info`, `warn`, `error`, `success`, `debug`) et éviter les doublons visibles inutiles.
- Thème sombre uniforme.

## Principes UX
- Priorité à la fiabilité perçue: chaque phase de restauration est visible.
- Tolérance aux apps lentes: waits/retries plutôt que fail rapide.
- Éviter les effets visuels indésirables pendant scan/restauration (peek minimal).

## Règles d'évolution
- Préférer patchs localisés dans `scanner`/`matcher`/`restorer` plutôt que refonte globale.
- Toute nouvelle heuristique doit être désactivable par contexte si risque de régression.

## Provenance et contrôle

Principes conservés de la mémoire antérieure; le code UI [window_manager.pyw](../window_manager.pyw) expose les méthodes de tags de logs et de suppression des doublons. Leur présence a été observée le 2026-12-14, sans validation visuelle. Les critères UX restent des exigences; le ticket DBG-20260324-03 reste en monitoring.
