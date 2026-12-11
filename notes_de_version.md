# Version 1.4.26

- Entrées : l'OM signé renvoyé par une partie (photo ou scan, ex. « ordre de mission.jpg ») est pris en compte. Si Tesseract est installé (gratuit, sur le PC), il est lu automatiquement : nom du soussigné, C/O (administrateur) et adresse. Les noms du bureau sont toujours écartés.
- Contrôle du dossier : nouvelle ligne « OM signé (photo) ». ☑ quand il a été lu, ⚠ quand il n'a pas pu l'être (Tesseract absent), avec un rappel de le vérifier à l'écran. Pour chaque partie, le contrôle rappelle ce que disent tous ses OM (PDF du bureau et OM signé).
