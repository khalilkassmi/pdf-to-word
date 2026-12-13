# PDF vers Word

Application Windows qui convertit des PDF en documents Word (`.docx`) modifiables.
Les fichiers restent sur votre ordinateur : rien n'est envoyé sur Internet.

![Fenêtre de l'application](docs/fenetre.png)

## Télécharger

Prenez `PDF-vers-Word.exe` dans les [Releases](../../releases/latest). Il n'y a rien à installer.

Le fichier n'est pas signé : Windows peut afficher « éditeur inconnu » au premier lancement. Sur un
PC d'entreprise, la stratégie de sécurité peut le bloquer ; voyez alors avec votre service informatique.

## Utiliser

1. Ajoutez un ou plusieurs PDF, avec le bouton ou en les glissant dans la liste.
2. Cliquez sur **Convertir**.

Le `.docx` est créé à côté du PDF, ou dans le dossier choisi avec **Changer…**. Un fichier existant
n'est jamais écrasé : le nouveau s'appelle `nom (1).docx`.

## Moteurs

| Moteur | Utilisation |
|---|---|
| Automatique | Word s'il est installé ; le moteur intégré s'il est absent ou s'il échoue |
| Microsoft Word | Passe par le Word installé sur le PC |
| Intégré | [pdf2docx](https://github.com/ArtifexSoftware/pdf2docx), fonctionne sans Word |

Les tests du moteur intégré couvrent les tableaux (y compris les cellules fusionnées), les images, les
listes, les liens, les colonnes et les pages en paysage.

## Limites

- **PDF scannés** : refusés avec un message, car il n'y a pas d'OCR.
- **Texte arabe** : le moteur intégré mélange les mots. L'application affiche « texte arabe à vérifier ».
- **PDF protégés par mot de passe** : refusés.
- La mise en page d'un PDF complexe peut demander des retouches dans Word.

## Développer

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements-dev.txt
python main.py            # lancer
python -m pytest          # tester
.\build.ps1               # créer dist\PDF-vers-Word.exe
```

Les PDF de test sont fabriqués par `tests/make_samples.py` ; leur contenu est fictif. Un tag `v*`
poussé sur GitHub construit l'exécutable, l'essaie et publie la release.

## Licence

[AGPL-3.0](LICENSE), car l'application utilise PyMuPDF. Elle utilise aussi pdf2docx, OpenCV,
python-docx, pywin32 et tkinterdnd2, chacun sous sa propre licence.
