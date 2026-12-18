# Fiche d'intervention — 1 page

Formulaire d'intervention technique condensé sur **une seule page A4**, à partir du modèle original en 2 pages.

## Contenu

Toutes les sections de la fiche d'origine sont regroupées :

1. Informations générales (n°, date, horaires, technicien)
2. Client (société, contact, coordonnées)
3. Équipement concerné
4. Nature de l'intervention
5. Problème signalé
6. Diagnostic
7. Travaux effectués / pièces
8. Résultat et observations
9. Signatures technicien & client

Le brouillon est sauvegardé automatiquement dans le navigateur.

## Fichiers Office

Formulaires vides prêts à remplir / imprimer :

- [`public/Fiche_intervention_SAS.xlsx`](public/Fiche_intervention_SAS.xlsx) — Excel
- [`public/Fiche_intervention_SAS.docx`](public/Fiche_intervention_SAS.docx) — Word

Régénérer après modification du modèle :

```bash
pip install openpyxl python-docx Pillow
python3 scripts/generate-forms.py
```

## Lancer en local

```bash
npm install
npm run dev -- --host 127.0.0.1 --port 3847
```

Ouvrez l'URL affichée, remplissez la fiche, puis **Imprimer / PDF**. Les boutons **Excel** et **Word** téléchargent les fichiers Office.

## Build

```bash
npm run build
npm run preview -- --host 127.0.0.1 --port 3847
```
