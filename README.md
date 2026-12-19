# Recherche de documents

Petit outil Windows pour retrouver les documents qui contiennent un mot, dans le nom ou dans le contenu des fichiers d'un dossier et de ses sous-dossiers.

Le tout tient en un script PowerShell avec une fenêtre. Il n'y a rien à installer.

## Fonctionnalités

- Recherche dans le **nom** et le **contenu** des fichiers, sous-dossiers compris.
- Ne tient compte **ni des accents ni des majuscules** : `elephant` trouve `Éléphant`.
- Types de fichiers au choix, avec des cases à cocher : PDF, DOCX, DOC, ODT, TXT, MD, CSV. Par défaut, seules DOCX et ODT sont cochées.
- La touche **Entrée** lance la recherche, et le bouton **Arrêter** l'interrompt.
- **Double-clic** sur un résultat pour l'ouvrir. Les `.docx`, `.odt` et `.doc` s'ouvrent dans LibreOffice, avec le mot cherché déjà sélectionné.

## Prérequis

- Windows 10 ou 11, avec Windows PowerShell 5.1, déjà présent sur ces systèmes.
- [LibreOffice](https://fr.libreoffice.org/) (facultatif), pour ouvrir les documents directement sur le mot. Sans LibreOffice, ils s'ouvrent normalement.

## Utilisation

1. Double-cliquez sur `lancer.bat`.
2. Choisissez le dossier avec **Parcourir...**.
3. Tapez le mot à chercher, cochez les types de fichiers voulus, puis appuyez sur **Entrée**.
4. Double-cliquez sur un résultat pour l'ouvrir.

### Créer un raccourci avec l'icône

Pour lancer l'outil depuis le Bureau ou la barre des tâches, créez un raccourci avec cette cible, en adaptant le chemin :

```
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "C:\chemin\vers\recherche.ps1"
```

Ensuite, dans les propriétés du raccourci, faites **Changer d'icône** et choisissez `recherche.ico`.

> **Pourquoi pas un .exe ?** Un exécutable fait avec ps2exe n'est pas signé. Le *contrôle intelligent des applications* de Windows 11 le bloque. Le raccourci vers le script, lui, fonctionne sans rien désactiver.

## Réglages

Tout se règle dans `recherche.ps1` :

| Quoi | Ligne à modifier |
|---|---|
| Types cochés au démarrage | `$typesParDefaut = @(".docx", ".odt")` |
| Taille du texte des résultats | `$liste.Font = New-Object System.Drawing.Font("Segoe UI", 12)` |

## Limites

- **PDF** : le texte est extrait de façon simple. Les PDF scannés (des images) et certains PDF aux polices particulières ne sont pas trouvés. Le double-clic ouvre le PDF normalement, sans aller au mot : faites ensuite **Ctrl+F**.
- **.doc** (ancien format Word) : la lecture est approximative et peut parfois manquer un mot.
- L'ouverture sur le mot ne sélectionne que la **première occurrence**. Pour les suivantes, faites **Ctrl+H** dans LibreOffice, puis **Suivant**.
