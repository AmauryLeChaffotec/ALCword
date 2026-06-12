# ALCword
Traitement de texte Windows (WPF / .NET 9) qui enregistre ses documents au format **`.alc`**
(texte mis en forme + images, basé sur le format XamlPackage — un fichier `.alc` est en réalité
une archive ZIP contenant le document et ses images).

## Captures d'écran

### Accueil — mise en forme du texte
![Onglet Accueil d'ALCword avec un document mis en forme](screenshots/01-accueil.png)

### Insertion — tableaux, images, symboles
![Onglet Insertion d'ALCword](screenshots/02-insertion.png)

### Création — filigrane
![Onglet Création d'ALCword avec un filigrane CONFIDENTIEL](screenshots/03-creation-filigrane.png)

### Pagination automatique
Quand le texte atteint le bas d'une feuille, une nouvelle page apparaît automatiquement,
séparée par un trait gris.

![Passage automatique à une deuxième page dans ALCword](screenshots/04-pagination.png)

## Lancer l'application

- Raccourci **ALCword** sur le Bureau, ou
- `bin\Release\net9.0-windows\ALCword.exe`, ou
- double-clic sur n'importe quel fichier `.alc` (association déclarée dans le registre,
  clé `HKCU:\Software\Classes\.alc`).

## Compiler depuis les sources

Prérequis : [.NET 9 SDK](https://dotnet.microsoft.com/download) sur Windows.

```powershell
dotnet build ALCword.csproj -c Release
```

## Fonctionnalités (par onglet)

- **Fichier** : Nouveau / Ouvrir / Enregistrer / Enregistrer sous / Imprimer
  (Ctrl+N, O, S, Maj+S, P), enregistrement automatique (interrupteur en haut à gauche)
- **Accueil** : police, taille, gras / italique / souligné / barré, indice et exposant,
  couleurs et surlignage, alignements, listes, retraits, interligne,
  styles Normal / Titre 1 / Titre 2, rechercher et remplacer
- **Insertion** : tableaux, images (incorporées dans le `.alc`), liens hypertexte,
  symboles (€ © → ★ …), date et heure
- **Création** : couleur de page, thèmes (police + couleur des titres du document),
  filigrane (BROUILLON, CONFIDENTIEL, texte libre — imprimé avec le document)
- **Mise en page** : marges, orientation portrait / paysage, taille du papier
  (A4, A5, Lettre US, Légal US)
- **Références** : table des matières générée depuis les styles Titre 1 / Titre 2
  (avec numéros de page), notes de bas de page numérotées
- **Publipostage** : destinataires depuis un fichier CSV, insertion de champs «Nom»…,
  fusion = un document `.alc` créé par destinataire
- **Révision** : correcteur orthographique français, statistiques, rechercher / remplacer
- **Affichage** : zoom (100 %, largeur de page, une page, curseur ou Ctrl + molette),
  plein écran (Échap pour quitter)
- **Aide** : guide d'utilisation complet, à propos

## Pagination

Dès que le texte dépasse le bas d'une page, une nouvelle page s'ajoute automatiquement
(ligne de séparation à l'écran, vraies pages séparées à l'impression).

Divers : annuler / rétablir, compteur de mots, glisser-déposer d'un fichier `.alc`
sur la fenêtre pour l'ouvrir.
