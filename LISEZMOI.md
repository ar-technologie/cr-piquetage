# CR Piquetage : mise en service

Web-app installable (PWA) pour les piqueteurs. Elle sert à :
- afficher **« Ma journée »** : l'appli lit le mail « PLANNING DES INTERVENTIONS » (Jalon) reçu la veille dans la boîte du piqueteur. Elle affiche ses interventions dans l'ordre des rendez-vous, et pour chacune : la personne qui suit le dossier (ILEF, AMENI…), un bouton « Y aller » (Google Maps), l'appel au client en un geste, la consigne et un bouton « Faire le CR ». Le bouton « Itinéraire de la journée » enchaîne tous les arrêts depuis le point de départ ;
- rattacher chaque CR à son dossier AGN. Si le lien « Ouvrir le dossier » du planning pointe vers SharePoint, le CR est déposé exactement dans ce dossier. Sinon, l'appli cherche un dossier dont le nom contient la référence AGN dans le dossier des chantiers, et le crée s'il n'existe pas ;
- choisir un autre dossier chantier, hors planning (liste lue dans SharePoint) ;
- prendre les photos **dans l'appli uniquement**. La date, l'heure, les coordonnées GPS, la précision, le n° de dossier et le nom du piqueteur sont incrustés sur l'image et inscrits dans le fichier (EXIF) ;
- ajouter une note à chaque photo, un commentaire détaillé et le contact client s'il a été récupéré ;
- envoyer le tout dans le dossier du chantier : `Dossier chantier / CR Piquetage / AAAA-MM-JJ HHhMM - Piqueteur /`
  - `REF_P01_horodatage.jpg`, `REF_P02_…` : les photos
  - `CR_REF_horodatage.pdf` : le compte rendu lisible (commentaire, contact, photos et notes)
  - `CR_REF_horodatage.json` : les données brutes (pour un futur import ou un tableau de suivi)

Elle fonctionne **sans réseau** : le CR et les photos sont gardés sur le téléphone, puis partent automatiquement au retour du réseau.

Tant que `config.js` n'est pas rempli, l'appli tourne en **mode démo** (dossiers fictifs, rien n'est envoyé). Vous pouvez donc la tester tout de suite.

---

## 1. Inscrire l'application dans Microsoft 365 (une fois, par un administrateur)

1. Ouvrez https://entra.microsoft.com, puis **Applications > Inscriptions d'applications > Nouvelle inscription**.
2. Nom : `CR Piquetage`. Types de comptes : **Comptes dans cet annuaire organisationnel uniquement**.
3. URI de redirection : plateforme **Application monopage (SPA)**, avec l'adresse exacte de l'appli, par exemple `https://cr-piquetage.votresociete.fr/` (avec la barre finale).
4. Après la création, notez l'**ID d'application (client)** et l'**ID de l'annuaire (locataire)**.
5. Sous **Autorisations d'API > Ajouter > Microsoft Graph > Autorisations déléguées**, ajoutez `User.Read`, `Mail.Read` (lecture du planning reçu par mail), `Files.ReadWrite.All` et `Sites.ReadWrite.All`.
6. Cliquez sur **Accorder un consentement d'administrateur**.

Les autorisations sont *déléguées* : chaque piqueteur ne voit et n'écrit que ce que ses droits SharePoint lui permettent déjà.

## 2. Renseigner `config.js`

```js
tenantId:   "ID de l'annuaire",
clientId:   "ID d'application",
spHost:     "votresociete.sharepoint.com",
sitePath:   "/sites/FTTH",            // l'URL du site après le nom d'hôte
library:    "Documents",              // « Documents partagés » s'appelle « Documents »
rootFolder: "Dossiers en cours",      // le dossier qui contient un sous-dossier par chantier
crSubfolder:"CR Piquetage",
planningSearch: "PLANNING DES INTERVENTIONS"   // texte présent dans le mail de planning
```

Exemple : si un chantier se trouve à `https://votresociete.sharepoint.com/sites/FTTH/Documents partagés/Dossiers en cours/FI-2026-0412`, la configuration ci-dessus est la bonne.

## 3. Héberger l'appli en HTTPS

Le HTTPS est obligatoire : sans lui, le téléphone refuse l'accès à la caméra et au GPS. Il suffit de copier le contenu du dossier tel quel. Trois possibilités :
- **Azure Static Web Apps** (offre gratuite, même compte Microsoft) : glissez le dossier dans un nouveau site statique ;
- votre **serveur web** actuel, dans un sous-dossier en HTTPS ;
- **Netlify** ou **GitHub Pages** (gratuits).

Ensuite, reportez l'adresse finale dans l'URI de redirection (étape 1.3).

## 4. Installer l'appli sur les téléphones

- **Android (Chrome)** : ouvrez l'adresse, puis menu ⋮ > **Installer l'application**.
- **iPhone (Safari)** : ouvrez l'adresse, puis bouton Partager > **Sur l'écran d'accueil**.

Au premier lancement, connectez-vous avec le compte Microsoft 365 et autorisez la **caméra** et la **localisation**.

## Bon à savoir

- **Planning** : chaque piqueteur reçoit son propre mail. Le nom affiché sur chaque intervention est celui de la personne qui suit le dossier ; il figure aussi dans le CR et dans le PDF. Sans accès au mail, le bouton « Coller un planning » permet de copier-coller le contenu du mail.
- **Le lien « Ouvrir le dossier »** : s'il mène à SharePoint, le rattachement est automatique et exact. S'il mène à Jalon, le rattachement se fait par la référence AGN.

- **Horodatage** : il vient de l'horloge du téléphone, réglée automatiquement par l'opérateur. Le fichier contient aussi l'heure fournie par le GPS (en UTC).
- **Précision GPS** : le badge passe au vert à ±15 m ou mieux, à l'orange jusqu'à ±50 m. Si le GPS ne capte pas, la photo porte la mention « GPS NON DISPONIBLE » en rouge.
- **Galerie** : le piqueteur peut aussi ajouter des photos prises avec l'appareil photo du téléphone. L'appli reprend la date et le GPS enregistrés dans la photo. Souvent, iPhone et Android retirent le GPS au moment du choix dans la galerie : l'appli inscrit alors la position du téléphone au moment de l'ajout. Ces photos portent un bandeau orange « importée de la galerie », et leur origine est indiquée dans le PDF.
- **iPhone** : iOS peut vider les données d'une web-app restée inutilisée plusieurs semaines. Il faut donc envoyer les CR le jour même, ce que l'appli fait automatiquement dès qu'il y a du réseau.
- **Mise à jour** : remplacez les fichiers sur le serveur, puis changez `VERSION` dans `sw.js`. Les téléphones prennent la nouvelle version au lancement suivant.
- **Réglages** (⚙) : permettent de tester la connexion SharePoint, de vider les CR déjà envoyés et d'ajuster la configuration sur un seul téléphone.
