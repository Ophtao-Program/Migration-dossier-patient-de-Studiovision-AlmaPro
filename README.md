# StudioVision → AlmaPro → DMP

Export d'un dossier patient de StudioVision vers AlmaPro,  
puis envoi sur le DMP (Dossier Médical Partagé).

---

## Structure du projet

```
sv2alma/
├── studiovision_vers_almapro.py   ← script principal (CLI)
├── sv_reader.py                   ← lecture de PUBLIC.MDB + COM
├── alma_xml.py                    ← générateur XML AlmaPro v3.2+
├── requirements.txt
└── README.md                      ← ce fichier
```

---

## Prérequis (à installer une seule fois sur le poste client)

```powershell
pip install pyodbc pywin32
```

Puis installer le pilote ODBC Access 64 bits :  
https://www.microsoft.com/en-us/download/details.aspx?id=54920

---

## Configuration

Ouvrez `studiovision_vers_almapro.py` et ajustez les 3 constantes en haut :

```python
DEFAULT_MDB    = r"C:\StudioVision\PUBLIC.MDB"      # chemin vers PUBLIC.MDB
DEFAULT_PHOTOS = r"C:\StudioVision\Photos"           # racine dossiers photos
DEFAULT_DEST   = r"\\DESKTOP-MQKMFAQ\Users\Public\Documents\import"
```

---

## Utilisation

### Mode recommandé — fiche ouverte dans StudioVision

Ouvrez la fiche du patient dans StudioVision, puis :

```powershell
python studiovision_vers_almapro.py --auto
```

Le script lit automatiquement le nom, prénom et code du patient depuis
le formulaire Access ouvert.

### Mode manuel — nom + prénom

```powershell
python studiovision_vers_almapro.py --nom DUPONT --prenom Marie
```

Si plusieurs patients correspondent, le script affiche les correspondances
et vous demande de choisir.

### Mode manuel — code patient

```powershell
python studiovision_vers_almapro.py --code 12345
```

Le code StudioVision est plus fiable que le nom car il est unique.

### Mode interactif

```powershell
python studiovision_vers_almapro.py
```

Le script pose les questions.

### Diagnostic du schéma PUBLIC.MDB

```powershell
python studiovision_vers_almapro.py --schema
```

Affiche toutes les tables et colonnes de PUBLIC.MDB — utile si la structure
de votre installation diffère.

---

## Ce que fait le script

1. **Lit la fiche patient** — via COM (fiche ouverte) ou via ODBC (recherche)
2. **Extrait les données complètes** :
   - Identité (nom, prénom, DDN, adresse, téléphone, NIR…)
   - Consultations avec texte clinique (réfraction, motif, ordonnances…)
   - Antécédents et allergies
   - Tous les fichiers du dossier patient (images, OCT, PDF…)
3. **Génère le XML** au format AlmaPro v3.2+ (iso-8859-1, dates jj/mm/aaaa)
4. **Copie le dossier** vers le partage réseau du serveur :
   `\\DESKTOP-MQKMFAQ\Users\Public\Documents\import\`
   ```
   import/
       1.xml
       docext/
           photo1.jpg
           oct1.tif
           ...
   ```

---

## Import dans AlmaPro (sur le serveur)

Après que le script a terminé :

1. Ouvrez AlmaPro sur le **poste serveur**
2. Écran sélection patient → bouton **Import**
3. → **"Importer des dossiers AlmaPro"**
4. Chemin : `\\DESKTOP-MQKMFAQ\Users\Public\Documents\import`
5. Cochez le patient → **"Importer les dossiers cochés"**

> ⚠️ L'import AlmaPro crée **toujours un nouveau dossier**.
> Il ne fusionne pas avec un dossier existant.
> Vérifiez qu'il n'existe pas déjà avant d'importer.

---

## Feuille de route — de StudioVision au DMP

### Étape actuelle ✅
Export manuel patient par patient : `studiovision_vers_almapro.py`

### Étape suivante — Automatisation depuis AlmaPro

Une fois le patient importé dans AlmaPro, l'envoi au DMP se fait depuis
AlmaPro directement (module DMP intégré). Le flux complet est :

```
StudioVision → [ce script] → AlmaPro → [bouton DMP dans AlmaPro] → DMP
```

Le module DMP d'AlmaPro gère lui-même l'authentification INS, la création
du volet de synthèse et l'envoi CDA HL7.

### Améliorations prioritaires suggérées

**1. Mode batch** — exporter plusieurs patients à la fois

```python
# À ajouter dans studiovision_vers_almapro.py
python studiovision_vers_almapro.py --batch "DUPONT;MARTIN;LEGRAND"
```

**2. Déduplication** — vérifier avant d'importer si le patient existe déjà  
dans ibdata1 (MySQL AlmaPro) pour éviter les doublons.
Le script `generer_xml_import_almapro.py` contient déjà cette logique.

**3. Interface graphique simple** — un petit formulaire Windows (tkinter)
pour l'équipe médicale, sans ligne de commande :

```
┌──────────────────────────────────────┐
│  Export StudioVision → AlmaPro       │
│                                      │
│  Patient ouvert dans StudioVision :  │
│  DUPONT Marie (DDN 12/03/1965)       │
│                                      │
│  [  Exporter ce patient vers AlmaPro ] │
│                                      │
│  ✓ 1.xml créé  (3 consultations,     │
│    12 documents copiés)              │
└──────────────────────────────────────┘
```

**4. Raccourci bureau** — lancer d'un clic depuis le bureau :

```powershell
# Créer le raccourci (PowerShell)
$WshShell = New-Object -comObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut("$Home\Desktop\Export vers AlmaPro.lnk")
$Shortcut.TargetPath = "python"
$Shortcut.Arguments  = "C:\sv2alma\studiovision_vers_almapro.py --auto"
$Shortcut.WorkingDirectory = "C:\sv2alma"
$Shortcut.Save()
```

**5. Log d'activité** — tracer qui a exporté quoi et quand,
pour la traçabilité réglementaire (RGPD / HDS).
