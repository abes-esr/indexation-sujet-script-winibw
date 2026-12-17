# 🤖 Module d'Indexation Automatique RAMEAU pour WinIBW

Ce projet fournit un ensemble de scripts VBScript / JavaScript permettant d'intégrer le service de suggestions de sujet IA du **Hub IdRef (ABES)** directement dans le client de catalogage **WinIBW**.

Il permet aux catalogueurs d'extraire automatiquement les métadonnées d'une notice Unimarc en cours de saisie, d'interroger le moteur d'indexation sujet basé sur l'IA (modèles _Victor_ / LLM), et de récupérer les propositions de vedettes **RAMEAU** soit dans le navigateur web, soit directement injectées dans la notice WinIBW.

---

## 📌 Sommaire

- [Fonctionnalités](#-fonctionnalités)
- [Architecture & Flux de Données](#-architecture--flux-de-données)
- [Fonctions du Script](#-fonctions-du-script)
- [Sécurité & Bonnes Pratiques](#-sécurité--bonnes-pratiques)
- [Installation & Configuration](#-installation--configuration)
- [Utilisation](#-utilisation)
- [Prérequis Techniques](#-prérequis-techniques)

---

## ✨ Fonctionnalités

1. **Extraction automatique Unimarc :**
   - Récupération du PPN (`P3GPP`) et du Login de l'indexeur (`P3GUL`).
   - Extraction des zones de titre : `200 $a` (titre propre), `200 $e` (complément de titre), `200 $i` (titre de partie).
   - Récupération du résumé à partir du texte actuellement sélectionné à l'écran.

2. **Nettoyage automatique des zones RAMEAU :**
   - La fonction `NettoyageRameau` assainit les zones `606` existantes en supprimant les sous-zones `$a` et `$x` redondantes lorsqu'un identifiant d'autorité `$3` est présent.
   - Elle traite aussi les lignes sans `606` qui commencent par `$3` (concepts à employer uniquement en subdivision).

3. **Double mode d'interrogation du Hub IdRef :**
   - **Mode Navigateur (`AssistantRameauNavigateur`) :** Ouvre la réponse structurée en HTML dans le navigateur par défaut du poste.
   - **Mode Intégré (`AssistantRameau`) :** Effectue une requête HTTP en arrière-plan et insère directement les propositions sous forme de texte au bas de la notice dans WinIBW. En cas d'erreur ou d'absence de suggestion, un message s'affiche et la notice n'est pas modifiée.

---

## 🏗 Architecture & Flux de Données

```
┌─────────────────────────┐          ┌──────────────────────────────────┐
│   Notice WinIBW         │          │  API Indexation sujet (ABES)     │
│   (Sudoc / Unimarc)     │          │ https://indexation-sujet.sudoc.fr│
└────────────┬────────────┘          └────────────────┬─────────────────┘
             │                                        │
             │  1. Extraction (PPN, Agent, Titre)     │
             │  2. Encodage UTF-8 des paramètres      │
             ├───────────────────────────────────────►│
             │     Requête HTTPS GET                  │
             │                                        │
             │  3. Retour des propositions RAMEAU     │
             │◄───────────────────────────────────────┤
             │                                        │
             │  4. Insertion du résultat              │
             ▼                                        │
   Notice enrichie / IHM
```

---

## 🛠 Fonctions du Script

| Fonction / Procédure            | Description                                                                                                                       |
| :------------------------------ | :-------------------------------------------------------------------------------------------------------------------------------- |
| `NettoyageRameau()`             | Supprime les `$a` et `$x` des zones `606`, et des lignes sans `606` commençant par `$3`, lorsqu'elles comportent un `$3`.         |
| `AssistantRameauNavigateur()`   | Ouvre les suggestions dans le navigateur web par défaut. Un résumé trop long pour une adresse web est raccourci, avec un message. |
| `AssistantRameau()`             | Appelle l'API et insère les suggestions au bas de la notice, ou affiche un message s'il n'y en a pas.                             |
| `indexationSujetconstruitURL()` | Fonction interne : construit l'adresse d'appel à l'API (PPN, agent, titre, résumé), commune aux deux assistants.                  |
| `indexationSujetappelleAPI()`   | Fonction interne : appelle l'API et renvoie les suggestions, ou un message expliquant pourquoi il n'y en a pas.                   |
| `indexationSujetgetTagDollar()` | Fonction interne : extrait une sous-zone (ex : `$a`) d'une zone Unimarc (ex : `200`).                                             |
| `indexationSujetjoindre()`      | Fonction interne : assemble les morceaux du titre avec une ponctuation correcte.                                                  |
| `indexationSujetencodeURL1()`   | Fonction interne : encode un texte en UTF-8 pour le passer dans une adresse web.                                                  |
| `indexationSujetLetitbe()`      | Procédure vide qui contourne un bug de WinIBW. À conserver lors du copier-coller.                                                 |

---

## 🔒 Sécurité & Bonnes Pratiques

- **Transport chiffré (HTTPS) :** Les échanges avec l'API ABES passent par `https://indexation-sujet.sudoc.fr`.
- **Encodage des paramètres :** Le titre, le résumé, le PPN et l'agent sont encodés en UTF-8. Les accents, apostrophes, `&`, guillemets, anti-slashs et retours à la ligne ne bloquent pas l'appel.
- **Notice protégée en cas d'erreur :** Seule une réponse contenant des suggestions (au moins un `$3`) est insérée dans la notice. Une erreur réseau, une erreur du serveur ou un refus d'accès s'affiche dans une fenêtre, sans modifier la notice.
- **Appel synchrone :** `AssistantRameau` utilise `Microsoft.XMLHTTP`. WinIBW reste figé pendant les quelques secondes que dure l'appel.

---

## 💻 Installation & Configuration

### 1. Intégration dans WinIBW

1. Ouvrez **WinIBW**.
2. Accédez à la gestion des scripts VBA / VBScript (ex: `Option -> Macros / Scripts`).
3. Copiez-collez le contenu du script dans le fichier de macros utilisateur ou système (ex: `winibw.vbs` ou fichier de fonctions de l'établissement). Prenez tout, du commentaire `DEBUT DU SCRIPT` au commentaire `FIN DU SCRIPT`. Copiez bien le contenu et non le fichier : il est en UTF-8, et les accents des messages seraient mal affichés.

### 2. Variables de paramétrage

Deux variables peuvent être ajustées au début du script :

```vb
indexationSujetresultCount = "6" ' Nombre de résultats renvoyés par chaque modèle IA
indexationSujeturlMax = 2000     ' Longueur maximale de l'adresse ouverte dans le navigateur
```

Windows coupe les adresses au-delà de 2083 caractères : ne dépassez pas cette valeur pour `indexationSujeturlMax`.

### 3. Version et règles de nommage

- Le numéro de version figure dans les commentaires `DEBUT DU SCRIPT` et `FIN DU SCRIPT` : modifiez les deux à chaque nouvelle version.
- WinIBW range les procédures par ordre alphabétique quand il enregistre les macros. Sur un poste, fiez-vous au commentaire de début pour connaître la version installée.
- Les variables et les fonctions internes portent le préfixe `indexationSujet`, pour ne pas entrer en conflit avec les autres macros WinIBW du poste.

---

## 🚀 Utilisation

1. En cours de catalogage dans WinIBW, ouvrez la notice à indexer.
2. (Optionnel) **Sélectionnez à la souris** la portion de texte faisant office de résumé dans la notice.
3. Lancez la macro de votre choix :
   - **Par le navigateur :** Exécutez `AssistantRameauNavigateur`. Une page Web s'ouvrira avec les concepts RAMEAU suggérés.
   - **Directement dans WinIBW :** Exécutez `AssistantRameau`. Après quelques secondes, le résultat sera ajouté au bas de votre notice :
     ```text
     ... Suggestions :
     606 ##$3027230139$aCompositeurs$2rameau
     606 ##$3027294412$aInstruments de musique$2rameau
     $3028646525$xDéveloppement$2rameau
     ```
4. Gardez les suggestions utiles, puis exécutez `NettoyageRameau` pour ne conserver que les identifiants `$3` :
   ```text
   606 ##$3027230139$2rameau
   606 ##$3027294412$2rameau
   $3028646525$2rameau
   ```

Si la notice n'est pas en modification, la macro l'ouvre en modification : il faut alors la relancer.

---

## 📋 Prérequis Techniques

- **Poste client :** Windows 10 / 11 avec le logiciel **WinIBW 3.x** installé.
- **Composants Windows :** `MSScriptControl.ScriptControl` et `Microsoft.XMLHTTP`.
- **Réseau :** Accès HTTPS vers `indexation-sujet.sudoc.fr` (Port 443 autorisé sur le pare-feu).
