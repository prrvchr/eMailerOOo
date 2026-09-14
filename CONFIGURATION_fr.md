# Guide de référence de la configuration déclarative (`eMailerOOo.xcu`)

Ce document décrit la syntaxe XML utilisée dans `eMailerOOo.xcu` (définie par le schéma `eMailerOOo.xcs`) pour déclarer de manière purement déclarative :
* Les **clients de messagerie locaux** (`Clients`)
* Les **liens webmail** (`Urls`)
* Les **mécanismes d'authentification SASL/OAuth2** (`Tokens`)
* Les **API REST des fournisseurs de messagerie** (`Providers`)

---

## 1. Transformation des paramètres (`ParameterSet`)

Avant d'exécuter une commande ou une requête HTTP, le moteur évalue le nœud `Parameters`. Les nœuds enfants (ex. `Parameter1`, `Parameter2`...) sont exécutés **par ordre alphabétique**.

### Propriétés d'un `ParameterSet`

| Propriété | Type | Description |
| :--- | :--- | :--- |
| `Name` | `xs:string` | Nom de la variable cible dans le dictionnaire d'arguments (`${Name}`). |
| `Template` | `xs:string` | Modèle de chaîne (`string.Template`) permettant de composer ou formater la variable à partir d'autres variables existantes. |
| `Command` | `oor:string-list` | Opération de transformation appliquée à `arguments[Name]` (voir tableau ci-dessous). |
| `Parameters` | `set` | Sous-paramètres récursifs exécutés après la transformation courante. |

### Commandes de transformation supportées (`Command`)

| Méthode (`Command[0]`) | Arguments (`Command[1..]`) | Effet sur `arguments[Name]` | Exemple XML (`.xcu`) |
| :--- | :--- | :--- | :--- |
| `strip` | `[chars]` | Supprime les caractères spécifiés au début et à la fin (`str.strip()`). | `<value>strip &lt;&gt;</value>` |
| `lstrip` | `[chars]` | Supprime les caractères au début (`str.lstrip()`). | `<value>lstrip /</value>` |
| `rstrip` | `[chars]` | Supprime les caractères à la fin (`str.rstrip()`). | `<value>rstrip /</value>` |
| `replace` | `old`, `new`, `[count]` | Remplace `old` par `new` (`str.replace()`). | `<value>replace = %3D</value>` |
| `encodeURI` | `[safe]` | Encode pour une URI complète (conserve `~@#$&()*!+=:;,?/'` par défaut). | `<value>encodeURI</value>` |
| `encodeURIComponent` | `[safe]` | Encode un composant d'URI (conserve `~()*!'` par défaut). | `<value>encodeURIComponent</value>` |
| `encode` | `[encoding]`, `[errors]` | Encode une chaîne `str` en `bytes` (défaut : `utf-8`, `strict`). | `<value>encode</value>` |
| `decode` | `[encoding]`, `[errors]` | Décode des `bytes` en `str` (défaut : `utf-8`, `strict`). | `<value>decode</value>` |
| `base64` | — | Encode en Base64 standard (`base64.b64encode`). | `<value>base64</value>` |
| `base64URL` | — | Encode en Base64 compatible URL (`base64.urlsafe_b64encode`). | `<value>base64URL</value>` |

> **Astuce — Chaîner plusieurs transformations :** Pour appliquer plusieurs opérations sur la même variable (par exemple nettoyer `< >` puis encoder en URI), créez `Parameter1` et `Parameter2` avec le même `Name="MessageId"`.
>
> **Astuce — Espaces ou arguments vides :** Utilisez la balise `<it>...</it>` autour de chaque élément d'une `oor:string-list` lorsque l'un d'eux contient des espaces (ex. chemin Windows) ou doit être vide (`<it></it>`).

---

## 2. Clients de messagerie et Webmails (`Clients` & `Urls`)

Les nœuds `Clients` et `Urls` utilisent le modèle `CommandSet`.

* **`Command[0]`** : Exécutable ou URL de base (substitué via `${Variable}`).
* **`Command[1..]`** : Arguments passés à la ligne de commande, joints par un espace.
* **Variables disponibles :** `${Sender}`, `${ThreadId}`, `${ForeignId}`, `${MessageId}`.

### Exemple : Client local avec chaînage de paramètres (`Apple Mail`)

```xml
<node oor:name="Apple Mail" oor:op="fuse">
  <prop oor:name="Command">
    <value>
      <it>open</it>
      <it>message://%3C${MessageId}%3E</it>
    </value>
  </prop>
  <node oor:name="Parameters">
    <node oor:name="Parameter1" oor:op="fuse">
      <prop oor:name="Name"><value>MessageId</value></prop>
      <prop oor:name="Command"><value>strip &lt;&gt;</value></prop>
    </node>
    <node oor:name="Parameter2" oor:op="fuse">
      <prop oor:name="Name"><value>MessageId</value></prop>
      <prop oor:name="Command"><value>encodeURIComponent</value></prop>
    </node>
  </node>
</node>
```

---

## 3. Jetons d'authentification SASL/OAuth2 (`Tokens`)

Le nœud `Tokens` utilise le modèle `TokenSet` (qui contient un ensemble `Parameters`) pour formater la charge utile d'authentification à partir des variables `${UserName}` et `${AccessToken}`.

### Exemple : `XOAUTH2`

```xml
<node oor:name="XOAUTH2" oor:op="fuse">
  <node oor:name="Parameters">
    <node oor:name="Parameter1" oor:op="fuse">
      <prop oor:name="Name"><value>UserName</value></prop>
      <prop oor:name="Command"><value>replace = =3D</value></prop>
    </node>
    <node oor:name="Parameter2" oor:op="fuse">
      <prop oor:name="Name"><value>Token</value></prop>
      <prop oor:name="Template"><value>user=${UserName}\1auth=Bearer ${AccessToken}\1\1</value></prop>
    </node>
  </node>
</node>
```

---

## 4. API REST des fournisseurs (`Providers`)

Un fournisseur dans `Providers` (nommé d'après le domaine ou l'hôte, ex. `googlemail.com`) déclare :
* `Url` : Nom d'hôte de l'API (ex. `gmail.googleapis.com`).
* `SMTP` et `IMAP` (`RequestsSet`) : Contiennent chacun un nœud `Request` (envoi/upload) et un nœud optionnel `SubRequest` (récupération des en-têtes/identifiants après envoi).

### Structure d'une requête (`RequestSet`)

| Propriété | Type | Description |
| :--- | :--- | :--- |
| `Name` | `xs:string` | Identifiant interne de l'action (`sendMail`, `uploadMail`, `getMessageHeaders`). |
| `Method` | `xs:string` | Méthode HTTP (`GET`, `POST`, etc.). |
| `Url` | `xs:string` | Endpoint complet avec variables `${...}`. |
| `Data` | `xs:string` | Nom de la variable binaire à envoyer en corps brut (si `Arguments` n'est pas utilisé). |
| `Arguments` | `xs:string` | Objet JSON de configuration de la requête HTTP (`Json`, `Query`, `Headers`, `Text`), dont les valeurs `"${Var}"` sont remplacées récursivement. |
| `Parameters` | `set` | Transformations appliquées avant construction de la requête. |
| `Responses` | `set` | Règles d'extraction sur le flux JSON de réponse (`ijson`). |

### Extraction des réponses JSON (`ResponseSet`)

Le parseur événementiel `ijson` parcourt le flux JSON de réponse en émettant des triplets `(prefix, event, value)` :
* **`Item`** (`[prefix, event]`) : Chemin `ijson` et type d'événement (`string`, `number`, `boolean`) à capturer dans `results[NomDuNoeud]`.
* **`Trigger`** (`[prefix, event, expected_value]`) *(optionnel)* : Condition d'activation. Si défini, `Item` n'est capturé que lorsque `Trigger` a été validé dans le même objet JSON (utile pour filtrer un tableau d'en-têtes comme `name == "Message-Id"`).
* **`Collector`** (`[prefix, event, reset_value]`) *(optionnel)* : Réinitialise l'état de capture lors d'un événement de structure (`end_map`, `start_map`).

#### Exemple d'extraction conditionnelle (en-tête `Message-Id` Gmail)

```xml
<node oor:name="MessageId" oor:op="fuse">
  <prop oor:name="Item">
    <value>payload.headers.item.value string</value>
  </prop>
  <prop oor:name="Trigger">
    <value>payload.headers.item.name string Message-Id</value>
  </prop>
</node>
```
