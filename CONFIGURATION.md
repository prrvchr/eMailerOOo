# Declarative Configuration Reference Guide (`eMailerOOo.xcu`)

This document describes the XML syntax used in `eMailerOOo.xcu` (defined by the `eMailerOOo.xcs` schema) to declaratively configure:
* **Local email clients** (`Clients`)
* **Webmail links** (`Urls`)
* **SASL/OAuth2 authentication tokens** (`Tokens`)
* **Email provider REST APIs** (`Providers`)

---

## 1. Parameter Transformations (`ParameterSet`)

Before executing a shell command or an HTTP request, the engine evaluates the `Parameters` node. Child nodes (e.g., `Parameter1`, `Parameter2`...) are executed **in alphabetical order**.

### `ParameterSet` Properties

| Property | Type | Description |
| :--- | :--- | :--- |
| `Name` | `xs:string` | Target variable name in the arguments dictionary (`${Name}`). |
| `Template` | `xs:string` | String template (`string.Template`) used to compose or format the variable from existing arguments. |
| `Command` | `oor:string-list` | Transformation operation applied to `arguments[Name]` (see table below). |
| `Parameters` | `set` | Recursive sub-parameters executed after the current transformation. |

### Supported Transformation Commands (`Command`)

| Method (`Command[0]`) | Arguments (`Command[1..]`) | Effect on `arguments[Name]` | XML Example (`.xcu`) |
| :--- | :--- | :--- | :--- |
| `strip` | `[chars]` | Strips leading and trailing characters (`str.strip()`). | `<value>strip &lt;&gt;</value>` |
| `lstrip` | `[chars]` | Strips leading characters (`str.lstrip()`). | `<value>lstrip /</value>` |
| `rstrip` | `[chars]` | Strips trailing characters (`str.rstrip()`). | `<value>rstrip /</value>` |
| `replace` | `old`, `new`, `[count]` | Replaces `old` with `new` (`str.replace()`). | `<value>replace = %3D</value>` |
| `encodeURI` | `[safe]` | Encodes a full URI (preserves `~@#$&()*!+=:;,?/'` by default). | `<value>encodeURI</value>` |
| `encodeURIComponent` | `[safe]` | Encodes a URI component (preserves `~()*!'` by default). | `<value>encodeURIComponent</value>` |
| `encode` | `[encoding]`, `[errors]` | Encodes a `str` into `bytes` (default: `utf-8`, `strict`). | `<value>encode</value>` |
| `decode` | `[encoding]`, `[errors]` | Decodes `bytes` into `str` (default: `utf-8`, `strict`). | `<value>decode</value>` |
| `base64` | — | Standard Base64 encoding (`base64.b64encode`). | `<value>base64</value>` |
| `base64URL` | — | URL-safe Base64 encoding (`base64.urlsafe_b64encode`). | `<value>base64URL</value>` |

> **Tip — Chaining multiple transformations:** To apply multiple operations on the same variable (for example, stripping `< >` and then URI-encoding), define `Parameter1` and `Parameter2` with the same `Name="MessageId"`.
>
> **Tip — Spaces or empty arguments:** Wrap each item of an `oor:string-list` inside `<it>...</it>` tags whenever an item contains spaces (e.g., Windows paths) or needs to be empty (`<it></it>`).

---

## 2. Email Clients and Webmails (`Clients` & `Urls`)

The `Clients` and `Urls` nodes use the `CommandSet` template.

* **`Command[0]`**: Executable name or base URL (substituted via `${Variable}`).
* **`Command[1..]`**: Command-line arguments, joined with spaces.
* **Available variables:** `${Sender}`, `${ThreadId}`, `${ForeignId}`, `${MessageId}`.

### Example: Local Client with Parameter Chaining (`Apple Mail`)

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

## 3. SASL/OAuth2 Authentication Tokens (`Tokens`)

The `Tokens` node uses the `TokenSet` template (containing a `Parameters` set) to format authentication payloads from `${UserName}` and `${AccessToken}`.

### Example: `XOAUTH2`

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

## 4. Provider REST APIs (`Providers`)

A provider entry under `Providers` (named after its domain or host, e.g., `googlemail.com`) declares:
* `Url`: API hostname (e.g., `gmail.googleapis.com`).
* `SMTP` and `IMAP` (`RequestsSet`): Each contains a `Request` node (send/upload) and an optional `SubRequest` node (fetching message headers/IDs after sending).

### `RequestSet` Structure

| Property | Type | Description |
| :--- | :--- | :--- |
| `Name` | `xs:string` | Internal action identifier (`sendMail`, `uploadMail`, `getMessageHeaders`). |
| `Method` | `xs:string` | HTTP method (`GET`, `POST`, etc.). |
| `Url` | `xs:string` | Full endpoint URL supporting `${...}` variables. |
| `Data` | `xs:string` | Binary variable name sent as raw request body (when `Arguments` is not used). |
| `Arguments` | `xs:string` | JSON configuration object (`Json`, `Query`, `Headers`, `Text`) where `"${Var}"` placeholders are substituted recursively. |
| `Parameters` | `set` | Transformations applied prior to building the HTTP request. |
| `Responses` | `set` | JSON response stream extraction rules (`ijson`). |

### JSON Response Extraction (`ResponseSet`)

The streaming `ijson` parser processes the JSON response stream into `(prefix, event, value)` tuples:
* **`Item`** (`[prefix, event]`): `ijson` path and event type (`string`, `number`, `boolean`) captured into `results[NodeName]`.
* **`Trigger`** (`[prefix, event, expected_value]`) *(optional)*: Activation condition. When set, `Item` is only captured once `Trigger` matches within the same JSON object (useful for filtering header arrays such as `name == "Message-Id"`).
* **`Collector`** (`[prefix, event, reset_value]`) *(optional)*: Resets the capture state on structural events (`end_map`, `start_map`).

#### Example: Conditional Extraction (Gmail `Message-Id` Header)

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
