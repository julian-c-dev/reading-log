# Privacy policy · Política de privacidad

**Libros Leídos / Reading Log** — last updated / última actualización: 2026-12-18

*Español más abajo.*

## English

Reading Log is a desktop app that keeps a record of the books you have read. It has no user accounts, no advertising, no analytics and no telemetry. The developer receives **no data at all** from the app.

### What stays on your computer
Everything you enter (books, ratings, notes, shelves, reading progress, settings) is saved only on your computer, in the app's data folder (by default `Documents\Libros Leidos`). Excel backups are saved there too, and copied to any extra folders **you** choose in Settings (for example a Google Drive, OneDrive or Dropbox folder). The app never uploads anything to the cloud by itself: those programs sync the folder, under their own privacy policies.

The app runs a small local server that only accepts connections from this same computer (address 127.0.0.1) and only from the app's own window.

### What is sent over the internet, and only when you use it
| Feature | Sent to | What is sent |
|---|---|---|
| Searching a book in the book form, or "Fill in my library" | Open Library (openlibrary.org, run by the Internet Archive) | The title, author or ISBN being looked up |
| Book covers | Open Library (covers.openlibrary.org) | The number of the cover to download. Covers are then kept on your computer |
| Hardcover connection (optional, off unless you connect) | Hardcover (hardcover.app) | Your sign-in goes through Hardcover's own page. When you choose to send books, the titles, authors, ratings and reading status you selected |

Every request identifies the app ("LibrosLeidos" and its version). No personal identifier, name, email or device ID is sent. These services have their own privacy policies, published on their websites (archive.org for Open Library, hardcover.app for Hardcover).

If you connect Hardcover, its access key is stored only on your computer (`hardcover.json` in the data folder), is never shown in the app and is never included in backups. "Disconnect" deletes it and asks Hardcover to revoke it.

### Your control
- You can read, export (Excel or CSV) or delete all your data at any time: it is plain files in the data folder.
- Uninstalling the app does not delete your data folder, so you don't lose your library by accident. Delete the folder yourself if you want it gone.
- Internet features only run when you use them. Without an internet connection the app works normally, except book search and new covers.

### Children
The app does not collect data from anyone, including children.

### Changes and contact
Changes to this policy are published in this file, in the app's public repository: https://github.com/julian-c-dev/reading-log. Questions: open an issue there.

---

## Español

Libros Leídos es una app de escritorio para llevar el registro de los libros que has leído. No tiene cuentas de usuario, publicidad, analítica ni telemetría. El desarrollador **no recibe ningún dato** de la app.

### Lo que se queda en tu ordenador
Todo lo que escribes (libros, estrellas, notas, estanterías, progreso de lectura, ajustes) se guarda solo en tu ordenador, en la carpeta de datos de la app (por defecto `Documentos\Libros Leidos`). Las copias de seguridad en Excel también se guardan ahí y se copian a las carpetas extra que **tú** elijas en Ajustes (por ejemplo una carpeta de Google Drive, OneDrive o Dropbox). La app nunca sube nada a la nube por su cuenta: son esos programas los que sincronizan la carpeta, con sus propias políticas de privacidad.

La app usa un pequeño servidor local que solo acepta conexiones de este mismo ordenador (dirección 127.0.0.1) y solo desde la ventana de la propia app.

### Lo que se envía por internet, y solo cuando lo usas
| Función | Se envía a | Qué se envía |
|---|---|---|
| Buscar un libro en el formulario, o "Completar mi biblioteca" | Open Library (openlibrary.org, del Internet Archive) | El título, autor o ISBN que se busca |
| Portadas | Open Library (covers.openlibrary.org) | El número de la portada que se descarga. Después la portada se guarda en tu ordenador |
| Conexión con Hardcover (opcional, apagada si no conectas) | Hardcover (hardcover.app) | El inicio de sesión se hace en la página de Hardcover. Cuando eliges enviar libros, los títulos, autores, estrellas y estado de lectura que hayas seleccionado |

Cada petición identifica a la app ("LibrosLeidos" y su versión). No se envía ningún dato personal, nombre, correo ni identificador del equipo. Estos servicios tienen sus propias políticas de privacidad, publicadas en sus webs (archive.org para Open Library, hardcover.app para Hardcover).

Si conectas Hardcover, su clave de acceso se guarda solo en tu ordenador (`hardcover.json`, en la carpeta de datos), nunca se muestra en la app y nunca entra en las copias de seguridad. "Desconectar" la borra y pide a Hardcover que la anule.

### Tu control
- Puedes ver, exportar (Excel o CSV) o borrar todos tus datos cuando quieras: son archivos normales en la carpeta de datos.
- Desinstalar la app no borra tu carpeta de datos, para que no pierdas tu biblioteca por accidente. Bórrala tú si quieres eliminarla.
- Las funciones de internet solo se usan cuando las utilizas. Sin conexión la app funciona igual, salvo la búsqueda de libros y las portadas nuevas.

### Menores
La app no recoge datos de nadie, tampoco de menores.

### Cambios y contacto
Los cambios en esta política se publican en este archivo, en el repositorio público de la app: https://github.com/julian-c-dev/reading-log. Para preguntas, abre un "issue" allí.
