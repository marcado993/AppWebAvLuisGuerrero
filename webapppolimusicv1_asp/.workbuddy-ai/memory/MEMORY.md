# Memoria del proyecto — PoliMusic (ASP Clásico)

## Identidad del proyecto
- **Nombre:** PoliMusic — clon de Spotify en ASP Clásico (VBScript).
- **Tecnología:** ASP Clásico puro, sin frameworks. HTML/CSS/JS vanilla en frontend.
- **Base de datos:** `BDD_PoliMusic` (Microsoft SQL Server 2025, puerto **1433** en localhost).
- **Ruta local:** `D:\appwebavanzadas\AppWebAvLuisGuerrero\webapppolimusicv1_asp`
- **URL de despliegue IIS:** `http://localhost/PoliMusic/`
- **Aplicación IIS:** creada como app dentro de "Default Web Site", AppPool `DefaultAppPool`.

## Credenciales
- **Cadena de conexión (ODBC Driver 17 for SQL Server):**
  `Driver={ODBC Driver 17 for SQL Server};Server=localhost,1433;Database=BDD_PoliMusic;Uid=usr_polimusic;Pwd=Politecnica1;TrustServerCertificate=Yes;Encrypt=No;`
- **Usuarios semilla:** `userNormal`/`12345678` (rol 0), `userAdmin`/`12345678` (rol 1).

## Diseño visual (preferencia del usuario)
- Estética **cyberpunk rojo (#FF0033) sobre negro (#05050A)**, con acentos magenta y cian.
- Efectos tipo **osu!**: anillos pulsantes, ondas de impacto al clic, scanlines CRT, glow neón.
- Tipografía corporativa **no sans / no serif**: **Orbitron** (display) + **Rajdhani** (texto).
- Reproductor global fijo abajo, sidebar de navegación, rejillas de tarjetas con tilt 3D.

## Roles
- `USER_TYPE = 0` → Usuario Normal
- `USER_TYPE = 1` → Administrador
- El tipo se resuelve desde `TBL_CATALOG` (padre `COD_CATALOG_PARENT='1'`, valores USER/ADMIN).

## Estructura de archivos
```
/includes/conexion.asp     Capa de datos ADO (AbrirConexion, Consultar, Ejecutar, Escalar, CerrarRs)
/includes/utilidades.asp   H(valor), If3(), RutaRecurso(), Numero(), FechaCorta(), Iniciales(), Truncar()
/includes/seguridad.asp    Sesión, roles, guardias ExigirSesion/ExigirAdmin, flash messages
/includes/header.asp       Sidebar + topbar. Requiere PAGINA_ACTIVA declarada ANTES.
/includes/footer.asp       Reproductor global + JS (osu effects, fetch de plays)
/css/estilos.css           Tema cyberpunk completo
/login.asp  registro.asp  logout.asp  default.asp
/index.asp  canciones.asp  artistas.asp  albumes.asp  album.asp  playlists.asp
/historial.asp  top10.asp  admin.asp  api_reproducir.asp
/web.config                MIME .mp3/.svg/.webp, defaultDocument, httpErrors
```
Páginas auxiliares: `album.asp?id=N` (tracklist), `artistas.asp?id=N` (detalle), `playlists.asp?id=N` (detalle).

## Tabla añadida a la BD
`TBL_HISTORY` (ID_HISTORY IDENTITY, ID_USER FK, ID_SONG FK, PLAY_DATE) — se crea automáticamente desde `historial.asp` si no existe.

## Trampas de ASP Clásico encontradas (¡críticas!)1. **`Option Explicit` debe ser lo primero del script fusionado.** Los includes se concatenan: si un include tiene texto/comentarios fuera de `<% %>` antes de `Option Explicit`, el include falla con error 800a0400.
2. **No existe el operador ternario `If()`.** Se implementó `If3(cond, si, no)` en `utilidades.asp`. Nunca usar `<%=If(cond,a,b)%>`.
3. **Nunca poner `<%` o `%>` dentro de un comentario VBScript** (`' Uso: <%=x%>`). Cierra el bloque prematuramente y el resto del archivo se imprime como texto.
4. **`Call Sub() : End If` no es válido.** Escribir siempre en líneas separadas.
5. **`CerrarRs` debe declararse `ByRef`** para que `Set rs = Nothing` afecte al llamador.
6. **Recordset desconectado:** usar `CursorLocation=3` + `CursorType=3` (adOpenStatic) y `Set rs.ActiveConnection = Nothing` antes de `cn.Close()`, si no, error 800a0e78.
7. **`STUFF(...FOR XML PATH(''))` falla con cursores cliente desconectados** (repite la primera fila). Reemplazado por subconsultas escalares `(SELECT TOP 1 ...)`.
8. **`IsNull(x) Or CStr(x) = ""` falla**: VBScript evalúa ambos lados del `Or`. Comprobar `IsNull` primero y salir con `Exit Function`.
9. **`Dim` duplicado entre página e include** produce error 800a0411 (Nombre redefinido). `PAGINA_ACTIVA` se declara solo en la página.
10. **Toda constante/variable nueva debe ir en el `Dim` superior.** Escribir `MI_CONST = "..."` sin declararla falla con 800a01f4 bajo `Option Explicit`.

## Pantalla `canciones.asp` (iteración 2 — CRUD + diseño propio)
- Tiene **identidad cromática propia** en un `<style>` embebido, bajo la clase contenedora `.pmc` (paleta `--pmc-rojo #FF1E4D`, `--pmc-cian #21F3E4`, `--pmc-lima #C6FF3D`, `--pmc-violeta #7B5CFF`). No usa la paleta global `.pm-*` para su estética, aunque sí reutiliza `header.asp`/`footer.asp` como armazón.
- **CRUD solo admin**, con doble control: guardia en servidor (`If Not soyAdmin` → Flash + Redirect) y render condicional (modales/botones solo se emiten al admin). El POST del usuario normal redirige con 302 sin tocar la BD.
- Acciones por POST a la misma página con `accion` = `crear` | `editar` | `eliminar`.
- La lista es una **tabla HTML real** `<table class="pmc-tabla">` (no divs), con 7 columnas y `<thead>` sticky.
- Reproducción: cada `<tr>` lleva `data-id/src/titulo/artista/portada`; el JS llama a `window.PoliMusic.cargar()` expuesto por `footer.asp`.
- Formularios de login usan los campos **`usuario`** y **`clave`** (no `username`/`password`) — importante para pruebas con curl.

## Verificación realizada
Todas las pantallas devuelven HTTP 200 con ambos roles; el flujo de login, registro (crea USER_TYPE=0 desde catálogo), incremento de PLAYS vía `api_reproducir.asp?id=N` y registro en `TBL_HISTORY` funcionan. `admin.asp` redirige con 302 a usuarios no administradores.
