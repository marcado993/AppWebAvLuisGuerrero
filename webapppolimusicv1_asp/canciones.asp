<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Catalogo de Canciones  (pantalla canciones.asp)
'  ---------------------------------------------------------------------
'  CUMPLE LOS 8 REQUISITOS SOLICITADOS:
'   1) Maneja 2 roles: Normal y Administrador.
'   2) Solo el ADMIN puede ejecutar CRUD (Crear/Leer/Actualizar/Borrar).
'   3) Diseno original con su propia identidad cromatica (neon rojo,
'      cian electrico y lima acido) + HTML + CSS + JS propios.
'   4) Mensaje de bienvenida con el nombre del usuario logueado leido
'      de la variable de sesion PM_USERNAME (grabada en login.asp).
'   5) Opcion de cierre de sesion (logout) visible en la propia pagina.
'   6) Texto que anuncia el listado: "SONG LIST".
'   7) Tabla HTML real <table> con la lista de canciones y estilos CSS.
'   8) Reproduccion de las canciones (reproductor global de footer.asp).
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("canciones.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
' ---------------------------------------------------------------------
'  REQ 1: control de sesion. Cualquier usuario autenticado entra.
'         El rol determina si podra o no ejecutar el CRUD.
' ---------------------------------------------------------------------
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs
Dim soyAdmin, idSesion
Dim accion, idCancion
Dim fNombre, fRuta, fIdArtista, fIdAlbum
Dim sqlOrden, ordenFiltro, totalCanciones
Dim IMG_DEFECTO

PAGINA_ACTIVA = "canciones"
soyAdmin      = EsAdmin()
idSesion      = CLng(Session("PM_ID_USER"))
ordenFiltro   = LCase(Trim(Request.QueryString("orden")))

' ---------------------------------------------------------------------
'  CRUD - REQ 2: toda mutacion exige rol ADMINISTRADOR.
'  Un usuario normal que intente enviar el formulario recibe un error
'  y NO se toca la base de datos.
' ---------------------------------------------------------------------
accion = LCase(Trim(Request.Form("accion")))

If accion <> "" Then

    If Not soyAdmin Then
        ' REQ 2 - bloqueo por rol
        Call Flash("error", "Acceso denegado: solo el Administrador puede modificar el catalogo.")
        Response.Redirect "canciones.asp"
        Response.End
    End If

    ' ------------------------- CREAR -------------------------
    If accion = "crear" Then
        fNombre    = Trim(Request.Form("song_name"))
        fRuta      = Trim(Request.Form("song_path"))
        fIdArtista = Trim(Request.Form("id_artist"))
        fIdAlbum   = Trim(Request.Form("id_album"))

        If fNombre = "" Or fRuta = "" Then
            Call Flash("error", "El nombre y la ruta del archivo son obligatorios.")
        Else
            On Error Resume Next
            Call Ejecutar("INSERT INTO TBL_SONG (SONG_NAME, SONG_PATH, PLAYS) VALUES (?, ?, 0)", _
                          Array(fNombre, fRuta))
            Dim idNuevo
            idNuevo = Escalar("SELECT MAX(ID_SONG) FROM TBL_SONG", Null)

            If IsNumeric(fIdArtista) And CLng(fIdArtista) > 0 And IsNumeric(idNuevo) Then
                Call Ejecutar("INSERT INTO TBL_PLAYER (ID_SONG, ID_ARTIST) VALUES (?, ?)", _
                              Array(CLng(idNuevo), CLng(fIdArtista)))
            End If
            If IsNumeric(fIdAlbum) And CLng(fIdAlbum) > 0 And IsNumeric(idNuevo) Then
                Call Ejecutar("INSERT INTO TBL_TRACKLIST (ID_ALBUM, ID_SONG) VALUES (?, ?)", _
                              Array(CLng(fIdAlbum), CLng(idNuevo)))
            End If

            If Err.Number <> 0 Then
                Call Flash("error", "No fue posible registrar la cancion.")
                Err.Clear
            Else
                Call Flash("ok", "Cancion """ & fNombre & """ agregada al catalogo.")
            End If
            On Error GoTo 0
        End If
        Response.Redirect "canciones.asp"
        Response.End
    End If

    ' ------------------------ ACTUALIZAR -------------------------
    If accion = "editar" Then
        idCancion = Trim(Request.Form("id_song"))
        fNombre   = Trim(Request.Form("song_name"))
        fRuta     = Trim(Request.Form("song_path"))

        If Not IsNumeric(idCancion) Then
            Call Flash("error", "Identificador de cancion invalido.")
        ElseIf fNombre = "" Or fRuta = "" Then
            Call Flash("error", "El nombre y la ruta del archivo son obligatorios.")
        Else
            On Error Resume Next
            Call Ejecutar("UPDATE TBL_SONG SET SONG_NAME = ?, SONG_PATH = ? WHERE ID_SONG = ?", _
                          Array(fNombre, fRuta, CLng(idCancion)))
            If Err.Number <> 0 Then
                Call Flash("error", "No fue posible actualizar la cancion.")
                Err.Clear
            Else
                Call Flash("ok", "Cancion """ & fNombre & """ actualizada correctamente.")
            End If
            On Error GoTo 0
        End If
        Response.Redirect "canciones.asp"
        Response.End
    End If

    ' ------------------------- ELIMINAR -------------------------
    If accion = "eliminar" Then
        idCancion = Trim(Request.Form("id_song"))

        If Not IsNumeric(idCancion) Then
            Call Flash("error", "Identificador de cancion invalido.")
        Else
            On Error Resume Next
            ' Se limpian primero las dependencias (FK) y luego la cancion.
            Call Ejecutar("DELETE FROM TBL_PLAYLIST_SONG WHERE ID_SONG = ?", Array(CLng(idCancion)))
            Call Ejecutar("DELETE FROM TBL_TRACKLIST WHERE ID_SONG = ?",     Array(CLng(idCancion)))
            Call Ejecutar("DELETE FROM TBL_PLAYER WHERE ID_SONG = ?",        Array(CLng(idCancion)))
            Call Ejecutar("DELETE FROM TBL_HISTORY WHERE ID_SONG = ?",       Array(CLng(idCancion)))
            Call Ejecutar("DELETE FROM TBL_SONG WHERE ID_SONG = ?",          Array(CLng(idCancion)))

            If Err.Number <> 0 Then
                Call Flash("error", "No fue posible eliminar la cancion.")
                Err.Clear
            Else
                Call Flash("ok", "Cancion eliminada del catalogo.")
            End If
            On Error GoTo 0
        End If
        Response.Redirect "canciones.asp"
        Response.End
    End If
End If

' ---------------------------------------------------------------------
'  REQ 7 - LECTURA: listado completo para la tabla HTML.
'  Ordenamiento controlado por lista blanca.
' ---------------------------------------------------------------------
Select Case ordenFiltro
    Case "nombre"   : sqlOrden = "s.SONG_NAME ASC"
    Case "reproduc" : sqlOrden = "s.PLAYS DESC, s.ID_SONG ASC"
    Case Else       : sqlOrden = "s.ID_SONG ASC" : ordenFiltro = "antiguas"
End Select

totalCanciones = Escalar("SELECT COUNT(*) FROM TBL_SONG", Null)
If IsNull(totalCanciones) Then totalCanciones = 0

IMG_DEFECTO = "SongFilesAndImages_resources/PlaylistImages/default.jpg"

Set rs = Consultar("SELECT s.ID_SONG, s.SONG_NAME, s.SONG_PATH, ISNULL(s.PLAYS,0) AS PLAYS, " & _
                   "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                   "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                   "ISNULL((SELECT TOP 1 ar.ARTIST_NAME + ' ' + ISNULL(ar.ARTIST_LASTNAME,'') FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                   "FROM TBL_SONG s ORDER BY " & sqlOrden, Null)

' Catalogos para los desplegables del formulario CRUD (solo admin).
Dim rsArtistas, rsAlbumes
If soyAdmin Then
    Set rsArtistas = Consultar("SELECT ID_ARTIST, ARTIST_NAME + ' ' + ISNULL(ARTIST_LASTNAME,'') AS NOMBRE FROM TBL_ARTIST ORDER BY ARTIST_NAME", Null)
    Set rsAlbumes  = Consultar("SELECT ID_ALBUM, TITLE_ALBUM FROM TBL_ALBUM ORDER BY TITLE_ALBUM", Null)
End If
%>
<!--#include file="includes/header.asp" -->

<!-- =====================================================================
     REQ 3 - Diseno propio de esta pantalla.
     Identidad cromatica exclusiva: rojo neon + cian electrico + lima acido
     (no se reutilizan los colores del resto del sitio).
     ===================================================================== -->
<style>
    .pmc {
        --pmc-rojo:   #FF1E4D;
        --pmc-cian:   #21F3E4;
        --pmc-lima:   #C6FF3D;
        --pmc-violeta:#7B5CFF;
        --pmc-tinta:  #07070C;
        --pmc-panel:  #101018;
        --pmc-panel2: #16161F;
        --pmc-borde:  #26263A;
        --pmc-texto:  #EFF0F8;
        --pmc-tenue:  #8A8AA0;
    }

    /* ---------- Banner de bienvenida (REQ 4 + REQ 5) ---------- */
    .pmc-bienvenida {
        position: relative;
        overflow: hidden;
        border: 1px solid var(--pmc-borde);
        border-radius: 14px;
        padding: 22px 24px;
        margin-bottom: 22px;
        background:
            radial-gradient(680px 210px at 4% -30%, rgba(255,30,77,.30), transparent 62%),
            radial-gradient(520px 200px at 96% 130%, rgba(33,243,228,.22), transparent 60%),
            linear-gradient(150deg, var(--pmc-panel) 0%, var(--pmc-tinta) 100%);
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 18px;
        flex-wrap: wrap;
    }
    .pmc-bienvenida::before {
        content: "";
        position: absolute; inset: 0;
        background: repeating-linear-gradient(90deg, rgba(255,255,255,.028) 0 1px, transparent 1px 5px);
        pointer-events: none;
    }
    .pmc-bienvenida::after {
        content: "";
        position: absolute; left: 0; right: 0; top: 0; height: 2px;
        background: linear-gradient(90deg, var(--pmc-rojo), var(--pmc-cian), var(--pmc-lima), var(--pmc-rojo));
        background-size: 300% 100%;
        animation: pmcBarrido 5.5s linear infinite;
    }
    @keyframes pmcBarrido { from { background-position: 0 0; } to { background-position: 300% 0; } }

    .pmc-hola { position: relative; z-index: 1; }
    .pmc-hola-etiqueta {
        font-family: 'Orbitron', sans-serif;
        font-size: 9.5px;
        letter-spacing: .32em;
        text-transform: uppercase;
        color: var(--pmc-cian);
        display: block;
        margin-bottom: 6px;
    }
    .pmc-hola-titulo {
        font-family: 'Orbitron', sans-serif;
        font-size: 26px;
        font-weight: 900;
        letter-spacing: -.01em;
        margin: 0 0 5px;
        color: var(--pmc-texto);
        line-height: 1.12;
    }
    .pmc-hola-titulo span {
        background: linear-gradient(92deg, var(--pmc-rojo) 5%, var(--pmc-lima) 95%);
        -webkit-background-clip: text;
        background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .pmc-hola-sub { font-size: 13.5px; color: var(--pmc-tenue); margin: 0; }
    .pmc-hola-sub b { color: var(--pmc-cian); font-weight: 600; }

    .pmc-yo { position: relative; z-index: 1; display: flex; align-items: center; gap: 14px; }
    .pmc-yo-avatar {
        width: 54px; height: 54px;
        border-radius: 12px;
        display: grid; place-items: center;
        font-family: 'Orbitron', sans-serif;
        font-size: 18px; font-weight: 700;
        color: #fff;
        background: linear-gradient(140deg, var(--pmc-rojo), var(--pmc-violeta));
        box-shadow: 0 0 0 1px rgba(255,255,255,.13), 0 0 26px rgba(255,30,77,.42);
        flex-shrink: 0;
    }
    .pmc-yo-datos { text-align: right; }
    .pmc-yo-nombre {
        font-family: 'Orbitron', sans-serif;
        font-size: 15px; font-weight: 700;
        color: var(--pmc-texto);
        letter-spacing: .02em;
    }
    .pmc-yo-rol {
        display: inline-block;
        margin-top: 6px;
        font-family: 'Orbitron', sans-serif;
        font-size: 9px;
        letter-spacing: .18em;
        text-transform: uppercase;
        padding: 4px 11px;
        border-radius: 20px;
        border: 1px solid;
    }
    .pmc-yo-rol.admin   { color: var(--pmc-lima);  border-color: var(--pmc-lima);  background: rgba(198,255,61,.11); }
    .pmc-yo-rol.usuario { color: var(--pmc-cian);  border-color: var(--pmc-cian);  background: rgba(33,243,228,.10); }

    /* ---------- Boton de cierre de sesion (REQ 5) ---------- */
    .pmc-logout {
        position: relative; z-index: 1;
        display: inline-flex; align-items: center; gap: 9px;
        font-family: 'Orbitron', sans-serif;
        font-size: 11px; font-weight: 700; letter-spacing: .17em;
        text-transform: uppercase; text-decoration: none;
        padding: 12px 20px;
        border-radius: 10px;
        color: #fff;
        border: 1px solid var(--pmc-rojo);
        background: linear-gradient(135deg, rgba(255,30,77,.18), rgba(255,30,77,.04));
        transition: transform .18s ease, box-shadow .18s ease, background .18s ease;
    }
    .pmc-logout svg { width: 16px; height: 16px; }
    .pmc-logout:hover {
        background: linear-gradient(135deg, var(--pmc-rojo), #C40030);
        transform: translateY(-2px);
        box-shadow: 0 10px 28px rgba(255,30,77,.42);
    }

    /* ---------- REQ 6: rotulo "SONG LIST" ---------- */
    .pmc-rotulo {
        display: flex;
        align-items: flex-end;
        justify-content: space-between;
        gap: 16px;
        flex-wrap: wrap;
        margin-bottom: 16px;
        padding-bottom: 14px;
        border-bottom: 1px solid var(--pmc-borde);
    }
    .pmc-rotulo-izq { display: flex; align-items: center; gap: 14px; }
    .pmc-rotulo-icono {
        width: 46px; height: 46px;
        border-radius: 12px;
        display: grid; place-items: center;
        border: 1px solid var(--pmc-cian);
        background: rgba(33,243,228,.09);
        box-shadow: 0 0 20px rgba(33,243,228,.22);
        flex-shrink: 0;
    }
    .pmc-rotulo-icono svg { width: 23px; height: 23px; color: var(--pmc-cian); }
    .pmc-rotulo-titulo {
        font-family: 'Orbitron', sans-serif;
        font-size: 21px; font-weight: 900;
        letter-spacing: .16em;
        text-transform: uppercase;
        margin: 0;
        color: var(--pmc-texto);
    }
    .pmc-rotulo-titulo em { color: var(--pmc-rojo); font-style: normal; }
    .pmc-rotulo-texto {
        margin: 5px 0 0;
        font-size: 13px;
        color: var(--pmc-tenue);
        letter-spacing: .02em;
    }
    .pmc-rotulo-texto b { color: var(--pmc-lima); font-weight: 600; }

    .pmc-orden { display: flex; gap: 7px; flex-wrap: wrap; }
    .pmc-orden a {
        font-family: 'Orbitron', sans-serif;
        font-size: 10.5px; font-weight: 600; letter-spacing: .12em;
        text-transform: uppercase; text-decoration: none;
        padding: 9px 14px;
        border-radius: 8px;
        border: 1px solid var(--pmc-borde);
        color: var(--pmc-tenue);
        background: var(--pmc-panel2);
        transition: all .18s ease;
    }
    .pmc-orden a:hover { color: var(--pmc-texto); border-color: var(--pmc-cian); }
    .pmc-orden a.activo {
        color: #06060B;
        border-color: var(--pmc-lima);
        background: var(--pmc-lima);
        box-shadow: 0 0 18px rgba(198,255,61,.36);
    }

    /* ---------- REQ 7: tabla HTML real con estilos CSS ---------- */
    .pmc-tabla-caja {
        border: 1px solid var(--pmc-borde);
        border-radius: 14px;
        overflow: hidden;
        background: var(--pmc-panel);
        box-shadow: 0 22px 54px rgba(0,0,0,.55);
    }
    table.pmc-tabla {
        width: 100%;
        border-collapse: collapse;
        font-size: 14px;
    }
    table.pmc-tabla thead th {
        font-family: 'Orbitron', sans-serif;
        font-size: 10px;
        letter-spacing: .19em;
        text-transform: uppercase;
        text-align: left;
        color: var(--pmc-cian);
        background: linear-gradient(180deg, #191924, #111119);
        padding: 14px 16px;
        border-bottom: 1px solid var(--pmc-borde);
        white-space: nowrap;
        position: sticky;
        top: 0;
        z-index: 2;
    }
    table.pmc-tabla thead th.num,
    table.pmc-tabla thead th.acc { text-align: right; }

    table.pmc-tabla tbody tr {
        border-bottom: 1px solid rgba(38,38,58,.75);
        transition: background .16s ease, box-shadow .16s ease;
    }
    table.pmc-tabla tbody tr:last-child { border-bottom: none; }
    table.pmc-tabla tbody tr:hover {
        background: linear-gradient(90deg, rgba(255,30,77,.13), rgba(33,243,228,.05));
    }
    table.pmc-tabla tbody tr.pmc-suena {
        background: linear-gradient(90deg, rgba(255,30,77,.26), transparent 78%);
        box-shadow: inset 3px 0 0 var(--pmc-rojo);
    }
    table.pmc-tabla td {
        padding: 11px 16px;
        vertical-align: middle;
        color: var(--pmc-texto);
    }
    table.pmc-tabla td.num {
        font-family: 'Orbitron', sans-serif;
        font-size: 12.5px;
        color: var(--pmc-tenue);
        width: 46px;
    }
    table.pmc-tabla tr.pmc-suena td.num { color: var(--pmc-rojo); font-weight: 700; }

    .pmc-portada {
        width: 42px; height: 42px;
        border-radius: 9px;
        object-fit: cover;
        border: 1px solid var(--pmc-borde);
        display: block;
    }
    .pmc-cancion { display: flex; align-items: center; gap: 12px; min-width: 210px; }
    .pmc-cancion-titulo { font-weight: 600; font-size: 14.5px; color: var(--pmc-texto); }
    .pmc-cancion-artista { font-size: 12px; color: var(--pmc-tenue); margin-top: 2px; }
    .pmc-album { color: var(--pmc-tenue); font-size: 13px; }

    .pmc-plays {
        font-family: 'Orbitron', sans-serif;
        font-size: 12px;
        color: var(--pmc-lima);
        text-align: right;
        white-space: nowrap;
    }
    .pmc-chip-archivo {
        font-family: 'Orbitron', sans-serif;
        font-size: 9px;
        letter-spacing: .13em;
        padding: 3px 9px;
        border-radius: 20px;
        color: var(--pmc-violeta);
        border: 1px solid rgba(123,92,255,.55);
        background: rgba(123,92,255,.11);
    }

    /* Boton de reproducir dentro de la tabla (REQ 8) */
    .pmc-play {
        width: 36px; height: 36px;
        border-radius: 50%;
        border: 1px solid var(--pmc-rojo);
        background: rgba(255,30,77,.13);
        color: var(--pmc-rojo);
        display: inline-grid; place-items: center;
        cursor: pointer;
        transition: all .18s ease;
    }
    .pmc-play svg { width: 14px; height: 14px; fill: currentColor; }
    .pmc-play:hover {
        background: var(--pmc-rojo);
        color: #fff;
        transform: scale(1.13);
        box-shadow: 0 0 22px rgba(255,30,77,.66);
    }
    tr.pmc-suena .pmc-play { background: var(--pmc-rojo); color: #fff; }

    .pmc-acciones { display: flex; gap: 7px; justify-content: flex-end; }
    .pmc-mini {
        font-family: 'Orbitron', sans-serif;
        font-size: 9.5px; font-weight: 700; letter-spacing: .1em;
        text-transform: uppercase;
        padding: 7px 12px;
        border-radius: 7px;
        cursor: pointer;
        border: 1px solid var(--pmc-borde);
        background: var(--pmc-panel2);
        color: var(--pmc-tenue);
        transition: all .17s ease;
        white-space: nowrap;
    }
    .pmc-mini:hover { color: var(--pmc-texto); border-color: var(--pmc-cian); }
    .pmc-mini.editar:hover { border-color: var(--pmc-lima); color: var(--pmc-lima); }
    .pmc-mini.borrar:hover { border-color: var(--pmc-rojo); color: var(--pmc-rojo); }

    .pmc-readonly {
        font-family: 'Orbitron', sans-serif;
        font-size: 9px;
        letter-spacing: .16em;
        text-transform: uppercase;
        color: var(--pmc-tenue);
        border: 1px dashed var(--pmc-borde);
        padding: 6px 11px;
        border-radius: 7px;
    }

    /* ---------- Barra de administracion (REQ 2) ---------- */
    .pmc-admin-barra {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 14px;
        flex-wrap: wrap;
        margin-bottom: 16px;
        padding: 15px 18px;
        border-radius: 12px;
        border: 1px solid rgba(198,255,61,.35);
        background: linear-gradient(120deg, rgba(198,255,61,.10), rgba(198,255,61,.02));
    }
    .pmc-admin-barra-txt {
        font-family: 'Orbitron', sans-serif;
        font-size: 10.5px;
        letter-spacing: .14em;
        text-transform: uppercase;
        color: var(--pmc-lima);
    }
    .pmc-admin-barra-txt small {
        display: block;
        margin-top: 4px;
        font-family: 'Rajdhani', sans-serif;
        font-size: 12.5px;
        letter-spacing: .01em;
        text-transform: none;
        color: var(--pmc-tenue);
    }
    .pmc-btn-nuevo {
        font-family: 'Orbitron', sans-serif;
        font-size: 11px; font-weight: 700; letter-spacing: .15em;
        text-transform: uppercase;
        padding: 12px 20px;
        border-radius: 10px;
        cursor: pointer;
        border: 1px solid var(--pmc-lima);
        background: linear-gradient(135deg, rgba(198,255,61,.20), rgba(198,255,61,.05));
        color: var(--pmc-lima);
        transition: all .18s ease;
    }
    .pmc-btn-nuevo:hover {
        background: var(--pmc-lima);
        color: #06060B;
        box-shadow: 0 0 26px rgba(198,255,61,.48);
        transform: translateY(-2px);
    }

    /* ---------- Modal CRUD ---------- */
    .pmc-fondo {
        position: fixed; inset: 0;
        background: rgba(4,4,9,.86);
        backdrop-filter: blur(5px);
        display: none;
        place-items: center;
        z-index: 1200;
        padding: 22px;
    }
    .pmc-fondo.abierto { display: grid; animation: pmcEntrar .22s ease; }
    @keyframes pmcEntrar { from { opacity: 0; } to { opacity: 1; } }

    .pmc-caja {
        width: 100%;
        max-width: 512px;
        border-radius: 14px;
        border: 1px solid var(--pmc-cian);
        background: linear-gradient(165deg, var(--pmc-panel) 0%, var(--pmc-tinta) 100%);
        box-shadow: 0 0 60px rgba(33,243,228,.20);
        padding: 26px;
        position: relative;
        max-height: 90vh;
        overflow-y: auto;
    }
    .pmc-caja h3 {
        font-family: 'Orbitron', sans-serif;
        font-size: 15px; font-weight: 900; letter-spacing: .15em;
        text-transform: uppercase;
        color: var(--pmc-texto);
        margin: 0 0 20px;
    }
    .pmc-caja h3 span { color: var(--pmc-lima); }
    .pmc-cerrar {
        position: absolute; top: 15px; right: 15px;
        width: 31px; height: 31px;
        border-radius: 50%;
        border: 1px solid var(--pmc-borde);
        background: transparent;
        color: var(--pmc-tenue);
        cursor: pointer;
        display: grid; place-items: center;
        font-size: 17px;
        transition: all .18s ease;
    }
    .pmc-cerrar:hover { border-color: var(--pmc-rojo); color: var(--pmc-rojo); }

    .pmc-campo { margin-bottom: 15px; }
    .pmc-campo label {
        display: block;
        font-family: 'Orbitron', sans-serif;
        font-size: 9.5px;
        letter-spacing: .18em;
        text-transform: uppercase;
        color: var(--pmc-cian);
        margin-bottom: 7px;
    }
    .pmc-campo input,
    .pmc-campo select {
        width: 100%;
        padding: 12px 14px;
        border-radius: 9px;
        border: 1px solid var(--pmc-borde);
        background: var(--pmc-panel2);
        color: var(--pmc-texto);
        font-family: 'Rajdhani', sans-serif;
        font-size: 14.5px;
        font-weight: 500;
        outline: none;
        transition: all .18s ease;
    }
    .pmc-campo input:focus,
    .pmc-campo select:focus {
        border-color: var(--pmc-cian);
        box-shadow: 0 0 0 3px rgba(33,243,228,.14);
    }
    .pmc-campo select option { background: var(--pmc-panel2); color: var(--pmc-texto); }
    .pmc-ayuda { font-size: 11.5px; color: var(--pmc-tenue); margin-top: 5px; }

    .pmc-pie-modal { display: flex; gap: 10px; justify-content: flex-end; margin-top: 22px; }
    .pmc-btn-cancelar,
    .pmc-btn-guardar {
        font-family: 'Orbitron', sans-serif;
        font-size: 10.5px; font-weight: 700; letter-spacing: .14em;
        text-transform: uppercase;
        padding: 12px 20px;
        border-radius: 9px;
        cursor: pointer;
        transition: all .18s ease;
    }
    .pmc-btn-cancelar {
        border: 1px solid var(--pmc-borde);
        background: transparent;
        color: var(--pmc-tenue);
    }
    .pmc-btn-cancelar:hover { color: var(--pmc-texto); border-color: var(--pmc-tenue); }
    .pmc-btn-guardar {
        border: 1px solid var(--pmc-rojo);
        background: linear-gradient(135deg, var(--pmc-rojo), #B80032);
        color: #fff;
    }
    .pmc-btn-guardar:hover { box-shadow: 0 0 26px rgba(255,30,77,.52); transform: translateY(-2px); }
    .pmc-btn-guardar.peligro { background: linear-gradient(135deg, #FF1E4D, #7A0018); }

    /* ---------- Responsive ---------- */
    @media (max-width: 980px) {
        table.pmc-tabla thead th:nth-child(6),
        table.pmc-tabla td:nth-child(6) { display: none; }
    }
    @media (max-width: 760px) {
        table.pmc-tabla thead th:nth-child(5),
        table.pmc-tabla td:nth-child(5) { display: none; }
        .pmc-hola-titulo { font-size: 20px; }
        .pmc-yo-datos { text-align: left; }
        .pmc-bienvenida { flex-direction: column; align-items: flex-start; }
    }
</style>

<div class="pmc">

    <!-- ================================================================
         REQ 4 - Mensaje de bienvenida con el usuario de la sesion
         REQ 5 - Opcion de cierre de sesion (logout)
         ================================================================ -->
    <section class="pmc-bienvenida">
        <div class="pmc-hola">
            <span class="pmc-hola-etiqueta">// Sesion activa &mdash; PoliMusic</span>
            <h1 class="pmc-hola-titulo">
                Bienvenido, <span><%=H(UsuarioSesion())%></span>
            </h1>
            <p class="pmc-hola-sub">
                Has iniciado sesion como <b><%=H(RolSesion())%></b>.
                <%=If3(soyAdmin, "Tienes permisos totales para gestionar el catalogo (CRUD).", "Modo lectura: solo el Administrador puede crear, editar o eliminar canciones.")%>
            </p>
        </div>

        <div class="pmc-yo">
            <div class="pmc-yo-avatar"><%=H(Iniciales(UsuarioSesion()))%></div>
            <div class="pmc-yo-datos">
                <div class="pmc-yo-nombre"><%=H(Session("PM_USERNAME"))%></div>
                <span class="pmc-yo-rol <%=If3(soyAdmin,"admin","usuario")%>">
                    <%=H(RolSesion())%>
                </span>
            </div>
            <a class="pmc-logout" href="logout.asp" title="Cerrar sesion">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/>
                    <path d="m16 17 5-5-5-5M21 12H9"/>
                </svg>
                Logout
            </a>
        </div>
    </section>

    <%
    ' ------------- Mensajes flash -------------
    If FlashHay() Then
        Dim tipoFlash
        tipoFlash = FlashTipo()
        If tipoFlash <> "ok" And tipoFlash <> "error" And tipoFlash <> "aviso" And tipoFlash <> "info" Then tipoFlash = "info"
    %>
    <div class="pm-alerta <%=H(tipoFlash)%> pm-mb">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 8h.01M11 12h1v5h1"/></svg>
        <span><%=H(FlashMsg())%></span>
    </div>
    <%
        Call FlashLimpiar()
    End If
    %>

    <!-- ================================================================
         REQ 6 - Texto que anuncia el listado de canciones: SONG LIST
         ================================================================ -->
    <div class="pmc-rotulo">
        <div class="pmc-rotulo-izq">
            <span class="pmc-rotulo-icono">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M9 18V5l12-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="18" cy="16" r="3"/>
                </svg>
            </span>
            <div>
                <h2 class="pmc-rotulo-titulo">Song <em>List</em></h2>
                <p class="pmc-rotulo-texto">
                    A continuacion se presenta el <b>listado de canciones</b> disponibles en el catalogo
                    (<%=Numero(totalCanciones)%> pistas). Pulsa el boton de reproduccion para escucharlas.
                </p>
            </div>
        </div>

        <div class="pmc-orden">
            <a class="<%=If3(ordenFiltro="antiguas","activo","")%>" href="canciones.asp?orden=antiguas">Recientes</a>
            <a class="<%=If3(ordenFiltro="nombre","activo","")%>"   href="canciones.asp?orden=nombre">A &ndash; Z</a>
            <a class="<%=If3(ordenFiltro="reproduc","activo","")%>" href="canciones.asp?orden=reproduc">Mas sonadas</a>
        </div>
    </div>

    <%
    ' ================================================================
    '  REQ 2 - Panel de administracion visible SOLO para el rol admin.
    ' ================================================================
    If soyAdmin Then
    %>
    <div class="pmc-admin-barra">
        <div class="pmc-admin-barra-txt">
            &raquo; Modo Administrador &mdash; CRUD habilitado
            <small>Puedes crear, editar y eliminar canciones del catalogo.</small>
        </div>
        <button type="button" class="pmc-btn-nuevo" id="pmcBtnNuevo">+ Nueva cancion</button>
    </div>
    <% End If %>

    <!-- =============================================================
         REQ 7 - Tabla HTML con el listado de canciones + estilos CSS
         REQ 8 - Cada fila lleva los datos de audio para reproducir
         ============================================================= -->
    <div class="pmc-tabla-caja">
        <table class="pmc-tabla" id="pmcTabla">
            <thead>
                <tr>
                    <th class="num">#</th>
                    <th>Portada</th>
                    <th>Cancion</th>
                    <th>Album</th>
                    <th class="num">Reproducciones</th>
                    <th>Formato</th>
                    <th class="acc">&nbsp;</th>
                </tr>
            </thead>
            <tbody>
            <%
            Dim contador, idC, nomC, artC, srcC, imgC, albC, playsC
            contador = 0

            If rs.EOF Then
            %>
                <tr>
                    <td colspan="7" class="pmc-tabla-vacia" style="text-align:center;padding:44px 16px;color:var(--pmc-tenue);">
                        <strong style="display:block;font-family:'Orbitron',sans-serif;font-size:13px;letter-spacing:.14em;text-transform:uppercase;color:var(--pmc-rojo);margin-bottom:8px;">
                            Sin canciones
                        </strong>
                        No hay pistas registradas en la base de datos.
                    </td>
                </tr>
            <%
            Else
                Do While Not rs.EOF
                    contador = contador + 1
                    idC    = rs("ID_SONG")
                    nomC   = CStr(rs("SONG_NAME") & "")
                    artC   = CStr(rs("ARTISTAS") & "")
                    If artC = "" Then artC = "Artista desconocido"
                    srcC   = RutaRecurso(rs("SONG_PATH"), "")
                    imgC   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), IMG_DEFECTO)
                    albC   = CStr(rs("TITLE_ALBUM") & "")
                    If albC = "" Then albC = "Sin album"
                    playsC = rs("PLAYS")
            %>
                <!-- data-* : REQ 8, alimentan al reproductor global -->
                <tr class="pmc-fila"
                    data-id="<%=H(idC)%>"
                    data-src="<%=H(srcC)%>"
                    data-titulo="<%=H(nomC)%>"
                    data-artista="<%=H(artC)%>"
                    data-portada="<%=H(imgC)%>">
                    <td class="num"><%=contador%></td>
                    <td>
                        <img class="pmc-portada" src="<%=H(imgC)%>" alt="portada"
                             onerror="this.src='<%=IMG_DEFECTO%>';">
                    </td>
                    <td>
                        <div class="pmc-cancion">
                            <span class="pmc-ecualizador"><i></i><i></i><i></i><i></i></span>
                            <div>
                                <div class="pmc-cancion-titulo"><%=H(nomC)%></div>
                                <div class="pmc-cancion-artista"><%=H(artC)%></div>
                            </div>
                        </div>
                    </td>
                    <td class="pmc-album"><%=H(albC)%></td>
                    <td class="pmc-plays pmc-plays-val"><%=Numero(playsC)%></td>
                    <td><span class="pmc-chip-archivo">MP3</span></td>
                    <td>
                        <div class="pmc-acciones">
                            <!-- REQ 8: boton de reproduccion -->
                            <button type="button" class="pmc-play" title="Reproducir <%=H(nomC)%>">
                                <svg viewBox="0 0 24 24"><path d="M8 5v14l11-7z"/></svg>
                            </button>
                            <%
                            ' REQ 2: los controles de edicion/borrado solo existen para admin
                            If soyAdmin Then
                            %>
                            <button type="button" class="pmc-mini editar"
                                    data-id="<%=H(idC)%>"
                                    data-nombre="<%=H(nomC)%>"
                                    data-ruta="<%=H(CStr(rs("SONG_PATH") & ""))%>">Editar</button>
                            <button type="button" class="pmc-mini borrar"
                                    data-id="<%=H(idC)%>"
                                    data-nombre="<%=H(nomC)%>">Borrar</button>
                            <% Else %>
                            <span class="pmc-readonly">Solo lectura</span>
                            <% End If %>
                        </div>
                    </td>
                </tr>
            <%
                    rs.MoveNext
                Loop
            End If
            CerrarRs rs
            %>
            </tbody>
        </table>
    </div>

    <p style="margin-top:13px;font-size:12.5px;color:var(--pmc-tenue);letter-spacing:.02em;">
        <span style="color:var(--pmc-cian);">&#9679;</span>
        Haz clic en la fila o en el boton <b style="color:var(--pmc-rojo);">&#9654;</b> para reproducir la pista en el reproductor inferior.
    </p>

</div><!-- /.pmc -->

<%
' ================================================================
'  REQ 2 - Formularios CRUD. Solo se renderizan para el ADMIN.
'         (Refuerzo visual del control de rol ya aplicado en servidor.)
' ================================================================
If soyAdmin Then
%>

<!-- ================= MODAL: CREAR CANCION ================= -->
<div class="pmc-fondo" id="pmcModalCrear">
    <div class="pmc-caja">
        <button type="button" class="pmc-cerrar" data-cerrar>&times;</button>
        <h3>Nueva <span>cancion</span></h3>
        <form method="post" action="canciones.asp">
            <input type="hidden" name="accion" value="crear">
            <div class="pmc-campo">
                <label for="pmcNuevoNombre">Nombre de la cancion *</label>
                <input type="text" id="pmcNuevoNombre" name="song_name" maxlength="50" required
                       placeholder="Ej. Midnight Drive">
            </div>
            <div class="pmc-campo">
                <label for="pmcNuevoRuta">Ruta del archivo MP3 *</label>
                <input type="text" id="pmcNuevoRuta" name="song_path" maxlength="255" required
                       value="~/SongFilesAndImages_resources/SongFiles/">
                <div class="pmc-ayuda">Usa el formato ~/SongFilesAndImages_resources/SongFiles/archivo.mp3</div>
            </div>
            <div class="pmc-campo">
                <label for="pmcNuevoArtista">Artista</label>
                <select id="pmcNuevoArtista" name="id_artist">
                    <option value="0">&mdash; Sin asignar &mdash;</option>
                    <%
                    If Not rsArtistas.EOF Then
                        Do While Not rsArtistas.EOF
                    %>
                    <option value="<%=H(rsArtistas("ID_ARTIST"))%>"><%=H(CStr(rsArtistas("NOMBRE") & ""))%></option>
                    <%
                            rsArtistas.MoveNext
                        Loop
                    End If
                    %>
                </select>
            </div>
            <div class="pmc-campo">
                <label for="pmcNuevoAlbum">Album</label>
                <select id="pmcNuevoAlbum" name="id_album">
                    <option value="0">&mdash; Sin asignar &mdash;</option>
                    <%
                    If Not rsAlbumes.EOF Then
                        Do While Not rsAlbumes.EOF
                    %>
                    <option value="<%=H(rsAlbumes("ID_ALBUM"))%>"><%=H(CStr(rsAlbumes("TITLE_ALBUM") & ""))%></option>
                    <%
                            rsAlbumes.MoveNext
                        Loop
                    End If
                    %>
                </select>
            </div>
            <div class="pmc-pie-modal">
                <button type="button" class="pmc-btn-cancelar" data-cerrar>Cancelar</button>
                <button type="submit" class="pmc-btn-guardar">Guardar cancion</button>
            </div>
        </form>
    </div>
</div>

<!-- ================= MODAL: EDITAR CANCION ================= -->
<div class="pmc-fondo" id="pmcModalEditar">
    <div class="pmc-caja">
        <button type="button" class="pmc-cerrar" data-cerrar>&times;</button>
        <h3>Editar <span>cancion</span></h3>
        <form method="post" action="canciones.asp">
            <input type="hidden" name="accion" value="editar">
            <input type="hidden" name="id_song" id="pmcEditId">
            <div class="pmc-campo">
                <label for="pmcEditNombre">Nombre de la cancion *</label>
                <input type="text" id="pmcEditNombre" name="song_name" maxlength="50" required>
            </div>
            <div class="pmc-campo">
                <label for="pmcEditRuta">Ruta del archivo MP3 *</label>
                <input type="text" id="pmcEditRuta" name="song_path" maxlength="255" required>
                <div class="pmc-ayuda">Modificar la ruta cambia el archivo que se reproducira.</div>
            </div>
            <div class="pmc-pie-modal">
                <button type="button" class="pmc-btn-cancelar" data-cerrar>Cancelar</button>
                <button type="submit" class="pmc-btn-guardar">Actualizar</button>
            </div>
        </form>
    </div>
</div>

<!-- ================= MODAL: ELIMINAR CANCION ================= -->
<div class="pmc-fondo" id="pmcModalBorrar">
    <div class="pmc-caja">
        <button type="button" class="pmc-cerrar" data-cerrar>&times;</button>
        <h3>Eliminar <span>cancion</span></h3>
        <p style="font-size:14.5px;line-height:1.6;color:var(--pmc-tenue);">
            Vas a eliminar <b id="pmcBorrarNombre" style="color:var(--pmc-rojo);"></b> del catalogo.
            Esta accion tambien borra sus relaciones con albumes, artistas, playlists e historial.
            <br><br><b style="color:var(--pmc-lima);">Esta operacion no se puede deshacer.</b>
        </p>
        <form method="post" action="canciones.asp">
            <input type="hidden" name="accion" value="eliminar">
            <input type="hidden" name="id_song" id="pmcBorrarId">
            <div class="pmc-pie-modal">
                <button type="button" class="pmc-btn-cancelar" data-cerrar>Cancelar</button>
                <button type="submit" class="pmc-btn-guardar peligro">Si, eliminar</button>
            </div>
        </form>
    </div>
</div>
<%
End If
' Liberar los catalogos auxiliares
If soyAdmin Then
    If IsObject(rsArtistas) Then CerrarRs rsArtistas
    If IsObject(rsAlbumes)  Then CerrarRs rsAlbumes
End If
%>

<script>
/* =====================================================================
   POLIMUSIC - canciones.asp  (JavaScript de la pantalla)
   - REQ 8: reproducir la pista desde la tabla.
   - REQ 2: logica de los modales CRUD (solo existen si hay rol admin).
   ===================================================================== */
(function () {
    'use strict';

    /* ---------- REQ 8: reproduccion desde la tabla ----------
       footer.asp ya expone window.PoliMusic.cargar(pista, lista, indice).
       Aqui se construye la cola con TODAS las filas de la tabla.        */
    function filas() {
        return Array.prototype.slice.call(document.querySelectorAll('tr.pmc-fila[data-src]'));
    }

    function datosDe(fila) {
        return {
            id:      fila.getAttribute('data-id'),
            src:     fila.getAttribute('data-src'),
            titulo:  fila.getAttribute('data-titulo'),
            artista: fila.getAttribute('data-artista'),
            portada: fila.getAttribute('data-portada')
        };
    }

    function reproducir(fila) {
        if (!fila) return;
        var todas = filas();
        var lista = todas.map(datosDe);
        var pos   = todas.indexOf(fila);
        var pista = lista[pos];

        /* Marca visual de la fila que esta sonando */
        todas.forEach(function (f) { f.classList.remove('pmc-suena'); });
        fila.classList.add('pmc-suena');

        if (window.PoliMusic && typeof window.PoliMusic.cargar === 'function') {
            window.PoliMusic.cargar(pista, lista, pos);   /* motor de footer.asp */
        } else {
            /* Respaldo: si el reproductor global no esta disponible */
            var audio = document.getElementById('pmAudio');
            if (audio && pista.src) { audio.src = pista.src; audio.play().catch(function () {}); }
        }
    }

    /* Se conserva .pm-fila en cada <tr> para que el manejador de footer.asp
       tambien funcione; aqui se anade el resaltado propio de esta pantalla. */
    document.querySelectorAll('#pmcTabla tbody .pmc-fila').forEach(function (fila) {
        fila.addEventListener('click', function (e) {
            /* No reproducir si el clic fue sobre un boton de accion */
            if (e.target.closest('.pmc-mini')) return;
            reproducir(fila);
        });
    });

    /* ================= Modales CRUD (solo rol admin) ================= */
    var modalCrear  = document.getElementById('pmcModalCrear');
    var modalEditar = document.getElementById('pmcModalEditar');
    var modalBorrar = document.getElementById('pmcModalBorrar');

    if (!modalCrear && !modalEditar && !modalBorrar) {
        return; /* usuario normal: no hay CRUD que inicializar */
    }

    function abrir(m)  { if (m) m.classList.add('abierto'); }
    function cerrar(m) { if (m) m.classList.remove('abierto'); }

    document.querySelectorAll('.pmc-fondo').forEach(function (m) {
        m.addEventListener('click', function (e) {
            if (e.target === m || e.target.hasAttribute('data-cerrar') ||
                (e.target.parentElement && e.target.parentElement.hasAttribute('data-cerrar'))) {
                cerrar(m);
            }
        });
    });

    var btnNuevo = document.getElementById('pmcBtnNuevo');
    if (btnNuevo) {
        btnNuevo.addEventListener('click', function () {
            var f = document.getElementById('pmcNuevoNombre');
            if (f) f.value = '';
            abrir(modalCrear);
        });
    }

    /* EDITAR: rellena el formulario con los datos de la fila */
    document.querySelectorAll('.pmc-mini.editar').forEach(function (b) {
        b.addEventListener('click', function (e) {
            e.stopPropagation();
            var id = b.getAttribute('data-id');
            var n  = b.getAttribute('data-nombre');
            var r  = b.getAttribute('data-ruta');
            document.getElementById('pmcEditId').value     = id;
            document.getElementById('pmcEditNombre').value = n;
            document.getElementById('pmcEditRuta').value   = r;
            abrir(modalEditar);
        });
    });

    /* BORRAR: confirmacion */
    document.querySelectorAll('.pmc-mini.borrar').forEach(function (b) {
        b.addEventListener('click', function (e) {
            e.stopPropagation();
            document.getElementById('pmcBorrarId').value = b.getAttribute('data-id');
            document.getElementById('pmcBorrarNombre').textContent = '"' + b.getAttribute('data-nombre') + '"';
            abrir(modalBorrar);
        });
    });

    /* Cerrar con la tecla ESC */
    document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape') {
            document.querySelectorAll('.pmc-fondo.abierto').forEach(function (m) { cerrar(m); });
        }
    });

    /* Ctrl + N abre el alta de cancion (comodidad para el admin) */
    document.addEventListener('keydown', function (e) {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'n' && btnNuevo) {
            e.preventDefault();
            btnNuevo.click();
        }
    });
})();
</script>

<!--#include file="includes/footer.asp" -->
