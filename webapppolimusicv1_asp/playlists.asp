<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Playlists del usuario
'  - Listado de playlists propias y publicas
'  - Detalle con ?id=N
'  - Creacion via POST
'  - Eliminacion via ?accion=eliminar&id=N (solo propietario o admin)
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("playlists.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, accion, idPlaylist, idUser
PAGINA_ACTIVA = "playlists"
idUser  = CLng(Session("PM_ID_USER"))
accion  = LCase(Trim(Request.QueryString("accion")))
idPlaylist = Request.QueryString("id")

' --------------------------- Crear playlist ---------------------------
If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
    Dim tituloNuevo, tipoNuevo, fotoNueva, errNuevo
    tituloNuevo = Trim(Request.Form("titulo"))
    tipoNuevo   = Trim(Request.Form("tipo"))
    fotoNueva   = Trim(Request.Form("foto"))
    errNuevo    = ""

    If tituloNuevo = "" Then
        errNuevo = "El titulo de la playlist es obligatorio."
    ElseIf Len(tituloNuevo) > 50 Then
        errNuevo = "El titulo no puede superar los 50 caracteres."
    ElseIf tipoNuevo <> "0" And tipoNuevo <> "1" Then
        errNuevo = "Debes seleccionar un tipo de playlist valido."
    ElseIf Len(fotoNueva) > 255 Then
        errNuevo = "La ruta de la imagen es demasiado larga."
    End If

    If errNuevo = "" Then
        Dim nFoto
        If fotoNueva = "" Then
            nFoto = "~/SongFilesAndImages_resources/PlaylistImages/default.jpg"
        Else
            nFoto = fotoNueva
        End If

        On Error Resume Next
        Call Ejecutar("INSERT INTO TBL_PLAYLIST (ID_USER, TITLE, CREATION_DATE, TYPE, PHOTO) VALUES (?, ?, GETDATE(), ?, ?)", _
                      Array(idUser, tituloNuevo, CInt(tipoNuevo), nFoto))
        If Err.Number <> 0 Then
            Call Flash("error", "No fue posible crear la playlist. Verifica los datos ingresados.")
            Err.Clear
        Else
            Call Flash("ok", "Playlist """ & tituloNuevo & """ creada correctamente.")
        End If
        On Error GoTo 0
    Else
        Call Flash("error", errNuevo)
    End If

    Response.Redirect "playlists.asp"
End If

' --------------------------- Eliminar playlist ------------------------
If accion = "eliminar" And IsNumeric(idPlaylist) Then
    Dim propietario
    propietario = Escalar("SELECT ID_USER FROM TBL_PLAYLIST WHERE ID_PLAYLIST = ?", Array(CLng(idPlaylist)))

    If IsNull(propietario) Then
        Call Flash("error", "La playlist no existe.")
    ElseIf CLng(propietario) <> idUser And Not EsAdmin() Then
        Call Flash("error", "No tienes permisos para eliminar esta playlist.")
    Else
        On Error Resume Next
        Call Ejecutar("DELETE FROM TBL_PLAYLIST_SONG WHERE ID_PLAYLIST = ?", Array(CLng(idPlaylist)))
        Call Ejecutar("DELETE FROM TBL_PLAYLIST WHERE ID_PLAYLIST = ?", Array(CLng(idPlaylist)))
        If Err.Number <> 0 Then
            Call Flash("error", "No fue posible eliminar la playlist.")
            Err.Clear
        Else
            Call Flash("ok", "Playlist eliminada.")
        End If
        On Error GoTo 0
    End If
    Response.Redirect "playlists.asp"
End If
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar playlists...">
    </div>
    <button class="pm-btn pm-btn-primario pm-btn-sm" onclick="document.getElementById('pmModalPlaylist').classList.add('abierto')">
        <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>
        Nueva playlist
    </button>
</div>

<% If FlashHay() Then %>
<div class="pm-alerta <%=H(FlashTipo())%>">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 6 9 17l-5-5"/></svg>
    <span><%=H(FlashMsg())%></span>
</div>
<% Call FlashLimpiar()
End If %>

<%
If IsNumeric(idPlaylist) And CLng(idPlaylist) > 0 Then
    ' =====================  DETALLE DE PLAYLIST  =====================
    Dim idP, titP, fechaP, tipoP, fotoP, duenioP, nomDuenio
    idP = CLng(idPlaylist)

    Set rs = Consultar("SELECT p.ID_PLAYLIST, p.TITLE, p.CREATION_DATE, p.TYPE, p.PHOTO, u.USERNAME, u.ID_USER " & _
                       "FROM TBL_PLAYLIST p INNER JOIN TBL_USER u ON u.ID_USER = p.ID_USER " & _
                       "WHERE p.ID_PLAYLIST = ?", Array(idP))

    If rs.EOF Then
%>
    <div class="pm-vacio">
        <h3>Playlist no encontrada</h3>
        <p>La playlist solicitada no existe.</p>
        <a class="pm-btn pm-btn-primario" href="playlists.asp" style="margin-top:16px;">Ver playlists</a>
    </div>
<%
    Else
        titP     = CStr(rs("TITLE"))
        fechaP   = rs("CREATION_DATE")
        tipoP    = rs("TYPE")
        fotoP    = RutaRecurso(rs("PHOTO"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        duenioP  = rs("ID_USER")
        nomDuenio = CStr(rs("USERNAME"))
        CerrarRs rs

        Dim esDuenio, totalCancionesP
        esDuenio = (CLng(duenioP) = idUser) Or EsAdmin()
        totalCancionesP = Escalar("SELECT COUNT(*) FROM TBL_PLAYLIST_SONG WHERE ID_PLAYLIST = ?", Array(idP))
%>
    <div class="pm-encabezado">
        <div class="pm-flex" style="gap:24px;align-items:center;">
            <img src="<%=H(fotoP)%>" alt="" style="width:158px;height:158px;border-radius:10px;object-fit:cover;border:1px solid var(--pm-borde);box-shadow:0 0 34px rgba(255,0,51,.26);" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div>
                <span class="pm-etiqueta">
                    Playlist <%=If3(CLng(tipoP)=1,"Privada","Publica")%> &bull; <%=If3(esDuenio And CLng(duenioP)=idUser,"Tuya","de " & H(nomDuenio))%>
                </span>
                <h1 class="pm-titulo" style="font-size:31px;"><%=H(titP)%></h1>
                <p class="pm-subtitulo"><%=Numero(totalCancionesP)%> canciones &bull; creada el <%=FechaCorta(fechaP)%></p>
            </div>
        </div>
        <div class="pm-flex" style="gap:8px;">
            <a class="pm-btn" href="playlists.asp">&larr; Volver</a>
            <% If esDuenio Then %>
            <a class="pm-btn" href="playlists.asp?accion=eliminar&id=<%=H(idP)%>"
               onclick="return confirm('¿Eliminar definitivamente la playlist &quot;<%=H(titP)%>&quot;?');"
               style="border-color:var(--pm-error);color:var(--pm-error);">
                <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg>
                Eliminar
            </a>
            <% End If %>
        </div>
    </div>

    <div class="pm-cabecera-lista">
        <span>#</span>
        <span></span>
        <span>Titulo</span>
        <span>&Aacute;lbum</span>
        <span>Reprod.</span>
        <span>Formato</span>
        <span></span>
    </div>

    <div class="pm-lista">
<%
        Set rs = Consultar("SELECT s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                           "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                           "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                           "ISNULL((SELECT TOP 1 ar.ARTIST_NAME FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                           "FROM TBL_PLAYLIST_SONG ps INNER JOIN TBL_SONG s ON s.ID_SONG = ps.ID_SONG " & _
                           "WHERE ps.ID_PLAYLIST = ? ORDER BY s.ID_SONG ASC", Array(idP))

        Dim contador
        contador = 0
        If rs.EOF Then
            Response.Write "<div class='pm-vacio'><h3>Playlist vacia</h3><p>Esta playlist aun no tiene canciones.</p></div>"
        Else
            Do While Not rs.EOF
                Dim idS, nomS, artS, srcS, imgS, albS, playsS
                contador = contador + 1
                idS    = rs("ID_SONG")
                nomS   = CStr(rs("SONG_NAME"))
                artS   = CStr(rs("ARTISTAS") & "")
                If artS = "" Then artS = "Artista desconocido"
                srcS   = RutaRecurso(rs("SONG_PATH"), "")
                imgS   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
                albS   = CStr(rs("TITLE_ALBUM") & "")
                If albS = "" Then albS = "&mdash;"
                playsS = rs("PLAYS")
%>
        <div class="pm-fila" data-id="<%=H(idS)%>" data-src="<%=H(srcS)%>"
             data-titulo="<%=H(nomS)%>" data-artista="<%=H(artS)%>" data-portada="<%=H(imgS)%>">
            <span class="pm-fila-num"><%=contador%></span>
            <img class="pm-fila-img" src="<%=H(imgS)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div>
                <div class="pm-fila-nombre"><%=H(nomS)%></div>
                <div class="pm-fila-artista"><%=H(artS)%></div>
            </div>
            <div class="pm-fila-album"><%=H(albS)%></div>
            <div class="pm-fila-plays"><%=Numero(playsS)%> REP</div>
            <div class="pm-fila-tiempo" style="font-family:'Orbitron',sans-serif;font-size:11px;color:var(--pm-texto-3);">MP3</div>
            <div style="text-align:right;">
                <span class="pm-btn-icono" style="width:31px;height:31px;display:inline-grid;">
                    <svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
<%
                rs.MoveNext
            Loop
        End If
        CerrarRs rs
%>
    </div>
<%
    End If

Else
    ' =====================  LISTADO DE PLAYLISTS  =====================
    Dim totalMias, totalPublicas
    totalMias     = Escalar("SELECT COUNT(*) FROM TBL_PLAYLIST WHERE ID_USER = ?", Array(idUser))
    totalPublicas = Escalar("SELECT COUNT(*) FROM TBL_PLAYLIST WHERE TYPE = 0", Null)
%>
    <div class="pm-encabezado">
        <div>
            <span class="pm-etiqueta"><%=Numero(totalMias)%> tuyas &bull; <%=Numero(totalPublicas)%> publicas</span>
            <h1 class="pm-titulo">Playlists</h1>
            <p class="pm-subtitulo">Organiza tu musica en colecciones personalizadas.</p>
        </div>
    </div>

    <div class="pm-encabezado" style="margin-bottom:12px;">
        <span class="pm-etiqueta">Mis playlists</span>
    </div>

    <div class="pm-rejilla pm-mb">
<%
    Set rs = Consultar("SELECT p.ID_PLAYLIST, p.TITLE, p.CREATION_DATE, p.TYPE, p.PHOTO, " & _
                       "(SELECT COUNT(*) FROM TBL_PLAYLIST_SONG ps WHERE ps.ID_PLAYLIST = p.ID_PLAYLIST) AS CANCIONES " & _
                       "FROM TBL_PLAYLIST p WHERE p.ID_USER = ? ORDER BY p.CREATION_DATE DESC", Array(idUser))

    If rs.EOF Then
        Response.Write "<div class='pm-vacio' style='grid-column:1/-1;'><h3>Sin playlists propias</h3><p>Crea tu primera playlist con el boton &quot;Nueva playlist&quot;.</p></div>"
    Else
        Do While Not rs.EOF
            Dim idL, titL, tipoL, fotoL, cancionesL, fechaL
            idL       = rs("ID_PLAYLIST")
            titL      = CStr(rs("TITLE"))
            tipoL     = rs("TYPE")
            fechaL    = rs("CREATION_DATE")
            fotoL     = RutaRecurso(rs("PHOTO"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
            cancionesL = rs("CANCIONES")
%>
    <a class="pm-tarjeta" href="playlists.asp?id=<%=H(idL)%>" data-buscar="<%=H(titL)%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(fotoL)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(titL)%></div>
        <div class="pm-tarjeta-desc"><%=Numero(cancionesL)%> canciones</div>
        <div class="pm-tarjeta-pie">
            <span class="<%=If3(CLng(tipoL)=1,"pm-rol pm-rol-admin","pm-rol pm-rol-usuario")%>">
                <%=If3(CLng(tipoL)=1,"PRIVADA","PUBLICA")%>
            </span>
            <span style="margin-left:auto;"><%=FechaCorta(fechaL)%></span>
        </div>
    </a>
<%
            rs.MoveNext
        Loop
    End If
    CerrarRs rs
%>
    </div>

    <div class="pm-encabezado" style="margin-bottom:12px;">
        <span class="pm-etiqueta">Playlists p&uacute;blicas de la comunidad</span>
    </div>

    <div class="pm-rejilla">
<%
    Set rs = Consultar("SELECT TOP 12 p.ID_PLAYLIST, p.TITLE, p.TYPE, p.PHOTO, u.USERNAME, " & _
                       "(SELECT COUNT(*) FROM TBL_PLAYLIST_SONG ps WHERE ps.ID_PLAYLIST = p.ID_PLAYLIST) AS CANCIONES " & _
                       "FROM TBL_PLAYLIST p INNER JOIN TBL_USER u ON u.ID_USER = p.ID_USER " & _
                       "WHERE p.TYPE = 0 ORDER BY p.CREATION_DATE DESC", Null)

    If rs.EOF Then
        Response.Write "<div class='pm-vacio' style='grid-column:1/-1;'><h3>Sin playlists publicas</h3><p>Aun no hay playlists compartidas por la comunidad.</p></div>"
    Else
        Do While Not rs.EOF
%>
    <a class="pm-tarjeta" href="playlists.asp?id=<%=H(rs("ID_PLAYLIST"))%>" data-buscar="<%=H(CStr(rs("TITLE")) & " " & CStr(rs("USERNAME")))%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(RutaRecurso(rs("PHOTO"), "SongFilesAndImages_resources/PlaylistImages/default.jpg"))%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(CStr(rs("TITLE")))%></div>
        <div class="pm-tarjeta-desc">por <%=H(CStr(rs("USERNAME")))%></div>
        <div class="pm-tarjeta-pie">
            <span><%=Numero(rs("CANCIONES"))%> CANCIONES</span>
        </div>
    </a>
<%
            rs.MoveNext
        Loop
    End If
    CerrarRs rs
%>
    </div>

    <div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
        <h3>Sin resultados</h3>
        <p>No hay playlists que coincidan con tu busqueda.</p>
    </div>
<%
End If
%>

<!-- ================= MODAL NUEVA PLAYLIST ================= -->
<div class="pm-modal-fondo" id="pmModalPlaylist">
    <div class="pm-modal">
        <button class="pm-modal-cerrar" onclick="document.getElementById('pmModalPlaylist').classList.remove('abierto')">&times;</button>
        <h2 style="font-size:19px;margin-bottom:5px;">Nueva playlist</h2>
        <p style="color:var(--pm-texto-2);font-size:13.5px;margin-bottom:20px;">Crea una colecci&oacute;n personalizada de canciones.</p>

        <form method="post" action="playlists.asp">
            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="titulo">T&iacute;tulo de la playlist</label>
                <input class="pm-campo" type="text" id="titulo" name="titulo" maxlength="50" required placeholder="Ej: Cyber Mix 2026">
            </div>

            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="tipo">Visibilidad</label>
                <select class="pm-campo" id="tipo" name="tipo" required>
                    <option value="0">P&uacute;blica &mdash; visible para la comunidad</option>
                    <option value="1">Privada &mdash; solo para ti</option>
                </select>
            </div>

            <div class="pm-grupo">
                <label class="pm-etiqueta-campo" for="foto">Imagen de portada (opcional)</label>
                <select class="pm-campo" id="foto" name="foto">
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/default.jpg">Predeterminada</option>
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/playlist1.png">Ne&oacute;n rojo</option>
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/playlist2.png">Grid urbano</option>
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/playlist3.png">Circuito</option>
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/playlist4.png">Distrito nocturno</option>
                    <option value="~/SongFilesAndImages_resources/PlaylistImages/playlist5.png">Holograma</option>
                </select>
            </div>

            <button class="pm-btn pm-btn-primario pm-btn-bloque" type="submit" style="margin-top:8px;">
                <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>
                Crear playlist
            </button>
        </form>
    </div>
</div>

<!--#include file="includes/footer.asp" -->
