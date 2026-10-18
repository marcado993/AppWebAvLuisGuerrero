<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Detalle de album con su tracklist
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("album.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, idAlbum
PAGINA_ACTIVA = "albumes"
idAlbum = Request.QueryString("id")
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Filtrar pistas del album...">
    </div>
    <span class="pm-reloj" id="pmReloj">00:00:00</span>
</div>

<%
If Not (IsNumeric(idAlbum) And CLng(idAlbum) > 0) Then
%>
    <div class="pm-vacio">
        <h3>Album no especificado</h3>
        <p>Selecciona un album desde la coleccion.</p>
        <a class="pm-btn pm-btn-primario" href="albumes.asp" style="margin-top:16px;">Ver albumes</a>
    </div>
<%
Else
    Dim idAl, titAl, anioAl, imgAl, totalPistas, totalPlays
    idAl = CLng(idAlbum)

    Set rs = Consultar("SELECT TOP 1 TITLE_ALBUM, RELEASE_YEAR, ALBUM_IMAGE_PATH FROM TBL_ALBUM WHERE ID_ALBUM = ?", Array(idAl))

    If rs.EOF Then
%>
    <div class="pm-vacio">
        <h3>Album no encontrado</h3>
        <p>El album solicitado no existe en la base de datos.</p>
        <a class="pm-btn pm-btn-primario" href="albumes.asp" style="margin-top:16px;">Ver albumes</a>
    </div>
<%
    Else
        titAl  = CStr(rs("TITLE_ALBUM"))
        anioAl = rs("RELEASE_YEAR")
        imgAl  = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        CerrarRs rs

        totalPistas = Escalar("SELECT COUNT(*) FROM TBL_TRACKLIST WHERE ID_ALBUM = ?", Array(idAl))
        totalPlays  = Escalar("SELECT ISNULL(SUM(s.PLAYS),0) FROM TBL_TRACKLIST t INNER JOIN TBL_SONG s ON s.ID_SONG = t.ID_SONG WHERE t.ID_ALBUM = ?", Array(idAl))
%>
    <div class="pm-encabezado">
        <div class="pm-flex" style="gap:24px;align-items:center;">
            <img src="<%=H(imgAl)%>" alt="<%=H(titAl)%>" style="width:158px;height:158px;border-radius:10px;object-fit:cover;border:1px solid var(--pm-borde);box-shadow:0 0 34px rgba(255,0,51,.26);" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div>
                <span class="pm-etiqueta">Album &bull; <%=H(anioAl)%></span>
                <h1 class="pm-titulo" style="font-size:33px;"><%=H(titAl)%></h1>
                <p class="pm-subtitulo"><%=Numero(totalPistas)%> pistas &bull; <%=Numero(totalPlays)%> reproducciones acumuladas</p>
            </div>
        </div>
        <a class="pm-btn" href="albumes.asp">&larr; Todos los albumes</a>
    </div>

    <div class="pm-cabecera-lista">
        <span>#</span>
        <span></span>
        <span>Titulo</span>
        <span>Artista</span>
        <span>Reprod.</span>
        <span>Formato</span>
        <span></span>
    </div>

    <div class="pm-lista">
<%
        Set rs = Consultar("SELECT s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                           "ISNULL((SELECT TOP 1 ar.ARTIST_NAME + ' ' + ISNULL(ar.ARTIST_LASTNAME,'') FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                           "FROM TBL_TRACKLIST t INNER JOIN TBL_SONG s ON s.ID_SONG = t.ID_SONG " & _
                           "WHERE t.ID_ALBUM = ? ORDER BY s.ID_SONG ASC", Array(idAl))

        Dim contador
        contador = 0
        If rs.EOF Then
            Response.Write "<div class='pm-vacio'><h3>Tracklist vacio</h3><p>Este album no tiene pistas asociadas.</p></div>"
        Else
            Do While Not rs.EOF
                Dim idS, nomS, artS, srcS, playsS
                contador = contador + 1
                idS    = rs("ID_SONG")
                nomS   = CStr(rs("SONG_NAME"))
                artS   = CStr(rs("ARTISTAS") & "")
                If artS = "" Then artS = "Artista desconocido"
                srcS   = RutaRecurso(rs("SONG_PATH"), "")
                playsS = rs("PLAYS")
%>
        <div class="pm-fila" data-id="<%=H(idS)%>" data-src="<%=H(srcS)%>"
             data-titulo="<%=H(nomS)%>" data-artista="<%=H(artS)%>" data-portada="<%=H(imgAl)%>"
             data-buscar="<%=H(nomS & " " & artS)%>">
            <span class="pm-fila-num"><%=contador%></span>
            <img class="pm-fila-img" src="<%=H(imgAl)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div>
                <div class="pm-fila-nombre"><%=H(nomS)%></div>
                <div class="pm-fila-artista"><%=H(artS)%></div>
            </div>
            <div class="pm-fila-album"><%=H(artS)%></div>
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

    <div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
        <h3>Sin resultados</h3>
        <p>No hay pistas que coincidan con tu busqueda.</p>
    </div>
<%
    End If
End If
%>

<!--#include file="includes/footer.asp" -->
