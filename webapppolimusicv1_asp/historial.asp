<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Historial de reproducciones del usuario
'  Tabla: TBL_HISTORY (ID_HISTORY, ID_USER, ID_SONG, PLAY_DATE)
'  Se crea automaticamente si no existe.
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("historial.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

' ---------------------------------------------------------------------
'  Asegura la existencia de la tabla de historial
' ---------------------------------------------------------------------
Dim PAGINA_ACTIVA, rs, rsResumen, idUser, totalEscuchas, totalDistintas, ultimaFecha
PAGINA_ACTIVA = "historial"
idUser = CLng(Session("PM_ID_USER"))

Call AsegurarTablaHistorial()

Set rs = Consultar("SELECT TOP 80 h.ID_HISTORY, h.PLAY_DATE, s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                   "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                   "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                   "ISNULL((SELECT TOP 1 ar.ARTIST_NAME FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                   "FROM TBL_HISTORY h " & _
                   "INNER JOIN TBL_SONG s ON s.ID_SONG = h.ID_SONG " & _
                   "WHERE h.ID_USER = ? ORDER BY h.PLAY_DATE DESC, h.ID_HISTORY DESC", Array(idUser))

totalEscuchas   = Escalar("SELECT COUNT(*) FROM TBL_HISTORY WHERE ID_USER = ?", Array(idUser))
totalDistintas  = Escalar("SELECT COUNT(DISTINCT ID_SONG) FROM TBL_HISTORY WHERE ID_USER = ?", Array(idUser))
ultimaFecha     = Escalar("SELECT MAX(PLAY_DATE) FROM TBL_HISTORY WHERE ID_USER = ?", Array(idUser))

' ---------------------------------------------------------------------
'  Crea TBL_HISTORY si no existe en la base de datos
' ---------------------------------------------------------------------
Sub AsegurarTablaHistorial()
    Dim existe
    On Error Resume Next
    existe = Escalar("SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'TBL_HISTORY'", Null)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0

    If IsNull(existe) Then existe = 0

    If CLng(existe) = 0 Then
        On Error Resume Next
        Call Ejecutar("IF NOT EXISTS (SELECT * FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'TBL_HISTORY') " & _
                      "CREATE TABLE TBL_HISTORY (" & _
                      "ID_HISTORY INT IDENTITY(1,1) PRIMARY KEY, " & _
                      "ID_USER INT NOT NULL, " & _
                      "ID_SONG INT NOT NULL, " & _
                      "PLAY_DATE DATETIME NOT NULL DEFAULT GETDATE(), " & _
                      "CONSTRAINT FK_HISTORY_USER FOREIGN KEY (ID_USER) REFERENCES TBL_USER(ID_USER), " & _
                      "CONSTRAINT FK_HISTORY_SONG FOREIGN KEY (ID_SONG) REFERENCES TBL_SONG(ID_SONG))", Null)
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo 0
    End If
End Sub
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar en tu historial...">
    </div>
    <span class="pm-reloj" id="pmReloj">00:00:00</span>
</div>

<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta">Actividad personal de <%=H(UsuarioSesion())%></span>
        <h1 class="pm-titulo">Mi Historial</h1>
        <p class="pm-subtitulo">Registro cronol&oacute;gico de todas las pistas que has reproducido.</p>
    </div>
    <div class="pm-flex" style="gap:8px;">
        <a class="pm-btn" href="top10.asp">
            <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0z"/></svg>
            Ver Top 10
        </a>
    </div>
</div>

<div class="pm-metricas pm-mb">
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalEscuchas)%></div>
        <div class="pm-metrica-nombre">Reproducciones</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalDistintas)%></div>
        <div class="pm-metrica-nombre">Pistas distintas</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor" style="font-size:19px;"><%=FechaCorta(ultimaFecha)%></div>
        <div class="pm-metrica-nombre">&Uacute;ltima escucha</div>
    </div>
</div>

<%
If rs.EOF Then
%>
    <div class="pm-vacio">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M3 12a9 9 0 1 0 3-6.7"/><path d="M3 3v5h5"/><path d="M12 7v5l3.5 2"/></svg>
        <h3>A&uacute;n no tienes historial</h3>
        <p>Reproduce una canci&oacute;n desde <a href="canciones.asp" style="color:var(--pm-rojo-claro);">Canciones</a> para empezar a construir tu historial.</p>
    </div>
<%
Else
%>
<div class="pm-cabecera-lista">
    <span>#</span>
    <span></span>
    <span>Titulo</span>
    <span>&Aacute;lbum</span>
    <span>Reprod.</span>
    <span>Escuchada</span>
    <span></span>
</div>

<div class="pm-lista">
<%
    Dim contador
    contador = 0
    Do While Not rs.EOF
        Dim idH, nomH, artH, srcH, imgH, albH, playsH, fechaH
        contador = contador + 1
        idH    = rs("ID_SONG")
        nomH   = CStr(rs("SONG_NAME"))
        artH   = CStr(rs("ARTISTAS") & "")
        If artH = "" Then artH = "Artista desconocido"
        srcH   = RutaRecurso(rs("SONG_PATH"), "")
        imgH   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        albH   = CStr(rs("TITLE_ALBUM") & "")
        If albH = "" Then albH = "&mdash;"
        playsH = rs("PLAYS")
        fechaH = rs("PLAY_DATE")
%>
    <div class="pm-fila" data-id="<%=H(idH)%>" data-src="<%=H(srcH)%>"
         data-titulo="<%=H(nomH)%>" data-artista="<%=H(artH)%>" data-portada="<%=H(imgH)%>"
         data-buscar="<%=H(nomH & " " & artH)%>">
        <span class="pm-fila-num"><%=contador%></span>
        <img class="pm-fila-img" src="<%=H(imgH)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
        <div>
            <div class="pm-fila-nombre"><%=H(nomH)%></div>
            <div class="pm-fila-artista"><%=H(artH)%></div>
        </div>
        <div class="pm-fila-album"><%=H(albH)%></div>
        <div class="pm-fila-plays"><%=Numero(playsH)%> REP</div>
        <div class="pm-fila-tiempo" style="font-family:'Orbitron',sans-serif;font-size:11px;">
            <%=FechaCorta(fechaH)%>
        </div>
        <div style="text-align:right;">
            <span class="pm-btn-icono" style="width:31px;height:31px;display:inline-grid;">
                <svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
            </span>
        </div>
    </div>
<%
        rs.MoveNext
    Loop
    CerrarRs rs
%>
</div>
<%
End If
%>

<div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
    <h3>Sin resultados</h3>
    <p>No hay registros que coincidan con tu busqueda.</p>
</div>

<!--#include file="includes/footer.asp" -->
