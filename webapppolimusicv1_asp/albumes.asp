<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Albumes (rejilla y detalle)
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("albumes.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, totalAlbumes
PAGINA_ACTIVA = "albumes"
totalAlbumes = Escalar("SELECT COUNT(*) FROM TBL_ALBUM", Null)
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar albumes...">
    </div>
    <span class="pm-reloj" id="pmReloj">00:00:00</span>
</div>

<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta"><%=Numero(totalAlbumes)%> albumes en la colecci&oacute;n</span>
        <h1 class="pm-titulo">&Aacute;lbumes</h1>
        <p class="pm-subtitulo">Explora la discograf&iacute;a completa ordenada por a&ntilde;o de lanzamiento.</p>
    </div>
</div>

<div class="pm-rejilla">
<%
Set rs = Consultar("SELECT a.ID_ALBUM, a.TITLE_ALBUM, a.RELEASE_YEAR, a.ALBUM_IMAGE_PATH, " & _
                   "(SELECT COUNT(*) FROM TBL_TRACKLIST t WHERE t.ID_ALBUM = a.ID_ALBUM) AS PISTAS " & _
                   "FROM TBL_ALBUM a ORDER BY a.RELEASE_YEAR DESC", Null)

If rs.EOF Then
    Response.Write "<div class='pm-vacio' style='grid-column:1/-1;'><h3>Sin albumes</h3><p>No hay albumes registrados.</p></div>"
Else
    Do While Not rs.EOF
        Dim idAb, titAb, anioAb, imgAb, pistasAb
        idAb    = rs("ID_ALBUM")
        titAb   = CStr(rs("TITLE_ALBUM"))
        anioAb  = rs("RELEASE_YEAR")
        imgAb   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        pistasAb = rs("PISTAS")
%>
    <a class="pm-tarjeta" href="album.asp?id=<%=H(idAb)%>" data-buscar="<%=H(titAb)%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(imgAb)%>" alt="<%=H(titAb)%>" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(titAb)%></div>
        <div class="pm-tarjeta-desc"><%=H(anioAb)%> &bull; <%=Numero(pistasAb)%> pistas</div>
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
    <p>No hay albumes que coincidan con tu busqueda.</p>
</div>

<!--#include file="includes/footer.asp" -->
