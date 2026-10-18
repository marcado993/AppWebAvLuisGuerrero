<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Pantalla de Inicio (dashboard)
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("index.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, rsTop, rsAlbumes, rsArtistas, rsNuevas
Dim totalCanciones, totalArtistas, totalAlbumes, totalPlaylists, totalReproducciones

PAGINA_ACTIVA = "inicio"

totalCanciones        = Escalar("SELECT COUNT(*) FROM TBL_SONG", Null)
totalArtistas         = Escalar("SELECT COUNT(*) FROM TBL_ARTIST", Null)
totalAlbumes          = Escalar("SELECT COUNT(*) FROM TBL_ALBUM", Null)
totalPlaylists        = Escalar("SELECT COUNT(*) FROM TBL_PLAYLIST WHERE ID_USER = ?", Array(CLng(Session("PM_ID_USER"))))
totalReproducciones   = Escalar("SELECT ISNULL(SUM(PLAYS),0) FROM TBL_SONG", Null)

Set rsTop      = Consultar("SELECT TOP 6 s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                           "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                           "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                           "ISNULL((SELECT TOP 1 ar.ARTIST_NAME FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                           "FROM TBL_SONG s " & _
                           "ORDER BY s.PLAYS DESC, s.ID_SONG ASC", Null)

Set rsNuevas   = Consultar("SELECT TOP 5 s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                           "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                           "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                           "ISNULL((SELECT TOP 1 ar.ARTIST_NAME FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                           "FROM TBL_SONG s " & _
                           "ORDER BY s.ID_SONG DESC", Null)

Set rsAlbumes  = Consultar("SELECT TOP 5 * FROM TBL_ALBUM ORDER BY RELEASE_YEAR DESC", Null)
Set rsArtistas = Consultar("SELECT TOP 5 * FROM TBL_ARTIST ORDER BY ID_ARTIST ASC", Null)
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar en tu biblioteca...">
    </div>
    <div class="pm-flex" style="gap:16px;">
        <span class="pm-rol <%=If3(EsAdmin(),"pm-rol-admin","pm-rol-usuario")%>">
            <%=If3(EsAdmin(),"ADMIN","USUARIO")%>
        </span>
        <span class="pm-reloj" id="pmReloj">00:00:00</span>
    </div>
</div>

<% If FlashHay() Then %>
<div class="pm-alerta <%=H(FlashTipo())%>">
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 6 9 17l-5-5"/></svg>
    <span><%=H(FlashMsg())%></span>
</div>
<% Call FlashLimpiar()
End If %>

<!-- ================= HERO ================= -->
<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta">Sistema en linea &bull; BDD_PoliMusic</span>
        <h1 class="pm-titulo">
            <% If EsAdmin() Then %>Modo Administrador<% Else %>Bienvenido, <%=H(Session("PM_USERNAME"))%><% End If %>
        </h1>
        <p class="pm-subtitulo">Tu biblioteca musical cyberpunk &mdash; reproduce, explora y descubre.</p>
    </div>
    <a class="pm-btn pm-btn-primario" href="top10.asp">
        <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0z"/><path d="M17 5h2.5a2.5 2.5 0 0 1 0 5H17M7 5H4.5a2.5 2.5 0 0 0 0 5H7"/></svg>
        Ver Top 10
    </a>
</div>

<!-- ================= METRICAS ================= -->
<div class="pm-metricas pm-mb">
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalCanciones)%></div>
        <div class="pm-metrica-nombre">Canciones</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalArtistas)%></div>
        <div class="pm-metrica-nombre">Artistas</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalAlbumes)%></div>
        <div class="pm-metrica-nombre">&Aacute;lbumes</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalPlaylists)%></div>
        <div class="pm-metrica-nombre">Mis Playlists</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalReproducciones)%></div>
        <div class="pm-metrica-nombre">Reproducciones</div>
    </div>
</div>

<!-- ================= MAS ESCUCHADAS ================= -->
<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta">Ranking global</span>
        <h2 class="pm-titulo" style="font-size:21px;">Lo m&aacute;s escuchado</h2>
    </div>
    <a href="top10.asp" class="pm-btn pm-btn-sm">Ver ranking completo</a>
</div>

<div class="pm-rejilla pm-mb">
<%
If rsTop.EOF Then
%>
    <div class="pm-vacio" style="grid-column:1/-1;">
        <h3>Sin canciones registradas</h3>
        <p>La tabla TBL_SONG esta vacia.</p>
    </div>
<%
Else
    Do While Not rsTop.EOF
        Dim imgT, nomT, artT, srcT, idT, playsT
        idT   = rsTop("ID_SONG")
        nomT  = CStr(rsTop("SONG_NAME"))
        artT  = CStr(rsTop("ARTISTAS") & "")
        If artT = "" Then artT = "Artista desconocido"
        srcT  = RutaRecurso(rsTop("SONG_PATH"), "")
        imgT  = RutaRecurso(rsTop("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        playsT = rsTop("PLAYS")
%>
    <a class="pm-tarjeta" data-buscar="<%=H(nomT & " " & artT)%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(imgT)%>" alt="<%=H(nomT)%>" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(nomT)%></div>
        <div class="pm-tarjeta-desc"><%=H(artT)%></div>
        <div class="pm-tarjeta-pie">
            <span><%=Numero(playsT)%> REP</span>
            <span style="margin-left:auto;color:var(--pm-texto-3);"><%=H(Truncar(CStr(rsTop("TITLE_ALBUM") & ""), 18))%></span>
        </div>
    </a>
<%
        rsTop.MoveNext
    Loop
End If
CerrarRs rsTop
%>
</div>

<!-- ================= DOS COLUMNAS ================= -->
<div style="display:grid;grid-template-columns:1.35fr 1fr;gap:22px;" class="pm-rejilla-responsive">

    <!-- Ultimas canciones -->
    <div class="pm-panel">
        <div class="pm-panel-titulo">A&ntilde;adidas recientemente</div>
        <div class="pm-lista">
<%
If rsNuevas.EOF Then
    Response.Write "<div style='color:var(--pm-texto-3);font-size:14px;padding:14px 0;'>Sin canciones disponibles.</div>"
Else
    Do While Not rsNuevas.EOF
        Dim idN, nomN, artN, srcN, imgN, playsN, albN
        idN   = rsNuevas("ID_SONG")
        nomN  = CStr(rsNuevas("SONG_NAME"))
        artN  = CStr(rsNuevas("ARTISTAS") & "")
        If artN = "" Then artN = "Artista desconocido"
        srcN  = RutaRecurso(rsNuevas("SONG_PATH"), "")
        imgN  = RutaRecurso(rsNuevas("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        albN  = CStr(rsNuevas("TITLE_ALBUM") & "")
        playsN = rsNuevas("PLAYS")
%>
            <div class="pm-fila" data-id="<%=H(idN)%>" data-src="<%=H(srcN)%>"
                 data-titulo="<%=H(nomN)%>" data-artista="<%=H(artN)%>" data-portada="<%=H(imgN)%>"
                 data-buscar="<%=H(nomN & " " & artN)%>">
                <span class="pm-fila-num">
                    <svg viewBox="0 0 24 24" width="14" height="14" fill="currentColor" style="opacity:.65;margin:0 auto;display:block;"><path d="M8 5v14l11-7z"/></svg>
                </span>
                <img class="pm-fila-img" src="<%=H(imgN)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
                <div>
                    <div class="pm-fila-nombre"><%=H(nomN)%></div>
                    <div class="pm-fila-artista"><%=H(artN)%></div>
                </div>
                <div class="pm-fila-album"><%=H(Truncar(albN, 24))%></div>
                <div class="pm-fila-plays"><%=Numero(playsN)%> REP</div>
            </div>
<%
        rsNuevas.MoveNext
    Loop
End If
CerrarRs rsNuevas
%>
        </div>
    </div>

    <!-- Artistas -->
    <div class="pm-panel">
        <div class="pm-panel-titulo">Artistas destacados</div>
        <div class="pm-lista">
<%
If rsArtistas.EOF Then
    Response.Write "<div style='color:var(--pm-texto-3);font-size:14px;padding:14px 0;'>Sin artistas registrados.</div>"
Else
    Do While Not rsArtistas.EOF
        Dim nomA, imgA, idA
        idA  = rsArtistas("ID_ARTIST")
        nomA = CStr(rsArtistas("ARTIST_NAME")) & " " & CStr(rsArtistas("ARTIST_LASTNAME") & "")
        imgA = RutaRecurso(rsArtistas("ARTIST_IMAGE"), "")
%>
            <a class="pm-fila" href="artistas.asp?id=<%=H(idA)%>" style="grid-template-columns:44px 1fr 62px;" data-buscar="<%=H(nomA)%>">
                <% If imgA <> "" Then %>
                    <img class="pm-fila-img" src="<%=H(imgA)%>" alt="" style="border-radius:50%;" onerror="this.src='SongFilesAndImages_resources/UserImages/default.jpg';">
                <% Else %>
                    <div class="pm-avatar-iniciales" style="width:44px;height:44px;"><%=H(Iniciales(nomA))%></div>
                <% End If %>
                <div>
                    <div class="pm-fila-nombre"><%=H(Trim(nomA))%></div>
                    <div class="pm-fila-artista">Artista</div>
                </div>
                <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" style="color:var(--pm-texto-3);"><path d="m9 18 6-6-6-6"/></svg>
            </a>
<%
        rsArtistas.MoveNext
    Loop
End If
CerrarRs rsArtistas
%>
        </div>
    </div>
</div>

<!-- ================= ALBUMES ================= -->
<div class="pm-encabezado pm-mt">
    <div>
        <span class="pm-etiqueta">Colecci&oacute;n</span>
        <h2 class="pm-titulo" style="font-size:21px;">&Aacute;lbumes</h2>
    </div>
    <a href="albumes.asp" class="pm-btn pm-btn-sm">Ver todos</a>
</div>

<div class="pm-rejilla">
<%
If rsAlbumes.EOF Then
    Response.Write "<div class='pm-vacio' style='grid-column:1/-1;'><h3>Sin albumes</h3></div>"
Else
    Do While Not rsAlbumes.EOF
        Dim titA, imgAb, anioA, idAb
        idAb  = rsAlbumes("ID_ALBUM")
        titA  = CStr(rsAlbumes("TITLE_ALBUM"))
        anioA = rsAlbumes("RELEASE_YEAR")
        imgAb = RutaRecurso(rsAlbumes("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
%>
    <a class="pm-tarjeta" href="album.asp?id=<%=H(idAb)%>" data-buscar="<%=H(titA)%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(imgAb)%>" alt="<%=H(titA)%>" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="12" cy="12" r="3"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(titA)%></div>
        <div class="pm-tarjeta-desc"><%=H(anioA)%> &bull; &Aacute;lbum</div>
    </a>
<%
        rsAlbumes.MoveNext
    Loop
End If
CerrarRs rsAlbumes
%>
</div>

<div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
    <h3>Sin resultados</h3>
    <p>No hay coincidencias con tu busqueda.</p>
</div>

<!--#include file="includes/footer.asp" -->
