<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Canciones Top 10
'  Ranking global por numero de reproducciones (TBL_SONG.PLAYS)
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("top10.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, rsResumen, totalReproducciones, pistaMasSonada, maxPlays, contador
PAGINA_ACTIVA = "top10"

Set rs = Consultar("SELECT TOP 10 s.ID_SONG, s.SONG_NAME, s.SONG_PATH, s.PLAYS, " & _
                   "(SELECT TOP 1 a.TITLE_ALBUM FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS TITLE_ALBUM, " & _
                   "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH, " & _
                   "ISNULL((SELECT TOP 1 ar.ARTIST_NAME + ' ' + ISNULL(ar.ARTIST_LASTNAME,'') FROM TBL_PLAYER p INNER JOIN TBL_ARTIST ar ON ar.ID_ARTIST = p.ID_ARTIST WHERE p.ID_SONG = s.ID_SONG), 'Artista desconocido') AS ARTISTAS " & _
                   "FROM TBL_SONG s " & _
                   "ORDER BY s.PLAYS DESC, s.ID_SONG ASC", Null)

totalReproducciones = Escalar("SELECT ISNULL(SUM(PLAYS),0) FROM TBL_SONG", Null)
pistaMasSonada      = Escalar("SELECT TOP 1 SONG_NAME FROM TBL_SONG ORDER BY PLAYS DESC, ID_SONG ASC", Null)
maxPlays            = Escalar("SELECT ISNULL(MAX(PLAYS),1) FROM TBL_SONG", Null)
If CLng(maxPlays) < 1 Then maxPlays = 1

Set rsResumen = Consultar("SELECT COUNT(*) AS N FROM TBL_SONG WHERE PLAYS > 0", Null)
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar en el ranking...">
    </div>
    <span class="pm-rol pm-rol-admin">RANKING GLOBAL</span>
</div>

<div class="pm-encabezado">
    <div>
        <span class="pm-etiqueta">Ranking heur&iacute;stico de popularidad</span>
        <h1 class="pm-titulo">Top 10 Canciones</h1>
        <p class="pm-subtitulo">Las pistas m&aacute;s reproducidas de toda la plataforma, actualizadas en tiempo real.</p>
    </div>
    <a class="pm-btn" href="historial.asp">
        <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 3-6.7"/><path d="M3 3v5h5"/><path d="M12 7v5l3.5 2"/></svg>
        Mi historial
    </a>
</div>

<div class="pm-metricas pm-mb">
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=Numero(totalReproducciones)%></div>
        <div class="pm-metrica-nombre">Reproducciones totales</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor"><%=H(Truncar(CStr(pistaMasSonada & ""), 14))%></div>
        <div class="pm-metrica-nombre">Pista #1</div>
    </div>
    <div class="pm-metrica">
        <div class="pm-metrica-valor">
        <%
        Dim nActivas
        nActivas = 0
        If Not rsResumen.EOF Then nActivas = rsResumen("N")
        Response.Write Numero(nActivas)
        If rsResumen.State = 1 Then rsResumen.Close
        Set rsResumen = Nothing
        %>
        </div>
        <div class="pm-metrica-nombre">Pistas con actividad</div>
    </div>
</div>

<!-- ================= PODIO ================= -->
<%
Dim podioId(2), podioNom(2), podioArt(2), podioPlays(2), podioSrc(2), podioImg(2), podioHay(2)
Dim tienePodio, k, idxP
tienePodio = False
k = 0
Do While Not rs.EOF And k <= 2
    podioId(k)    = rs("ID_SONG")
    podioNom(k)   = CStr(rs("SONG_NAME"))
    podioArt(k)   = CStr(rs("ARTISTAS") & "")
    If podioArt(k) = "" Then podioArt(k) = "Artista desconocido"
    podioPlays(k) = rs("PLAYS")
    podioSrc(k)   = RutaRecurso(rs("SONG_PATH"), "")
    podioImg(k)   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
    podioHay(k)   = True
    tienePodio    = True
    k = k + 1
    rs.MoveNext
Loop
%>

<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(212px,1fr));gap:18px;" class="pm-mb">
<%
If tienePodio Then
    For idxP = 0 To 2
        If idxP <= k - 1 Then
            Dim medalla
            Select Case idxP
                Case 0 : medalla = "01"
                Case 1 : medalla = "02"
                Case 2 : medalla = "03"
            End Select
%>
    <div class="pm-tarjeta" style="cursor:pointer;<%=If3(idxP=0,"border-color:var(--pm-rojo);box-shadow:0 0 30px rgba(255,0,51,.28);","")%>"
         data-fila-id="<%=H(podioId(idxP))%>"
         data-buscar="<%=H(podioNom(idxP) & " " & podioArt(idxP))%>">
        <div class="pm-tarjeta-media">
            <img src="<%=H(podioImg(idxP))%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div style="position:absolute;top:9px;left:9px;font-family:'Orbitron',sans-serif;font-size:26px;font-weight:900;color:var(--pm-rojo);text-shadow:0 0 20px var(--pm-rojo);"><%=medalla%></div>
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(podioNom(idxP))%></div>
        <div class="pm-tarjeta-desc"><%=H(podioArt(idxP))%></div>
        <div class="pm-tarjeta-pie">
            <span><%=Numero(podioPlays(idxP))%> REP</span>
            <span style="margin-left:auto;">#<%=idxP+1%></span>
        </div>
    </div>
<%
        End If
    Next
End If
%>
</div>

<!-- ================= TABLA COMPLETA ================= -->
<div class="pm-panel">
    <div class="pm-panel-titulo">Tabla completa del ranking</div>

    <div class="pm-cabecera-lista">
        <span>#</span>
        <span></span>
        <span>Titulo</span>
        <span>&Aacute;lbum</span>
        <span>Reprod.</span>
        <span>Popularidad</span>
        <span></span>
    </div>

    <div class="pm-lista">
<%
' ---------------------------------------------------------------------
'  Consulta unica del ranking. El podio consume 3 filas y luego se
'  reinicia el cursor para recorrer la tabla completa.
' ---------------------------------------------------------------------
rs.MoveFirst
If rs.EOF Then
    Response.Write "<div class='pm-vacio'><h3>Sin datos de ranking</h3><p>Reproduce canciones para generar el ranking.</p></div>"
Else
    contador = 0
    Do While Not rs.EOF
        Dim idT, nomT, artT, srcT, imgT, albT, playsT, pct, claseTop
        contador = contador + 1
        idT    = rs("ID_SONG")
        nomT   = CStr(rs("SONG_NAME"))
        artT   = CStr(rs("ARTISTAS") & "")
        If artT = "" Then artT = "Artista desconocido"
        srcT   = RutaRecurso(rs("SONG_PATH"), "")
        imgT   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
        albT   = CStr(rs("TITLE_ALBUM") & "")
        If albT = "" Then albT = "&mdash;"
        playsT = rs("PLAYS")
        If IsNull(playsT) Then playsT = 0
        pct    = Int((CDbl(playsT) / CDbl(maxPlays)) * 100)
        If pct < 4 Then pct = 4
        claseTop = ""
        If contador <= 3 Then claseTop = "top-" & contador
%>
    <div class="pm-fila <%=claseTop%>" data-id="<%=H(idT)%>" data-src="<%=H(srcT)%>"
         data-titulo="<%=H(nomT)%>" data-artista="<%=H(artT)%>" data-portada="<%=H(imgT)%>"
         data-buscar="<%=H(nomT & " " & artT)%>">
        <span class="pm-fila-num"><%=contador%></span>
        <img class="pm-fila-img" src="<%=H(imgT)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
        <div>
            <div class="pm-fila-nombre"><%=H(nomT)%></div>
            <div class="pm-fila-artista"><%=H(artT)%></div>
        </div>
        <div class="pm-fila-album"><%=H(albT)%></div>
        <div class="pm-fila-plays"><%=Numero(playsT)%> REP</div>
        <div class="pm-fila-tiempo">
            <div style="height:5px;background:var(--pm-panel-2);border-radius:3px;overflow:hidden;border:1px solid var(--pm-borde);">
                <div style="height:100%;width:<%=pct%>%;background:linear-gradient(90deg,var(--pm-rojo-oscuro),var(--pm-rojo),var(--pm-rojo-claro));box-shadow:0 0 8px var(--pm-rojo-glow);"></div>
            </div>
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
End If
CerrarRs rs
%>
    </div>
</div>

<div id="pmSinResultados" class="pm-oculto pm-vacio pm-mt">
    <h3>Sin resultados</h3>
    <p>Ninguna pista del ranking coincide con tu busqueda.</p>
</div>

<script>
/* Enlaza las tarjetas del podio con su fila correspondiente */
(function () {
    document.querySelectorAll('[data-fila-id]').forEach(function (t) {
        t.addEventListener('click', function () {
            var f = document.querySelector('.pm-fila[data-id="' + t.getAttribute('data-fila-id') + '"]');
            if (f) f.click();
        });
    });
})();
</script>

<!--#include file="includes/footer.asp" -->
