<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Artistas
'  Sin parametro: rejilla completa. Con ?id=N: detalle del artista.
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("artistas.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Call ExigirSesion()

Dim PAGINA_ACTIVA, rs, idArtista
PAGINA_ACTIVA = "artistas"
idArtista = Request.QueryString("id")
%>
<!--#include file="includes/header.asp" -->

<div class="pm-topbar">
    <button class="pm-btn-icono pm-hamburguesa" id="pmHamburguesa">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 6h18M3 12h18M3 18h18"/></svg>
    </button>
    <div class="pm-busqueda">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input class="pm-campo" type="search" id="pmBuscar" placeholder="Buscar artistas...">
    </div>
    <span class="pm-reloj" id="pmReloj">00:00:00</span>
</div>

<%
If IsNumeric(idArtista) And CLng(idArtista) > 0 Then
    ' =====================  DETALLE DEL ARTISTA  =====================
    Dim idA, nomA, imgA, totalPistas, totalRepro
    idA = CLng(idArtista)

    Set rs = Consultar("SELECT TOP 1 ARTIST_NAME, ARTIST_LASTNAME, ARTIST_IMAGE FROM TBL_ARTIST WHERE ID_ARTIST = ?", Array(idA))

    If rs.EOF Then
%>
    <div class="pm-vacio">
        <h3>Artista no encontrado</h3>
        <p>El artista solicitado no existe en la base de datos.</p>
        <a class="pm-btn pm-btn-primario pm-mt" href="artistas.asp" style="margin-top:16px;">Volver a artistas</a>
    </div>
<%
    Else
        nomA = Trim(CStr(rs("ARTIST_NAME")) & " " & CStr(rs("ARTIST_LASTNAME") & ""))
        imgA = RutaRecurso(rs("ARTIST_IMAGE"), "")
        CerrarRs rs

        totalPistas = Escalar("SELECT COUNT(*) FROM TBL_PLAYER WHERE ID_ARTIST = ?", Array(idA))
        totalRepro  = Escalar("SELECT ISNULL(SUM(pl.PLAYS),0) FROM TBL_PLAYER p INNER JOIN TBL_SONG pl ON pl.ID_SONG = p.ID_SONG WHERE p.ID_ARTIST = ?", Array(idA))
%>
    <div class="pm-encabezado">
        <div class="pm-flex" style="gap:22px;align-items:center;">
            <% If imgA <> "" Then %>
                <img src="<%=H(imgA)%>" alt="<%=H(nomA)%>" style="width:118px;height:118px;border-radius:50%;object-fit:cover;border:2px solid var(--pm-rojo);box-shadow:0 0 32px var(--pm-rojo-glow);" onerror="this.style.display='none';">
            <% Else %>
                <div class="pm-avatar-iniciales" style="width:118px;height:118px;font-size:40px;"><%=H(Iniciales(nomA))%></div>
            <% End If %>
            <div>
                <span class="pm-etiqueta">Perfil de artista</span>
                <h1 class="pm-titulo"><%=H(nomA)%></h1>
                <p class="pm-subtitulo"><%=Numero(totalPistas)%> pistas &bull; <%=Numero(totalRepro)%> reproducciones</p>
            </div>
        </div>
        <a class="pm-btn" href="artistas.asp">&larr; Todos los artistas</a>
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
                           "(SELECT TOP 1 a.ALBUM_IMAGE_PATH FROM TBL_TRACKLIST t INNER JOIN TBL_ALBUM a ON a.ID_ALBUM = t.ID_ALBUM WHERE t.ID_SONG = s.ID_SONG) AS ALBUM_IMAGE_PATH " & _
                           "FROM TBL_PLAYER p INNER JOIN TBL_SONG s ON s.ID_SONG = p.ID_SONG " & _
                           "WHERE p.ID_ARTIST = ? ORDER BY s.PLAYS DESC, s.ID_SONG ASC", Array(idA))

        Dim contador
        contador = 0
        If rs.EOF Then
            Response.Write "<div class='pm-vacio'><h3>Sin pistas</h3><p>Este artista aun no tiene canciones asociadas.</p></div>"
        Else
            Do While Not rs.EOF
                Dim idS, nomS, srcS, imgS, albS, playsS
                contador = contador + 1
                idS    = rs("ID_SONG")
                nomS   = CStr(rs("SONG_NAME"))
                srcS   = RutaRecurso(rs("SONG_PATH"), "")
                imgS   = RutaRecurso(rs("ALBUM_IMAGE_PATH"), "SongFilesAndImages_resources/PlaylistImages/default.jpg")
                albS   = CStr(rs("TITLE_ALBUM") & "")
                If albS = "" Then albS = "&mdash;"
                playsS = rs("PLAYS")
%>
        <div class="pm-fila" data-id="<%=H(idS)%>" data-src="<%=H(srcS)%>"
             data-titulo="<%=H(nomS)%>" data-artista="<%=H(nomA)%>" data-portada="<%=H(imgS)%>">
            <span class="pm-fila-num"><%=contador%></span>
            <img class="pm-fila-img" src="<%=H(imgS)%>" alt="" onerror="this.src='SongFilesAndImages_resources/PlaylistImages/default.jpg';">
            <div>
                <div class="pm-fila-nombre"><%=H(nomS)%></div>
                <div class="pm-fila-artista"><%=H(nomA)%></div>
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
    ' =====================  REJILLA DE ARTISTAS  =====================
    Dim totalArtistas
    totalArtistas = Escalar("SELECT COUNT(*) FROM TBL_ARTIST", Null)
%>
    <div class="pm-encabezado">
        <div>
            <span class="pm-etiqueta"><%=Numero(totalArtistas)%> artistas registrados</span>
            <h1 class="pm-titulo">Artistas</h1>
            <p class="pm-subtitulo">Descubre a los int&eacute;rpretes de la plataforma.</p>
        </div>
    </div>

    <div class="pm-rejilla">
<%
    Set rs = Consultar("SELECT a.ID_ARTIST, a.ARTIST_NAME, a.ARTIST_LASTNAME, a.ARTIST_IMAGE, " & _
                       "(SELECT COUNT(*) FROM TBL_PLAYER p WHERE p.ID_ARTIST = a.ID_ARTIST) AS PISTAS " & _
                       "FROM TBL_ARTIST a ORDER BY a.ARTIST_NAME ASC", Null)

    If rs.EOF Then
        Response.Write "<div class='pm-vacio' style='grid-column:1/-1;'><h3>Sin artistas</h3><p>No hay artistas registrados.</p></div>"
    Else
        Do While Not rs.EOF
            Dim idR, nomR, imgR, pistasR
            idR    = rs("ID_ARTIST")
            nomR   = Trim(CStr(rs("ARTIST_NAME")) & " " & CStr(rs("ARTIST_LASTNAME") & ""))
            imgR   = RutaRecurso(rs("ARTIST_IMAGE"), "")
            pistasR = rs("PISTAS")
%>
    <a class="pm-tarjeta" href="artistas.asp?id=<%=H(idR)%>" data-buscar="<%=H(nomR)%>" style="text-align:center;">
        <div class="pm-tarjeta-media circular">
            <% If imgR <> "" Then %>
                <img src="<%=H(imgR)%>" alt="<%=H(nomR)%>" onerror="this.src='SongFilesAndImages_resources/UserImages/default.jpg';">
            <% Else %>
                <div style="width:100%;height:100%;display:grid;place-items:center;background:linear-gradient(145deg,var(--pm-rojo),var(--pm-rojo-oscuro));font-family:'Orbitron',sans-serif;font-size:29px;font-weight:700;"><%=H(Iniciales(nomR))%></div>
            <% End If %>
            <div class="pm-tarjeta-overlay">
                <span class="pm-tarjeta-play">
                    <svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9.5" cy="7" r="4"/></svg>
                </span>
            </div>
        </div>
        <div class="pm-tarjeta-titulo"><%=H(nomR)%></div>
        <div class="pm-tarjeta-desc"><%=Numero(pistasR)%> pistas</div>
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
        <p>No hay artistas que coincidan con tu busqueda.</p>
    </div>
<%
End If
%>

<!--#include file="includes/footer.asp" -->
