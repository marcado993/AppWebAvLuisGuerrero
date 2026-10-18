<%
' =====================================================================
'  POLIMUSIC - Encabezado compartido de la aplicacion
'  Requiere: conexion.asp, utilidades.asp, seguridad.asp ya incluidos.
'  La pagina debe declarar PAGINA_ACTIVA antes de incluir este archivo.
' =====================================================================
Dim rutaFotoH, inicialesH
inicialesH = Iniciales(UsuarioSesion())
rutaFotoH  = RutaRecurso(Session("PM_PHOTO"), "")
%><!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>PoliMusic &mdash; <%=H(Session("PM_USERNAME"))%></title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Orbitron:wght@400;500;700;900&family=Rajdhani:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'><circle cx='16' cy='16' r='14' fill='none' stroke='%23FF0033' stroke-width='2'/><circle cx='16' cy='16' r='4' fill='%23FF0033'/></svg>">
    <link rel="stylesheet" href="css/estilos.css">
</head>
<body>
<div class="pm-app">

    <aside class="pm-sidebar" id="pmSidebar">
        <a class="pm-marca" href="index.asp">
            <span class="pm-marca-icono">
                <span class="pm-osu-ring"></span>
                <svg viewBox="0 0 32 32" fill="none">
                    <circle cx="16" cy="16" r="13" stroke="#FF0033" stroke-width="1.6" opacity=".55"/>
                    <circle cx="16" cy="16" r="8.4" stroke="#FF0033" stroke-width="1.6" opacity=".8"/>
                    <circle cx="16" cy="16" r="3.9" fill="#FF0033"/>
                    <path d="M16 3.2v3.4M16 25.4v3.4M3.2 16h3.4M25.4 16h3.4" stroke="#FF0033" stroke-width="1.6" stroke-linecap="round"/>
                </svg>
            </span>
            <span>
                <span class="pm-marca-texto">POLIMUSIC</span>
                <span class="pm-marca-sub">Cyber Audio</span>
            </span>
        </a>

        <nav class="pm-nav">
            <div class="pm-nav-titulo">Explorar</div>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="inicio","activo","")%>" href="index.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 9.5 12 3l9 6.5V21a1 1 0 0 1-1 1h-5v-7H9v7H4a1 1 0 0 1-1-1z"/></svg>
                Inicio
            </a>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="canciones","activo","")%>" href="canciones.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 18V5l12-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="18" cy="16" r="3"/></svg>
                Canciones
            </a>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="artistas","activo","")%>" href="artistas.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9.5" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/></svg>
                Artistas
            </a>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="albumes","activo","")%>" href="albumes.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="12" cy="12" r="3.2"/><circle cx="12" cy="12" r=".6" fill="currentColor"/></svg>
                &Aacute;lbumes
            </a>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="playlists","activo","")%>" href="playlists.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h11M3 12h11M3 18h7"/><circle cx="18" cy="16" r="3"/><path d="M21 16V7l-3 1"/></svg>
                Playlists
            </a>

            <div class="pm-nav-titulo">Mi actividad</div>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="historial","activo","")%>" href="historial.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 3-6.7"/><path d="M3 3v5h5"/><path d="M12 7v5l3.5 2"/></svg>
                Historial
            </a>

            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="top10","activo","")%>" href="top10.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0z"/><path d="M17 5h2.5a2.5 2.5 0 0 1 0 5H17M7 5H4.5a2.5 2.5 0 0 0 0 5H7"/></svg>
                Top 10
                <span class="pm-badge">HOT</span>
            </a>

            <% If EsAdmin() Then %>
            <div class="pm-nav-titulo">Administraci&oacute;n</div>
            <a class="pm-nav-item <%=If3(PAGINA_ACTIVA="admin","activo","")%>" href="admin.asp">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2 4 6v6c0 5 3.4 9.5 8 10.5 4.6-1 8-5.5 8-10.5V6z"/><path d="m9 12 2 2 4-4"/></svg>
                Panel Admin
            </a>
            <% End If %>
        </nav>

        <div class="pm-usuario-card">
            <% If rutaFotoH <> "" Then %>
                <img class="pm-avatar" src="<%=H(rutaFotoH)%>" alt="avatar" onerror="this.style.display='none';this.nextElementSibling.style.display='grid';">
                <div class="pm-avatar-iniciales" style="display:none;"><%=H(inicialesH)%></div>
            <% Else %>
                <div class="pm-avatar-iniciales"><%=H(inicialesH)%></div>
            <% End If %>
            <div class="pm-usuario-info">
                <div class="pm-usuario-nombre"><%=H(UsuarioSesion())%></div>
                <div class="pm-usuario-rol"><%=H(RolSesion())%></div>
            </div>
            <a class="pm-btn-icono" href="logout.asp" title="Cerrar sesi&oacute;n" style="width:32px;height:32px;">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="m16 17 5-5-5-5M21 12H9"/></svg>
            </a>
        </div>
    </aside>

    <main class="pm-main" id="pmMain">
