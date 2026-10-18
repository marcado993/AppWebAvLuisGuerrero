<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - Cierre de sesion
'  Destruye la sesion y redirige al login.
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("logout.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Dim nombre
nombre = UsuarioSesion()
Call CerrarSesion()
Response.Redirect "login.asp"
%>
