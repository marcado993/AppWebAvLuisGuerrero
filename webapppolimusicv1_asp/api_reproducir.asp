<%@ Language="VBScript" CodePage="65001" %>
<%
' =====================================================================
'  POLIMUSIC - API: registrar reproduccion e incrementar PLAYS
'  GET api_reproducir.asp?id=<ID_SONG>
'  Devuelve JSON: { ok: true, plays: N }
' =====================================================================
Option Explicit
Response.CodePage = 65001
Response.CharSet  = "utf-8"
Response.ContentType = "application/json"
Response.Buffer = True

Dim fso, RUTA_INCLUDES
Set fso = Server.CreateObject("Scripting.FileSystemObject")
RUTA_INCLUDES = fso.GetParentFolderName(Server.MapPath("api_reproducir.asp"))
If Right(RUTA_INCLUDES, 1) <> "\" Then RUTA_INCLUDES = RUTA_INCLUDES & "\"
%>
<!--#include virtual="/PoliMusic/includes/conexion.asp" -->
<!--#include virtual="/PoliMusic/includes/utilidades.asp" -->
<!--#include virtual="/PoliMusic/includes/seguridad.asp" -->
<%
Dim idCancion, playsNuevo, sqlUpd

If Not SesionActiva() Then
    Response.Write "{""ok"":false,""error"":""sin_sesion""}"
    Response.End
End If

idCancion = Request.QueryString("id")
If Not IsNumeric(idCancion) Or CLng(idCancion) <= 0 Then
    Response.Write "{""ok"":false,""error"":""id_invalido""}"
    Response.End
End If

On Error Resume Next
sqlUpd = "UPDATE TBL_SONG SET PLAYS = ISNULL(PLAYS,0) + 1 WHERE ID_SONG = ?"
Call Ejecutar(sqlUpd, Array(CLng(idCancion)))

' Registro en historial del usuario (si la tabla existe en la base de datos)
Call Ejecutar("INSERT INTO TBL_HISTORY (ID_USER, ID_SONG, PLAY_DATE) VALUES (?, ?, GETDATE())", _
              Array(CLng(Session("PM_ID_USER")), CLng(idCancion)))

If Err.Number <> 0 Then Err.Clear
On Error GoTo 0

playsNuevo = Escalar("SELECT PLAYS FROM TBL_SONG WHERE ID_SONG = ?", Array(CLng(idCancion)))
If IsNull(playsNuevo) Then playsNuevo = 0

Response.Write "{""ok"":true,""plays"":" & CLng(playsNuevo) & "}"
Response.End
%>
