<%
' =====================================================================
'  POLIMUSIC - Capa de acceso a datos (ASP Clasico)
'  Archivo: includes/conexion.asp
'  Base de datos: BDD_PoliMusic (Microsoft SQL Server 2025)
' =====================================================================

Dim BD_SERVER, BD_DATABASE, BD_USER, BD_PASSWORD, BD_DRIVER, CONN_STRING
BD_SERVER   = "localhost,1433"
BD_DATABASE = "BDD_PoliMusic"
BD_USER     = "usr_polimusic"
BD_PASSWORD = "Politecnica1"
BD_DRIVER   = "{ODBC Driver 17 for SQL Server}"

CONN_STRING = "Driver=" & BD_DRIVER & ";" & _
              "Server=" & BD_SERVER & ";" & _
              "Database=" & BD_DATABASE & ";" & _
              "Uid=" & BD_USER & ";" & _
              "Pwd=" & BD_PASSWORD & ";" & _
              "TrustServerCertificate=Yes;" & _
              "Encrypt=No;"

' ---------------------------------------------------------------------
'  Abre una conexion nueva. El llamador debe cerrarla.
' ---------------------------------------------------------------------
Function AbrirConexion()
    Dim cn
    Set cn = Server.CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 15
    cn.CommandTimeout = 30
    cn.Open CONN_STRING
    Set AbrirConexion = cn
End Function

' ---------------------------------------------------------------------
'  Ejecuta un SELECT y devuelve un Recordset desconectado en memoria.
'  Cursor cliente + estatico: permite MoveFirst/MovePrevious y reutilizar
'  el mismo Recordset varias veces (necesario para el podio y la tabla).
' ---------------------------------------------------------------------
Function Consultar(sql, parametros)
    Dim cn, cmd, rs, i
    Set cn = AbrirConexion()
    Set cmd = Server.CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandType = 1
    cmd.CommandText = sql
    If IsArray(parametros) Then
        For i = 0 To UBound(parametros)
            cmd.Parameters.Append cmd.CreateParameter("p" & i, ParamTipo(parametros(i)), 1, ParamLargo(parametros(i)), parametros(i))
        Next
    End If

    Set rs = Server.CreateObject("ADODB.Recordset")
    rs.CursorLocation = 3                    ' adUseClient
    rs.CursorType = 3                        ' adOpenStatic (permite recorrer libremente)
    rs.LockType = 1                          ' adLockReadOnly
    rs.Open cmd, , 3, 1

    Set rs.ActiveConnection = Nothing        ' desconecta el Recordset
    cn.Close
    Set Consultar = rs
    Set rs = Nothing
    Set cmd = Nothing
    Set cn = Nothing
End Function

' ---------------------------------------------------------------------
'  Ejecuta una sentencia de accion con parametros.
' ---------------------------------------------------------------------
Function Ejecutar(sql, parametros)
    Dim cn, cmd, i, afectadas
    Set cn = AbrirConexion()
    Set cmd = Server.CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandType = 1
    cmd.CommandText = sql
    If IsArray(parametros) Then
        For i = 0 To UBound(parametros)
            cmd.Parameters.Append cmd.CreateParameter("p" & i, ParamTipo(parametros(i)), 1, ParamLargo(parametros(i)), parametros(i))
        Next
    End If
    cmd.Execute afectadas
    Ejecutar = afectadas
    cn.Close
    Set cn = Nothing
    Set cmd = Nothing
End Function

' ---------------------------------------------------------------------
'  Devuelve el primer valor de la primera fila (escalar).
' ---------------------------------------------------------------------
Function Escalar(sql, parametros)
    Dim rs
    Set rs = Consultar(sql, parametros)
    If Not rs.EOF Then
        Escalar = rs.Fields(0).Value
    Else
        Escalar = Null
    End If
    rs.Close
    Set rs = Nothing
End Function

' ---------------------------------------------------------------------
'  Inferencia de tipo ADO segun el valor recibido.
' ---------------------------------------------------------------------
Function ParamTipo(v)
    If IsNull(v) Then
        ParamTipo = 200
    ElseIf VarType(v) = 11 Then
        ParamTipo = 11
    ElseIf VarType(v) = 2 Or VarType(v) = 3 Then
        ParamTipo = 3
    ElseIf VarType(v) = 5 Or VarType(v) = 4 Then
        ParamTipo = 5
    ElseIf VarType(v) = 7 Then
        ParamTipo = 135
    Else
        ParamTipo = 200
    End If
End Function

Function ParamLargo(v)
    If ParamTipo(v) = 200 Then
        If IsNull(v) Then
            ParamLargo = 1
        ElseIf Len(CStr(v)) < 1 Then
            ParamLargo = 1
        Else
            ParamLargo = Len(CStr(v))
        End If
    Else
        ParamLargo = 0
    End If
End Function

' ---------------------------------------------------------------------
'  Cierra un Recordset de forma segura. Se pasa ByRef para que el
'  llamador pueda reutilizar la variable sin errores.
' ---------------------------------------------------------------------
Sub CerrarRs(ByRef rs)
    On Error Resume Next
    If IsObject(rs) Then
        If Not rs Is Nothing Then
            If rs.State = 1 Then rs.Close
        End If
    End If
    Set rs = Nothing
    On Error GoTo 0
End Sub
%>
