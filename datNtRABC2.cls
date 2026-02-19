VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 1  'NoTransaction
END
Attribute VB_Name = "datNtRABC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Function GetConnString() As String
    Dim RegHand As Object
    
    On Error Resume Next
    Set RegHand = iiCreateObject("SCHRegHandling.RegHandling")
    If Err.Number > 0 Then
        Set RegHand = CreateObject("SCHRegHandling.RegHandling")
    End If
    
    GetConnString = RegHand.GetConnStr()
    If Err.Number = 7000 Then
        Err.Raise 7000, Err.Source, Err.Description
    End If
End Function
Public Function rsSelectIndCorrecao(ByVal intElemento As Integer) As Recordset

On Error GoTo ErrorHandler
    

' Sproc Wizard Code Generation START ---------------------

Dim cn As ADODB.Connection
Dim cmd As ADODB.Command
Dim rs As ADODB.Recordset
Dim params As ADODB.Parameters
Dim param As ADODB.Parameter
On Error GoTo ErrorHandler
    
' Create connection and command objects
Set cn = New ADODB.Connection
Set cmd = New ADODB.Command

' Set connection properties and open
cn.ConnectionString = GetConnString()
cn.CursorLocation = adUseClient
cn.Open

' Set command properties
With cmd
    Set .ActiveConnection = cn
    .CommandText = "usp_SelectTblRABC_IndCorrecao"
    .CommandType = adCmdStoredProc
    Set params = .Parameters
End With

' Define stored procedure params and append to command.
params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
params.Append cmd.CreateParameter("@qtElemento_1", adInteger, adParamInput, 0)

' Specify input parameter values
params("@qtElemento_1") = intElemento

' Execute the command
Set rs = cmd.Execute


' Sproc Wizard Code Generation END -----------------------

    Set rsSelectIndCorrecao = rs
    iiSetComplete
    Exit Function
    
ErrorHandler:
    iiSetAbort
    Err.Raise 90999, "CbusRABC.rsSelectIndCorrecao " & Err.Number & " " & Err.Description
    
End Function
