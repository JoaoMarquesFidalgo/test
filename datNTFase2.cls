VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTFase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datNTFase"

Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

Public Function rsSelect(strCdFase As String) As Recordset
    On Error GoTo rsSelectErr

    Dim strSQL As String
    Dim Conn As Connection

    strSQL = "dbo.usp_SelectTblFaseByKey '" & strCdFase & "'"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelect = Conn.Execute(strSQL)

    Exit Function

rsSelectErr:
    TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
    On Error GoTo rsFasesSelectAllErr

    Dim Conn As Connection

    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblFase")

    Exit Function

rsFasesSelectAllErr:
    TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

