VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTFinalidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datNTFinalidade"

Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

Public Function rsSelect(strCdFinalidade As String) As Recordset
    On Error GoTo rsSelectErr

    Dim Conn As Connection
    Dim strSQL As String

    strSQL = "dbo.usp_SelectTblFinalidade '" & strCdFinalidade & "'"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelect = Conn.Execute(strSQL)

    Exit Function

rsSelectErr:
    TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
    On Error GoTo rsSelectAllErr

    Dim Conn As Connection
    Dim strSQL As String

    strSQL = "dbo.usp_SelectAllTblFinalidade"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelectAll = Conn.Execute(strSQL)

    Exit Function

rsSelectAllErr:
    TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

