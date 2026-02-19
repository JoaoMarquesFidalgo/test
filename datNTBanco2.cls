VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "RVB_UniqueId" ,"3B1662CF000B"
Option Explicit

Private Const cstrCLASSE = "datNTBanco"

Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

Public Function rsSelect(strCdBanco As String) As Recordset
    On Error GoTo SelectBancoErr

    Dim strSQL As String
    Dim Conn As Connection

    strSQL = "dbo.usp_SelectTblBancoByKey '" & strCdBanco & "'"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelect = Conn.Execute(strSQL)

    Exit Function

SelectBancoErr:
    TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
    On Error GoTo SelectAllErr

    Dim Conn As Connection
    Dim rs As Recordset
    Dim strSQL As String

    strSQL = "dbo.usp_SelectAllTblBanco"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rs = New Recordset
    rs.CursorLocation = adUseClient
    rs.CursorType = adOpenKeyset
    rs.Open strSQL, Conn
    Set rsSelectAll = rs

    iiSetComplete

    Exit Function

SelectAllErr:
    iiSetAbort
    TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

