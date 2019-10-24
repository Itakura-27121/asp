<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb80/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensakuAjax_DownloadFile.asp
'*  機能概要    : ダウンロード実行履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
Dim apstrFileName       'ファイル名
Dim apstrFilePath       'ファイルパス
    
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Err.Raise 9999, , "Session Timeout"
	End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrID                 = apRequestDataMap.GetStr("strID")
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Err.Raise 9999, , "Database connect Failed"
    End If
    
    '--------------------------------------------------
    ' ダウンロードレスポンス作成
    '--------------------------------------------------
    Call asCreateDownloadResponse()
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理（ファイル情報取得処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾌｧｲﾙ名]"
    xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ]"
    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [処理ID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrID, 32)             '処理ID, varchar(32)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_DownloadFile.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrFileName = CStr(xDBResult.RecordTbl(0, 0))
        apstrFilePath = CStr(xDBResult.RecordTbl(1, 0)) & apstrFileName
    Case Else
        'SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing
    
End Sub

Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim objBASP
    Dim objFso
    Dim objFile
    Dim xBinaryData
    Dim xbufferSize
    Dim xoffset

    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(kensakuAjax_DownloadFile.asp):apstrFileName＝" & apstrFileName & vbCrLf & "apstrFilePath＝" & apstrFilePath, "Debug", agstrLogName)
    End If

    Set objBASP = Server.CreateObject("BASP21")
    
    Set objFso = CreateObject("Scripting.FileSystemObject")
    If Not objFso.FileExists(apstrFilePath) Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(kensakuAjax_DownloadFile.asp):ファイルが見つかりません。  apstrFileName＝" & apstrFileName & "    apstrFilePath＝" & apstrFilePath, "Error", agstrLogName)   
        Response.End()
        Exit Sub
    End If

    Set objFile = objFso.GetFile(apstrFilePath)

    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=""" & apstrFileName & """"

    'ファイルデータをバイナリで読み込み
    xBinaryData = objBASP.BinaryRead(apstrFilePath)

    'IIS6.0既定のバッファが4MBなので、それを超える場合は小分け(4MBを超えない容量)に分けて都度都度Flushで出力する
    If objFile.Size < 4000000 Then
        Response.BinaryWrite xBinaryData
    Else
        '-- 3900000 バイトづつ出力
        xbufferSize = 3900000
        For xoffset = 0 To ubound(xBinaryData) Step xbufferSize
            '-- バッファに出力
            Response.BinaryWrite objBASP.MidB(xBinaryData, xoffset, xbufferSize)
            Response.Flush()
        Next
    End If
    Set objBASP = Nothing
    Response.End()
End Sub
%>
