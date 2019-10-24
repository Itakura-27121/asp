<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : downloadExecuteHistory_downloadFile.asp
'*  機能概要    : ダウンロード実行履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'*              : Rev 17.3.24  タブレットで利用できなくなる不具合を修正 by 末永
'************************************************************************
Dim apstrShoriId        '処理ID
Dim apstrFileName       'ファイル名
Dim apstrFilePath       'ファイルパス
Dim apRequestDataMap
    
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrShoriId    = apRequestDataMap.GetStr("strShoriId")
    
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
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [L_食材承認実行ログ].[ｴﾗｰﾌｧｲﾙ名]"
    xSql = xSql & ",[L_食材承認実行ログ].[保存先ファイルパス]"
    xSql = xSql & " FROM [L_食材承認実行ログ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [L_食材承認実行ログ].[処理ID] = ?"
    Call xParameterList.AddNumeric(apstrShoriId, 32, 0)     '<処理ID, numeric(32, 0),>
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_historyLayer_DownloadFile.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrFileName       = CStr(xDBResult.RecordTbl(0, 0))
        apstrFilePath       = CStr(xDBResult.RecordTbl(1, 0))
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
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim objBASP
    Dim objFso
    Dim objFile
    Dim xBinaryData
    Dim xbufferSize
    Dim xoffset

    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(kensakuAjax_historyLayer_DownloadFile.asp):apstrFileName＝" & apstrFileName & vbCrLf & "apstrFilePath＝" & apstrFilePath, "Debug", agstrLogName)
    End If

    Set objBASP = Server.CreateObject("BASP21")
    
    Set objFso = CreateObject("Scripting.FileSystemObject")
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
