<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : downloadExecuteHistory_downloadFile.asp
'*  機能概要    : ダウンロード実行履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'*              : Rev 17.2.16   IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 18.9.12   No.17_064 仕入実績ダウンロードのファイル自動圧縮処理追加(s-779) by 鈴木
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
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
    agblnDebugMode  = apblnConst_DebugMode
    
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
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾌｧｲﾙ名]"
    xSql = xSql & ",[保存先ファイルパス]"
    xSql = xSql & " FROM [L_ダウンロードログF] WITH(NOLOCK)"
    xSql = xSql & " WHERE [処理ID] = ?"
    Call xParameterList.AddNumeric(apstrShoriId, 32, 0)     '<処理ID, numeric(32, 0),>
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(downloadExecuteHistory_downloadFile.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrFileName = CStr(xDBResult.RecordTbl(0, 0))
        apstrFilePath = CStr(xDBResult.RecordTbl(1, 0))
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
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'*              : Rev 17.2.16   IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 18.9.12   No.17_064 仕入実績ダウンロードのファイル自動圧縮処理追加(s-779) by 鈴木
'************************************************************************
    Dim objBASP
    Dim objFso
    Dim objFile
    Dim xBinaryData
    Dim xbufferSize
    Dim xoffset

    '大サイズのファイルダウンロードが途中で止まらないようにする為、スクリプトタイムアウト秒を延長
    Server.ScriptTimeout   = 360

    If apblnConst_DebugMode Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(downloadExecuteHistory_downloadFile.asp):apstrFileName＝" & apstrFileName & vbCrLf & "apstrFilePath＝" & apstrFilePath, "Debug", apstrLogName)
    End If
    Set objBASP = Server.CreateObject("BASP21")
    
    Set objFso = CreateObject("Scripting.FileSystemObject")
    If Not objFso.FileExists(apstrFilePath) Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(downloadExecuteHistory_downloadFile.asp):ファイルが見つかりません。  apstrFileName＝" & apstrFileName & "    apstrFilePath＝" & apstrFilePath, "Error", agstrLogName)   
        Response.End()
        Exit Sub
    End If

    Set objFile = objFso.GetFile(apstrFilePath)
    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
    'ファイルデータをバイナリで読み込み
    xBinaryData = objBASP.BinaryRead(apstrFilePath)

    'IIS6.0既定のバッファが4MBなので、それを超える場合は小分け(4MBを超えない容量)に分けて都度都度Flushで出力する
    If objFile.Size < G_CON_SERVER_BUFFER_SIZE Then
        Response.BinaryWrite xBinaryData
    Else
        '-- 3900000 バイトづつ出力
        xbufferSize = G_CON_SERVER_BUFFER_SIZE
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
