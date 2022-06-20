<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbf200/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf200/default_const.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_History_DownloadFile.asp
'*  機能概要    : ダウンロード実行履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
Dim apstrShoriId        '処理ID
Dim apstrFileName       'ファイル名
Dim apstrFilePath       'ファイルパス
Dim apstrTargetDataName '対象ﾃﾞｰﾀ名
Dim apstrDLPatternName  'DLパターン名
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

    '--------------------------------------------------------
    ' 処理IDの値をチェック
    '--------------------------------------------------------
    If Len(apstrShoriId) = 0 Or IsNull(apstrShoriId) Then
        '原因調査用のログを出力する
        Call csOutputLogTxt(err.number, "(download_History_DownloadFile.asp):Request.QueryString=" & Request.QueryString, "Error", "tbf200")
        Call csOutputLogTxt(err.number, "(download_History_DownloadFile.asp):Request.Form=" & Request.Form, "Error", "tbf200")
        Response.End()
    End If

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
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIndexOfEndKakko
    Dim xlngFileLineCount
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [L_ダウンロードログF].[ﾌｧｲﾙ名]"
    xSql = xSql & ",[L_ダウンロードログF].[保存先ファイルパス]"
    xSql = xSql & ",[L_ダウンロードログF].[件数]"
    xSql = xSql & ",検索条件名テーブル.対象ﾃﾞｰﾀ名"
    xSql = xSql & ",検索条件名テーブル.ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名"
    xSql = xSql & " FROM [L_ダウンロードログF] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "    SELECT 処理ID "
    xSql = xSql & "          ,MAX(CASE WHEN 表示順 = ? THEN 検索条件値 ELSE '' END) AS 対象ﾃﾞｰﾀ名 "
    Call xParameterList.AddNumeric(P_CON_HYOJIJUN_TARGET_DATA, 2, 0)     '<表示順, numeric(2, 0),>
    xSql = xSql & "          ,MAX(CASE WHEN 表示順 = ? THEN 検索条件値 ELSE '' END) AS ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名 "
    Call xParameterList.AddNumeric(P_CON_HYOJIJUN_DL_PATTERN, 2, 0)      '<表示順, numeric(2, 0),>
    xSql = xSql & "      FROM [L_ダウンロード検索条件F] WITH(NOLOCK) "
    xSql = xSql & "    GROUP BY 処理ID "
    xSql = xSql & " ) 検索条件名テーブル "
    xSql = xSql & " ON 検索条件名テーブル.処理ID = [L_ダウンロードログF].[処理ID] "
    xSql = xSql & " WHERE [L_ダウンロードログF].[処理ID] = ?"
    Call xParameterList.AddNumeric(apstrShoriId, 32, 0)     '<処理ID, numeric(32, 0),>
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(download_History_DownloadFile.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrFileName       = CStr(xDBResult.RecordTbl(0, 0))
        apstrFilePath       = CStr(xDBResult.RecordTbl(1, 0))
        xlngFileLineCount   = CLng(xDBResult.RecordTbl(2, 0))
        apstrTargetDataName = CStr(xDBResult.RecordTbl(3, 0))
        'この時点のパターン名は「(パターンCD)パターン名」
        apstrDLPatternName  = CStr(xDBResult.RecordTbl(4, 0))
        '上記形式の文字列から純粋な「パターン名」だけを取り出し、上書きしてセットしなおす
        xIndexOfEndKakko    = InStr(apstrDLPatternName,")")
        apstrDLPatternName  = Mid(apstrDLPatternName,xIndexOfEndKakko+1,Len(apstrDLPatternName) - xIndexOfEndKakko)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing

    'データ取得成功時アクセスログの出力
    Select Case afGetLngValueTargetDataByName(apstrTargetDataName)
    Case P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI
        Call csWriteAccessLogSuccess("勤怠データダウンロード【" & apstrDLPatternName & "】")
    Case P_CON_RDO_TARGET_DATA_JUGYOIN_INFO
        Call csWriteAccessLogSuccessCount("従業員情報【" & apstrDLPatternName & "】", xlngFileLineCount)
    Case P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY
        Call csWriteAccessLogSuccessCount("従業員履歴【" & apstrDLPatternName & "】", xlngFileLineCount)
    End Select
    
End Sub


Function afGetLngValueTargetDataByName(ByVal vTargetDataName)
'************************************************************************
'*  関数名      : Function afGetValueTargetDataByName()
'*  機能概要    : 対象ﾃﾞｰﾀの名称より対象ﾃﾞｰﾀの区分値を返す
'*  引数        : vTargetDataName : 対象ﾃﾞｰﾀ名(L_ダウンロード検索条件F.検索条件値)
'*  戻り値      : 対象データの区分値(Long)
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim xValue

    Select Case vTargetDataName
    Case "勤怠実績"
        xValue = P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI
    Case "従業員情報"
        xValue = P_CON_RDO_TARGET_DATA_JUGYOIN_INFO
    Case Else
        xValue = P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY
    End Select
    afGetLngValueTargetDataByName = xValue

End Function


Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.10.24  新規作成 by 藤本
'************************************************************************
    Dim objBASP
    Dim objFso
    Dim objFile
    Dim xBinaryData
    Dim xbufferSize
    Dim xoffset

    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(download_History_DownloadFile.asp):apstrFileName＝" & apstrFileName & vbCrLf & "apstrFilePath＝" & apstrFilePath, "Debug", agstrLogName)
    End If

    Set objBASP = Server.CreateObject("BASP21")
    
    Set objFso = CreateObject("Scripting.FileSystemObject")
    Set objFile = objFso.GetFile(apstrFilePath)

    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & apstrFileName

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
