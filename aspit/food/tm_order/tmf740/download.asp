<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->

<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 15.1.28  レスポンス対応 by 福岡
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　    : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'*              : Rev 17.10.27 【保守対応】40MB以上のデータダウンロード時に一部のデータが取得出来ない不具合対応 by 末永
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
	'■変数宣言
	Dim apResult            '処理結果
    Dim apintUnit           '発注分類設定単位
    Dim apstrWorkCreateDate 'ワーク作成日時
    Dim aplngDisplayPattern '表示順

On Error Resume Next
	'POSTされた値を取得
	apstrLogName        = cfRequestToCStr("hidD_LogName")
	apintUnit           = cfRequestToCLng("hidD_Unit", 0)
    apstrWorkCreateDate = cfRequestToCStr("strWorkCreateDate")
    aplngDisplayPattern = cfRequestToCLng("hidDisplayPattern", 0)

On Error GoTo 0
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Download_Main()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' エラー処理
	'--------------------------------------------------------
	Response.Clear()
	If apResult = false Then
	    'エラー発生
		Response.Write(MSG_ERR001)
    End If
    
	Response.end

Sub asMeisai_Download_Main()
'************************************************************************
'*  関数名    : Sub asMeisai_Download_Main()
'*  機能概要  : メイン処理
'*  引数      : 無し
'*  備考      : 
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
    
    apResult = false   
    	    
	'--------------------------------------------------
	' HTTPレスポンスを生成
	'--------------------------------------------------
	If Not afCreateHttpResponse() Then Exit Sub
	
    apResult = True
End Sub

Function afCreateHttpResponse()
'************************************************************************
'*  関数名    : Function afCreateHttpResponse
'*  機能概要  : HTTPレスポンスを生成
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　  : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'*            : Rev 17.10.27 【保守対応】40MB以上のデータダウンロード時に一部のデータが取得出来ない不具合対応 by 末永
'************************************************************************	
On Error Resume Next
    Dim xColmn
    Dim xHeader
    Dim xSql
    Dim xParameterList
    Dim xOrderBySql
    Dim xDBResult

    afCreateHttpResponse = false
    
    '発注分類設定単位（店舗/業態）
    If apintUnit = P_CON_UNIT_TENPO Then
        xColmn  = "店舗CD"
    Else
        xColmn  = "業態CD"
    End If

    xHeader = "企業CD," & xColmn & ",発注分類CD,企業食材CD,企業食材名称,選択ﾌﾗｸﾞ,優先順位,表示色,最終行ﾌﾗｸﾞ"
    
    Set xParameterList = New ParameterList
    
    'Order By句を取得
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "       表示順SQL "
    xSql = xSql & " FROM MNT_ｵｰﾀﾞｰﾌﾞｯｸDL表示順 "
    xSql = xSql & " WHERE "
    xSql = xSql & "       表示順CD = ? "
    Call xParameterList.AddNumeric(aplngDisplayPattern, 4, 0)      '表示順, numeric(4, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCreateDownloadResponse(download.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xOrderBySql = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      WM_オーダーブックダウンロード.企業CD "
    xSql = xSql & "    , WM_オーダーブックダウンロード." & xColmn
    xSql = xSql & "    , WM_オーダーブックダウンロード.発注分類CD "
    xSql = xSql & "    , '""[' + WM_オーダーブックダウンロード.企業食材CD + ']""' AS 企業食材CD "
    xSql = xSql & "    , '""' + WM_オーダーブックダウンロード.企業食材名称 + '""'"
    xSql = xSql & "    , WM_オーダーブックダウンロード.選択ﾌﾗｸﾞ "
    xSql = xSql & "    , WM_オーダーブックダウンロード.優先順位 "
    xSql = xSql & "    , WM_オーダーブックダウンロード.表示色 "
    xSql = xSql & "    , '""e""' AS 最終行ﾌﾗｸﾞ "
    xSql = xSql & "FROM WM_オーダーブックダウンロード "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND サーバー名  = ? "
    xSql = xSql & "ORDER BY "
    If apintUnit = P_CON_UNIT_TENPO Then
    ' 「店舗」選択時
        xSql = xSql & " WM_オーダーブックダウンロード.店舗CD "
    Else
    ' 「業態」選択時
        xSql = xSql & " WM_オーダーブックダウンロード.業態CD "
    End If
    xSql = xSql & " ,WM_オーダーブックダウンロード.発注分類CD "
    '検索条件で選択した出力順に並べる
    xSql = xSql & " , " & xOrderBySql

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名

    Const CSV_FILENAME = "orderbook.csv"
	Dim objCommand
	Dim xColCount

	'コマンドオブジェクト取得
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "afCreateDownloadResponse(download_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	
	'SQL発行
	Set objRS = objCommand.Execute
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "afCreateDownloadResponse(download_meisai.asp)", xSql, xParameterList, "Error", apstrLogName, True)
        Set xParameterList = Nothing
		Exit Function
	End If

	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
	Response.Write xHeader & vbCrLf
	If objRS.EOF Then
		'データ無し
	Else
		xColCount = objRS.Fields.Count
		Do Until objRS.EOF
			Response.Write afReadLine(xColCount)
            Response.flush
			objRS.MoveNext
		Loop
	End If
	objRS.Close
	Set objCommand = Nothing
	Set xParameterList = Nothing
    
	afCreateHttpResponse = true
    
End Function

Function afReadLine(ByVal vColCount)
'************************************************************************
'*  関数名      : Sub afReadLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal xColCount : 列数
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	Dim xCol
	Dim xBuf
	xBuf = ""
	For xCol = 0 To vColCount - 1
		If xCol > 0 Then
			xBuf = xBuf & ","
		End If
        xBuf = xBuf & objRS(xCol)
	Next
	xBuf = xBuf
	afReadLine = xBuf & vbCrLf
End Function
%>