<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : hacchuKakutei_ajax_update.asp
'*  機能概要    : 発注確定処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	Dim apstrCreateDate				'作成日時
	Dim apstrServerName				'サーバー名
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	aplngKigyo					= apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("intTenpo", 0)
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_HacchuKakutei()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_HacchuKakutei()
	
Sub asMain_HacchuKakutei()
'************************************************************************
'*  関数名      : Sub asMain_HacchuKakutei()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim objWshNetwork
	
	'--------------------------------------------------------
	' 画面の内容を発注確定用のワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_HacchuKakutei() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' ログテーブルのキー用の値を取得する
	'--------------------------------------------------------
	apstrCreateDate = cfSetDatetime()
	Set objWshNetwork = CreateObject("WScript.Network")
	apstrServerName = Left(objWshNetwork.ComputerName, 20)
	Set objWshNetwork = Nothing
	
	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	If Not afUpdateTable() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 手動発注確定処理を起動
	'--------------------------------------------------------
	Call afKickBatchExe()
	
End Sub


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [L_仕入先発注_発注手動確定] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[サーバー名]"
	xSql = xSql & ",[確定実行順]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[締時間]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[送信方法区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call xParameterList.AddVarchar(apstrCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	xSql = xSql & ",RANK() OVER (ORDER BY [残時間],[行番号]) AS [確定実行順]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[締時間]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[発注書送信方法区分] AS [送信方法区分]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	xSql = xSql & " FROM [WTN_発注手動確定]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [確定対象フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'(ワーク)作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable(hacchuKakutei_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	If xRcdCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable = True
	
End Function


Function afKickBatchExe()
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : 手動発注確定処理を起動
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim objWScript
	Dim xExe
	
	afKickBatchExe = False
	
On Error Resume Next
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．処理ID
	'   引数３．SessionID
	'--------------------------------------------------
	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "TNP000.exe"
	xExe = xExe & " """ & Session.SessionID & """"
	xExe = xExe & " """ & apstrCreateDate & """"
	xExe = xExe & " """ & apstrServerName & """"
	Call csOutputLogDebug("afKickBatchExe(hacchuKakutei_ajax_update.asp)", "【Exe】" & xExe, apblnConst_DebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Call csOutputLogTxt(err.number, "afKickBatchExe(hacchuKakutei_ajax_update.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", apstrLogName)
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function


Sub asCreateJSON_HacchuKakutei()
'************************************************************************
'*  関数名      : Sub asCreateJSON_HacchuKakutei()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xIdx
	
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		xMessage = "確定処理を開始しました。"
	Case G_CON_RESULT_CODE_NO_DATA
		xMessage = "確定対象が存在しません。"
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"    : <% = apintResultCode %>,
"strResultMessage" : "<% = xMessage %>",
"strCreateDate"    : "<% = apstrCreateDate %>",
"strServerName"    : "<% = apstrServerName %>"
}
<%
End Sub
%>
