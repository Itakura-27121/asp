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
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 発注点数量ﾊﾟﾀｰﾝ更新処理時のajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    Dim apUpdatePhase
    Dim apstrInsertPatternName
	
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
    apUpdatePhase               = apRequestDataMap.GetLng("UpdatePhase", P_CON_PATTERN_UPDATE_PHASE_NEW)
    
    '新規追加レイヤー用
    apstrInsertPatternName		= apRequestDataMap.GetStr("strPatternName_Insert")
    
    'コマンドボタン「更新」用
    aplngRecordCnt				= apRequestDataMap.GetStr("lngRecordCnt")
    
	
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
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    'トランザクション開始
    objConn.BeginTrans
	    
    Select Case apUpdatePhase
    Case P_CON_PATTERN_UPDATE_PHASE_NEW         '新規登録
    	
    		'INSERT(NEW 1 RECORD)
	    If Not afInsertTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If
	    
    Case P_CON_PATTERN_UPDATE_PHASE_UPDATE      '更新	
	    '--------------------------------------------------------
	    ' 実テーブルの更新・削除
	    '--------------------------------------------------------
	    	'UPDATE
	    If Not afUpdateTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If
	    
    End Select
    
    'コミット
    objConn.CommitTrans
End Sub


Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへのデータ追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_発注点数量ﾊﾟﾀｰﾝ] ("
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & " VALUES( "
	xSql = xSql & "  ? "
	xSql = xSql & " ,? "
	xSql = xSql & " ,? "
	xSql = xSql & " ,? "
	xSql = xSql & ") "
	
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD  , numeric(8, 0)
	Call xParameterList.AddVarchar(apstrInsertPatternName, 50)	'ﾊﾟﾀｰﾝ名 , varchar(50)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID  , varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing

	afInsertTable = True
	
End Function

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : 実テーブルのデータ削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xRcdCount
	Dim xParameterList
	
	afDeleteTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_発注点数量ﾊﾟﾀｰﾝ] ("
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD  , numeric(8, 0)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing

	afDeleteTable = True
	
End Function

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルへのデータ更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	Dim xstrPatternUpdate_Name
	Dim xstrPatternUpdate_Code
	
	afUpdateTable = False
	
	
	'更新データを1件ずつ更新していく
	
	For xIdx = 0 to aplngRecordCnt - 1
	
		xstrPatternUpdate_Name = apRequestDataMap.GetStr("txtPatternUpdate_Name_" & xIdx)
		xstrPatternUpdate_Code = apRequestDataMap.GetLng("txtPatternUpdate_Code_" & xIdx , 0 )

		Set xParameterList = New ParameterList
		
		If( xstrPatternUpdate_Name <> "" )Then
			'UPDATE文
			xSql = ""
			xSql = xSql & "UPDATE [M_発注点数量ﾊﾟﾀｰﾝ] "
			xSql = xSql & " SET [発注点数量ﾊﾟﾀｰﾝ名称] = ? "
			xSql = xSql & " WHERE 企業CD = ?"
			xSql = xSql & "  AND  発注点数量ﾊﾟﾀｰﾝCD = ? "
			
			Call xParameterList.AddVarchar(xstrPatternUpdate_Name, 50)		'ﾊﾟﾀｰﾝ名  , varchar(50)
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD   , numeric(8, 0)
			Call xParameterList.AddNumeric(xstrPatternUpdate_Code, 4 , 0)	'ﾊﾟﾀｰﾝCD  , numeric(4, 0)
		Else
			'DELETE文
			xSql = ""
			xSql = xSql & "DELETE FROM [M_発注点数量ﾊﾟﾀｰﾝ] "
			xSql = xSql & " WHERE 企業CD = ?"
			xSql = xSql & "  AND  発注点数量ﾊﾟﾀｰﾝCD = ? "

			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD   , numeric(8, 0)
			Call xParameterList.AddNumeric(xstrPatternUpdate_Code, 4 , 0)	'ﾊﾟﾀｰﾝCD  , numeric(4, 0)
		End If
		
		'UPDATE or DELETE 実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	Next

	afUpdateTable = True
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
	Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
    Case P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>
,"strResultMessage"  : "<% = xMessage %>"
,"intUpdatePhase"    : <% = apUpdatePhase %>
}
<%
End Sub
%>
