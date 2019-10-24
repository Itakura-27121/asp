<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfg40/const.asp"-->
<!--#INCLUDE FILE="../tmfg40/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 16.3.30  他ﾕｰｻﾞからの更新チェックで、検索時のワークテーブル作成単位まで条件を絞り込むよう修正 by 森川
'************************************************************************
	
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
	apblnEnabledZaiko			= apRequestDataMap.GetBool("blnEnabledZaiko")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrServerName = cfGetServerName()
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
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	'--------------------------------------------------------
	' 他ユーザにより更新が行われていないかをチェック
	'--------------------------------------------------------
	Select Case afValidate_Exist_UpdateOtherUser()
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
		Exit Sub
	Case SQL_DATA_NONE
		'OK
	Case Else
		'他ユーザによる更新あり
		apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
		objConn.RollbackTrans
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	If Not afUpdateTable() Then
		Exit Sub
	End If
	
	objConn.CommitTrans
	
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xlngKigyoCode
	Dim xintTenpoCode
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko_Edit
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xlngKigyoCode				= apRequestDataMap.GetLng("lngKigyoCode_" & vIdx, 0)
	xintTenpoCode				= apRequestDataMap.GetInt("intTenpoCode_" & vIdx, 0)
	xdateEndDate_Hacchu_Edit	= apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_Edit_" & vIdx, "9999/99/99")
	If apblnEnabledZaiko Then
		xdateEndDate_Zaiko_Edit	= apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_Edit_" & vIdx, "9999/99/99")
	Else
		xdateEndDate_Zaiko_Edit	= "9999/99/99"
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
	xSql = xSql & " [取扱終了日_発注仕入_編集] = ?"
	Call xParameterList.AddVarchar(xdateEndDate_Hacchu_Edit, 10)	'取扱終了日_発注仕入_編集, varchar(10)
	xSql = xSql & ",[取扱終了日_在庫_編集] = ?"
	Call xParameterList.AddVarchar(xdateEndDate_Zaiko_Edit, 10)		'取扱終了日_在庫_編集, varchar(10)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'企業CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(xintTenpoCode, 4, 0)			'店舗CD, numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 16.3.30  検索時のワークテーブル作成単位まで条件を絞り込むよう修正 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_店舗別食材終了日設定]"
	xSql = xSql & " WHERE EXISTS ("
    xSql = xSql & "     SELECT * FROM [WM_店舗別食材終了日設定]"
    xSql = xSql & "     WHERE [SESSIONID] = ?"
    xSql = xSql & "     AND [作成日時] = ?"
    xSql = xSql & "     AND [サーバー名] = ?"
    xSql = xSql & "     AND [企業CD] = [M_店舗別食材終了日設定].[企業CD]"
    xSql = xSql & "     AND [店舗CD] = [M_店舗別食材終了日設定].[店舗CD]"
    xSql = xSql & "     AND [企業食材CD] = [M_店舗別食材終了日設定].[企業食材CD]"
    xSql = xSql & " )"
    xSql = xSql & " AND [更新日付] > ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	
	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xstrUpdateDate
	
	afUpdateTable = False
	
	xstrUpdateDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_店舗別食材終了日設定] SET"
	xSql = xSql & " [取扱終了日_発注仕入] = [WM_店舗別食材終了日設定].[取扱終了日_発注仕入_編集]"
	xSql = xSql & ",[取扱終了日_在庫] = [WM_店舗別食材終了日設定].[取扱終了日_在庫_編集]"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
	Call xParameterList.AddVarchar(xstrUpdateDate, 19)			'更新日付:Varchar(19)
	xSql = xSql & " FROM [WM_店舗別食材終了日設定]"
	xSql = xSql & " WHERE [WM_店舗別食材終了日設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[作成日時] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[サーバー名] = ?"
	xSql = xSql & " AND [M_店舗別食材終了日設定].[企業CD] = [WM_店舗別食材終了日設定].[企業CD]"
	xSql = xSql & " AND [M_店舗別食材終了日設定].[店舗CD] = [WM_店舗別食材終了日設定].[店舗CD]"
	xSql = xSql & " AND [M_店舗別食材終了日設定].[企業食材CD] = [WM_店舗別食材終了日設定].[企業食材CD]"
	xSql = xSql & " AND ([WM_店舗別食材終了日設定].[取扱終了日_発注仕入_編集] <> [WM_店舗別食材終了日設定].[取扱終了日_発注仕入]"
	xSql = xSql & " OR [WM_店舗別食材終了日設定].[取扱終了日_在庫_編集] <> [WM_店舗別食材終了日設定].[取扱終了日_在庫])"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)
	xParameterList.Clear
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_店舗別食材終了日設定] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[取扱終了日_発注仕入]"
	xSql = xSql & ",[取扱終了日_在庫]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[取扱終了日_発注仕入_編集] AS [取扱終了日_発注仕入]"
	xSql = xSql & ",[取扱終了日_在庫_編集] AS [取扱終了日_在庫]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
	Call xParameterList.AddVarchar(xstrUpdateDate, 19)			'更新日付:Varchar(19)
	xSql = xSql & " FROM [WM_店舗別食材終了日設定]"
	xSql = xSql & " WHERE [WM_店舗別食材終了日設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[作成日時] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[サーバー名] = ?"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗別食材終了日設定] AS TMP"
	xSql = xSql & " WHERE TMP.[企業CD] = [WM_店舗別食材終了日設定].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_店舗別食材終了日設定].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_店舗別食材終了日設定].[企業食材CD]"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)
	Set xParameterList = Nothing
	
	afUpdateTable = True
	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
	Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"strResultMessage"  : "<% = xMessage %>"
}
<%
End Sub
%>
