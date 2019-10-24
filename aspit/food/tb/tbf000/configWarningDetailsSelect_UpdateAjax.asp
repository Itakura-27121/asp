<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetailsSelect.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<%
'************************************************************************
'*  ファイル名  :configWarningDetailsSelect_UpdateAjax.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'*  	        : Rev 14.12.18 ﾊﾟﾀｰﾝ未選択での更新時バグ対応 by 内田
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
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apintResultCode = G_CON_RESULT_CODE_NG        'G_CON_RESULT_CODE_SUCCESSFUL
	
	apblnConst_DebugMode			= False
	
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
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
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
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
End Sub


Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_企業変形詳細ﾊﾟﾀｰﾝ選択]"
	xSql = xSql & " WHERE [更新日付] > ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
	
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
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	afUpdateTable = False
	
	If Not afUpdateTable_DELETE() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
		Exit Function
	End If

	If Not afUpdateTable_INSERT() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
		Exit Function
	End If
	
	afUpdateTable = True
	
End Function



Function afUpdateTable_DELETE()
'************************************************************************
'*  関数名      : Function afUpdateTable_DELETE
'*  機能概要    : 実テーブルの削除
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_SUCCESS   正常終了
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_DELETE = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_企業変形詳細ﾊﾟﾀｰﾝ選択] "
	xSql = xSql & " WHERE EXISTS"
	xSql = xSql & " (SELECT * FROM WM_企業変形詳細ﾊﾟﾀｰﾝ選択"
	xSql = xSql & "      WHERE SESSIONID = ? "
	xSql = xSql & "        AND  作成日時 = ? "
	xSql = xSql & "        AND   ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)		'サーバ名, varchar(19)
	xSql = xSql & "        AND 更新対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "        AND WM_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD "
	xSql = xSql & "        AND CASE WHEN WM_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD <> 0 THEN 0 ELSE WM_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD END = M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD"
	xSql = xSql & "        AND WM_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD "
	xSql = xSql & "        ) "
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_DELETE(configWarningDetailsSelect_UpdateAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	afUpdateTable_DELETE = True
End Function


Function afUpdateTable_INSERT()
'************************************************************************
'*  関数名      : Function afUpdateTable_INSERT
'*  機能概要    : 実テーブルの更新
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_SUCCESS   正常終了
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'*  	        : Rev 14.12.18 ﾊﾟﾀｰﾝ未選択での更新時バグ対応 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_INSERT = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_企業変形詳細ﾊﾟﾀｰﾝ選択] "
	xSql = xSql & " (    企業CD "
	xSql = xSql & "     ,業態CD "
	xSql = xSql & "     ,店舗CD "
	xSql = xSql & "     ,設定企業CD "
	xSql = xSql & "     ,変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & "     ,ﾕｰｻﾞID "
	xSql = xSql & "     ,更新日付 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT "
	xSql = xSql & "      企業CD "
	xSql = xSql & "     ,CASE WHEN 店舗CD = 0 THEN 業態CD ELSE 0 END "
	xSql = xSql & "     ,店舗CD "
	xSql = xSql & "     , ? AS 設定企業CD "
	Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)	'企業CD, numeric(8,0)
	xSql = xSql & "     ,変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & "     , ? AS ﾕｰｻﾞID "
	xSql = xSql & "     , ? AS 更新日付 "
	Call xParameterList.AddVarchar(Trim(CStr(Session("LogonID"))), 8)		'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " FROM WM_企業変形詳細ﾊﾟﾀｰﾝ選択 "
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時 = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)		'サーバ名, varchar(19)
	xSql = xSql & "   AND 更新対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   AND 変形詳細ﾊﾟﾀｰﾝCD <> -1 "
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_INSERT(configWarningDetailsSelect_UpdateAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	afUpdateTable_INSERT = True
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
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
