<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmfi70/const.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_ajax_edit.asp
'*  機能概要	: 登録/更新処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************

	'■変数宣言
	Dim apintMode					'編集モード(0：登録/1：更新)
	Dim apstrUserId					'ユーザID
	Dim apstrSysDate				'システム日付
	
	Dim apstrSelKigyo				'企業CD
	Dim apstrSelTenpo				'店舗CD
	Dim apstrSelBumon				'部門CD
	Dim apstrSelDaibunrui			'大分類CD
	Dim apstrSelChubunrui			'中分類CD
	Dim apstrSelKamoku				'科目CD

	Dim apintActionRecCnt
	Dim apstrSql
	Dim apParameterList

	apstrUserId	       = Session("LogonId")
	apstrSysDate       = cfSetDatetime()

	'POSTされた値を取得
	apstrLogName       = cfRequestToCStr("strLogName")
	apstrSelKigyo      = cfRequestToCStr("hidSelKigyo")
	apstrSelTenpo      = cfRequestToCStr("hidSelTenpo")
	apstrSelBumon      = CInt(cfRequestToCStr("hidSelBumon"))
	apstrSelDaibunrui  = CInt(Right(cfRequestToCStr("hidSelDaibunrui"), 4))
	apstrSelChubunrui  = CInt(Right(cfRequestToCStr("hidSelChubunrui"), 4))
	apstrSelKamoku     = cfRequestToCStr("hidSelKamoku")
	apintMode          = cfRequestToCStr("hidMode")

	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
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
	' 更新対象データチェック
	'--------------------------------------------------
	'エラーコードクリア	
	apintDefault_ErrCd = 0

	Set apParameterList = New ParameterList

	Call asCheck_EditData

	'--------------------------------------------------
	' データ処理実行
	'--------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case SQL_SUCCESS
		objConn.BeginTrans
			
		'SQL実行
		Select Case CInt(apintMode)
		Case P_CON_LAYER_MODE_INSERT
			Call asInsertSql_Meisai
		Case P_CON_LAYER_MODE_UPDATE
			Call asUpdateSql_Meisai
		Case P_CON_LAYER_MODE_DELETE
			Call asDeleteSql_Meisai
		End Select
		
		If apintDefault_ErrCd = SQL_NG Then
			objConn.RollbackTrans
		Else
			objConn.CommitTrans
		End If

		'L_ログ出力
		Call csInsLog_Param(P_CON_INS_UPD_DEL, apstrSql, apParameterList, apintActionRecCnt)

	Case SQL_DATA_NONE
		'データなし
		Response.Write("data_none")
	Case SQL_NG
		'エラー
		Response.Write("err")
	Case P_CON_INSERT_ERROR
		'既に登録されている
		Response.Write("insert_err")
	Case P_CON_UPDATE_ERROR
		'登録されていない
		Response.Write("update_err")
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

%>

<%
Sub asCheck_EditData()
'************************************************************************
'*  関数名      : Sub asCheck_EditData() 
'*  機能概要    : 登録/更新対象データチェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql

	'パラメータのクリア
	apParameterList.Clear

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "           M_科目変換設定.企業CD "
	xSql = xSql & "      FROM "
	xSql = xSql & "           M_科目変換設定 "
	xSql = xSql & "     WHERE M_科目変換設定.企業CD = ?"
	Call apParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	xSql = xSql & "       AND M_科目変換設定.店舗CD = ?"
	Call apParameterList.AddNumeric(apstrSelTenpo, 4, 0)
	xSql = xSql & "       AND M_科目変換設定.部門CD = ?"
	Call apParameterList.AddNumeric(apstrSelBumon, 4, 0)
	xSql = xSql & "       AND M_科目変換設定.大分類CD = ?"
	Call apParameterList.AddNumeric(apstrSelDaibunrui, 4, 0)
	xSql = xSql & "       AND M_科目変換設定.中分類CD = ?"
	Call apParameterList.AddNumeric(apstrSelChubunrui, 4, 0)

	'SQL実行
	Select Case cfIsExistData_Param(xSql, apParameterList, "asCheck_EditData(meisai_ajax_edit.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_SUCCESS
			If CInt(apintMode) = P_CON_LAYER_MODE_INSERT Then
				apintDefault_ErrCd = P_CON_INSERT_ERROR
			End If
		Case SQL_DATA_NONE
			If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_LAYER_MODE_DELETE Then
				apintDefault_ErrCd = P_CON_UPDATE_ERROR
			End If
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
	End Select

End Sub
%>

<%
Sub asInsertSql_Meisai()
'************************************************************************
'*  関数名      : Sub asInsertSql_Meisai() 
'*  機能概要    : 登録処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	
	'パラメータのクリア
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " INSERT INTO "
	apstrSql = apstrSql & "             M_科目変換設定"
	apstrSql = apstrSql & "            ( 企業CD "
	apstrSql = apstrSql & "             ,店舗CD "
	apstrSql = apstrSql & "             ,部門CD "
	apstrSql = apstrSql & "             ,大分類CD "
	apstrSql = apstrSql & "             ,中分類CD "
	apstrSql = apstrSql & "             ,変換後科目CD "
	apstrSql = apstrSql & "             ,ﾕｰｻﾞID "
	apstrSql = apstrSql & "             ,更新日付 "
	apstrSql = apstrSql & "            ) " 
	apstrSql = apstrSql & " VALUES "
	apstrSql = apstrSql & "            ( " 
	apstrSql = apstrSql & "             ? " 
	Call apParameterList.AddNumeric(apstrSelKigyo, 8, 0)			'企業CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrSelTenpo, 4, 0)			'店舗CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrSelBumon, 4, 0)			'部門CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrSelDaibunrui, 4, 0)		'大分類CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrSelChubunrui, 4, 0)		'中分類CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrSelKamoku, 4, 0)		'変換後科目CD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddVarchar(apstrUserId, 8)				'ﾕｰｻﾞID
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddVarchar(apstrSysDate, 19)			'更新日付
	apstrSql = apstrSql & "            ) " 
	
	'SQL実行
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asInsertSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>

<%
Sub asUpdateSql_Meisai()
'************************************************************************
'*  関数名      : Sub asUpdateSql_Meisai() 
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	
	'パラメータのクリア
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " UPDATE "
	apstrSql = apstrSql & "        M_科目変換設定 SET "
    apstrSql = apstrSql & "        変換後科目CD = ? "
	Call apParameterList.AddNumeric(apstrSelKamoku, 4, 0)		'変換後科目CD
    apstrSql = apstrSql & "       ,ﾕｰｻﾞID = ? "
	Call apParameterList.AddVarchar(apstrUserId, 8)				'ﾕｰｻﾞID
    apstrSql = apstrSql & "       ,更新日付  = ? "
	Call apParameterList.AddVarchar(apstrSysDate, 19)			'更新日付
	apstrSql = apstrSql & "  WHERE "
	apstrSql = apstrSql & "        企業CD = ? "
	Call apParameterList.AddNumeric(apstrSelKigyo, 8, 0)			'企業CD
    apstrSql = apstrSql & "    AND 店舗CD = ? "
	Call apParameterList.AddNumeric(apstrSelTenpo, 4, 0)			'店舗CD
    apstrSql = apstrSql & "    AND 部門CD = ? "
	Call apParameterList.AddNumeric(apstrSelBumon, 4, 0)			'部門CD
    apstrSql = apstrSql & "    AND 大分類CD = ? "
	Call apParameterList.AddNumeric(apstrSelDaibunrui, 4, 0)		'大分類CD
    apstrSql = apstrSql & "    AND 中分類CD = ? "
	Call apParameterList.AddNumeric(apstrSelChubunrui, 4, 0)		'中分類CD
	
	'SQL実行
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asUpdateSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>

<%
Sub asDeleteSql_Meisai()
'************************************************************************
'*  関数名      : Sub asDeleteSql_Meisai() 
'*  機能概要    : 削除処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	
	'パラメータのクリア
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " DELETE FROM "
	apstrSql = apstrSql & "        M_科目変換設定 "
	apstrSql = apstrSql & "  WHERE "
	apstrSql = apstrSql & "        企業CD = ? "
	Call apParameterList.AddNumeric(apstrSelKigyo, 8, 0)			'企業CD
    apstrSql = apstrSql & "    AND 店舗CD = ? "
	Call apParameterList.AddNumeric(apstrSelTenpo, 4, 0)			'店舗CD
    apstrSql = apstrSql & "    AND 部門CD = ? "
	Call apParameterList.AddNumeric(apstrSelBumon, 4, 0)			'部門CD
    apstrSql = apstrSql & "    AND 大分類CD = ? "
	Call apParameterList.AddNumeric(apstrSelDaibunrui, 4, 0)		'大分類CD
    apstrSql = apstrSql & "    AND 中分類CD = ? "
	Call apParameterList.AddNumeric(apstrSelChubunrui, 4, 0)		'中分類CD
	
	'SQL実行
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asDeleteSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>
