<!-- Rev12.11.6 jyoken_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aplngJyoken_MeisaiCount	'明細件数
	Dim apJyoken_JyokenId		'登録条件ID
	Dim apstrKaikeiTanni		'会計単位
	Dim apblnUserMasterFlag		'UM_Kユーザーマスタに存在するか否か[True:存在/False:存在しない]
	
	Dim apstrMKaikeiTanniData()
	Dim aplngMKaikeiTanniCount
%>

<%
Function afInitialize_Jyoken()
'************************************************************************
'*  関数名　　: Function afInitialize_Jyoken() 
'*  機能概要　: 条件入力画面の初期処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.11.6 新規作成 by 神田
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
On Error Resume Next
	
	afInitialize_Jyoken = False
	
	
	'--------------------------------------------------
	' 引継値を取得
	'--------------------------------------------------
	aplngJyoken_MeisaiCount = 0
	If Trim(CStr(Request("hidMeisaiCount"))) <> "" Then
		aplngJyoken_MeisaiCount = CLng(Trim(CStr(Request("hidMeisaiCount"))))
	End If
	
	
	'--------------------------------------------------
	' 今から入力する検索条件の条件IDを取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT IsNull(MAX(検索ID), 0) + 1 AS 検索ID"
	xSql = xSql & "  FROM WUR_K_見積検索条件 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken(jyoken_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
	End Select
	apJyoken_JyokenId = CLng(xTempTbl(0, 0))
	'検索条件戻るフラグが立っている場合、インデックスを一つ戻す
	If Trim(CStr(Request("hidJyokenReturnFlag"))) = "1" Then
		If apJyoken_JyokenId > 0 Then
			apJyoken_JyokenId = apJyoken_JyokenId - 1
		End If
	End If
	
	'--------------------------------------------------
	' jyoken/include.aspの検索条件の表示前処理関数を呼び出し
	'--------------------------------------------------
	If Not afInitialize_Jyoken_AllJyoken(Session.SessionID, agstrDefault_WorkDateTime, apJyoken_JyokenId) Then
		Exit Function
	End If
	
	
	'会計単位マスタ情報取得
	If Not afGetMKaikeiTanniData() Then
		Exit Function
	End If
	
	'ユーザー情報取得
	If Not afGetMUserData() Then
		Exit Function
	End If
	
	'正常終了
	afInitialize_Jyoken = True
	
End Function
%>

<%
Function afGetMKaikeiTanniData()
'************************************************************************
'*  関数名　　: Function afGetMKaikeiTanniData() 
'*  機能概要　: UM_K会計単位マスタの取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.11.6 新規作成 by 神田
'************************************************************************
	Dim xSql
	
	afGetMKaikeiTanniData = False
	
	
	'--------------------------------------------------
	' 今から入力する検索条件の条件IDを取得
	'--------------------------------------------------
	xSql = "SELECT"
	xSql = xSql & " [会計単位]"
	xSql = xSql & ",[会計単位名] AS 名称"
	xSql = xSql & " FROM [UM_K会計単位マスタ] WITH (NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = " & Session("wk_ComCd")
	If Session("KokubuGroupType") = "1" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [UM_Kユーザーマスタ]"
		xSql = xSql & " WHERE [UM_Kユーザーマスタ].[会計単位] = [UM_K会計単位マスタ].[会計単位]"
		xSql = xSql & " AND [UM_Kユーザーマスタ].[仕入先CD] = " + Session("wk_ComCd")
		xSql = xSql & " AND [UM_Kユーザーマスタ].[ユーザーID] = '" + Session("SSOLogonID") & "'"
		xSql = xSql & ")"
	Else
		xSql = xSql & " AND [予備エリア１] <> 1"
	End If
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, aplngMKaikeiTanniCount, apstrMKaikeiTanniData, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afGetMKaikeiTanniData(jyoken_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 2
			Call csOutputLogTxt(err.number, "afGetMKaikeiTanniData(jyoken_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
	End Select

	
	'正常終了
	afGetMKaikeiTanniData = True
	
End Function
%>

<%
Function afGetMUserData()
'************************************************************************
'*  関数名　　: Function afGetMUserData()
'*  機能概要　: UM_Kユーザーマスタの取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.11.6 新規作成 by 神田
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xData()
	
	afGetMUserData = False
	
	
	'--------------------------------------------------
	' 今から入力する検索条件の条件IDを取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 会計単位"
	xSql = xSql & "  FROM UM_Kユーザーマスタ WITH(NOLOCK) "
	xSql = xSql & " WHERE 仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND ユーザーID = '" & Session("SSOLogonID") & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xCount, xData, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afGetMUserData(jyoken_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_DATA_NONE
			'データ無し時も、処理続行
			apblnUserMasterFlag = False
		Case SQL_SUCCESS
			apstrKaikeiTanni = xData(0, 0)
			apblnUserMasterFlag = True
	End Select


	'正常終了
	afGetMUserData = True
	
End Function
%>
