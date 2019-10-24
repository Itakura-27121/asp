<!-- Rev11.7.24 jyoken_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aplngJyoken_MeisaiCount	'明細件数
	Dim apJyoken_JyokenId		'登録条件ID
	
%>

<%
Function afInitialize_Jyoken()
'************************************************************************
'*  関数名　　: Function afInitialize_Jyoken() 
'*  機能概要　: 条件入力画面の初期処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.7.24 新規作成 by 鈴木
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
	xSql = xSql & "  FROM WM_DFS検索条件"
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
	
	'正常終了
	afInitialize_Jyoken = True
	
End Function
%>
