<%@ Language=VBScript %><% Option Explicit %>
<%Response.Buffer = True%>

<%
'************************************************************************
'*  ファイル名	: sso.asp
'*  版数		: 001
'*  機能概要	: シングルサインオン用ASP
'*  備考		:
'*  更新履歴	: 2011/06/02 Ver 001 版数を001とする by 山村
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 24.9.2   V2A9-1013 商品情報検索 ユーザ判定仕様の変更（s-1313）by 村山
'************************************************************************

    Dim agintDefault_SystemId	'システムID
    Dim agintDefault_URL        'システム単位の遷移先URL
    Dim agintSso_LogName        'システム単位のログ名
    Dim agstrKokubuGroupType    '国分グループタイプのセッション情報保持用

	'■変数セット
    agintDefault_SystemId =	SYS_PORTAL_ID_ANSHIN	'システムID
    agintDefault_URL = "sff000/"					'システム単位の遷移先URL
    agintSso_LogName = "sfsso"						'システム単位のログ名

	'DB接続
	SESSION("DB_CONNECTSTRING_MSSQL_DFS") = DB_CONNECTSTRING_MSSQL_2ND
	If Not(cfConnectDatabaseSecond) Then
		Call csOutputLogTxt(Err.Number, "sso.asp:" & Err.Description , "Error",agintSso_LogName)
		Call cfCloseDatabase
		Response.clear()
		Call asErrMessageHTML()
		Response.end
	End If
	
	'国分グループ外判断セッション設定
	If afGetKokubuGroupType() = false Then
		Call cfCloseDatabase
		Response.clear()
		Call asErrMessageHTML()
		Response.end
	End If

    '国分グループタイプを遷移先用情報として保持
    agstrKokubuGroupType = SESSION("KokubuGroupType")
	
	Call cfCloseDatabase

%>
<!--#INCLUDE FILE="../../food/common_t/ssocommon.asp"-->
<%
		
Function afGetKokubuGroupType()
'************************************************************************
'*	関数名			: Function afGetKokubuGroupType
'*	機能概要		: 国分グループ外タイプの取得処理
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.8.8   新規作成 by tamura
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()

	afGetKokubuGroupType = False
	
	'SQL文
	xSql = " SELECT ISNULL(予備エリア１,'')  "
	xSql = xSql & "   FROM UM_Kユーザーマスタ WITH (NOLOCK) "
	xSql = xSql & "   LEFT JOIN UM_K会計単位マスタ WITH (NOLOCK) "
	xSql = xSql & "     ON UM_Kユーザーマスタ.仕入先CD   = UM_K会計単位マスタ.仕入先CD "
	xSql = xSql & "    AND UM_Kユーザーマスタ.会計単位   = UM_K会計単位マスタ.会計単位 "
	xSql = xSql & "  WHERE UM_Kユーザーマスタ.仕入先CD   =  " & Trim(CStr(Request("ssoKigyoCd")))
	xSql = xSql & "    AND UM_Kユーザーマスタ.ユーザーID = '" & Trim(CStr(Request("ssoUserID"))) & "'"

	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, false)
	Case SQL_NG,SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetKokubuGroupType(sso.asp):" & err.Description & "【SQL】" & xSql, "Error", agintSso_LogName)
		Session("KokubuGroupType") = ""
		Exit Function
	Case Else
		'SQL_SUCCESS
		Session("KokubuGroupType") = xTempTbl(0,0)
	End Select
	
	afGetKokubuGroupType = True
	
End Function

Sub asErrMessageHTML()
'************************************************************************
'*	関数名		: asErrMessageHTML()
'*	機能概要	: エラー画面
'*	引数		: 
'*	備考		:
'*  更新履歴	: Rev 13.8.8   新規作成 by tamura
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>エラー</title>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<body>
<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Response.Write(MSG_ERR001)
			%>
		<br></strong></font>
	</td>
</tr>
</table>	
</body>
</html>
<%
End Sub
%>