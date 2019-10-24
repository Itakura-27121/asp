<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<%
'************************************************************************
'*	ファイル名　: logoff.asp
'*  機能概要　　: ログオフ処理(Ajaxにて処理させる)
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*              : Rev 18.2.11 No.17_053  画面固定が利かない不具合対応 by 高木
'************************************************************************
%>

<%

	'メイン
	Call asMain


Sub asMain()


	'エラーCD初期化
	aplngErrorCd = 0

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = P_CON_ERR_DB_ERROR
	Else
		'データ取得
		Call asMain_Logoff()

		'DB接続解除
		Call cfCloseDatabase
	End If

	'画面作成
	Call asMakeHtml_Logoff()

End Sub
%>

<%
Sub asMain_Logoff()
'************************************************************************
'*  関数名　　: Sub asMain_Logoff()
'*  機能概要　: ログオフ処理メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql

	On Error Resume Next

	'引継ぎ項目の取得
	apstrCookieId = Request("hidCookieId")	'クッキーID
	aplngKigyoCd  = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd  = Request("hidTenpoCode")	'店舗CD


	If CStr(Request("hidPhase")) = "1" Then
		'●履歴に移す●●●
		xSql = ""
		xSql = xSql & " INSERT INTO B_履歴_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & " ( 変更日付 "
		xSql = xSql & " , 認証ID "
		xSql = xSql & " , 企業CD "
		xSql = xSql & " , 店舗CD "
		xSql = xSql & " , 開始日時 "
		xSql = xSql & " , 終了日時 "
		xSql = xSql & " , ﾕｰｻﾞID "
		xSql = xSql & " , 緯度 "
		xSql = xSql & " , 経度 "
		xSql = xSql & " , GrobalIP ) "
		xSql = xSql & " SELECT CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) AS 変更日時 "
		xSql = xSql & "      , 認証ID "
		xSql = xSql & "      , 企業CD "
		xSql = xSql & "      , 店舗CD "
		xSql = xSql & "      , 開始日時 "
		xSql = xSql & "      , CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) AS 終了日時 "
		xSql = xSql & "      , ﾕｰｻﾞID "
		xSql = xSql & "      , 緯度 "
		xSql = xSql & "      , 経度 "
		xSql = xSql & "      , GrobalIP "
		xSql = xSql & "   FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
		xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "asMain_Logoff(logoff.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		End If

		'●データ削除●●●
		xSql = ""
		xSql = xSql & " DELETE FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
		xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "asMain_Logoff(logoff.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		End If
	End If

End Sub
%>

<%
Sub asMakeHtml_Logoff()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Logoff()
'*  機能概要　: ログオフ・終了画面作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*            : Rev 18.2.11 No.17_053  画面固定が利かない不具合対応 by 高木
'************************************************************************
Dim xMessage

	xMessage = "画面を閉じてください"
	If aplngErrorCd <> 0 Then
		xMessage = asGetMessage_Error(aplngErrorCd)
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no">
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = JS_COMMON_JS_PATH %>"></script>
<%'* 共通部分のcss *
Call csIncludeCommonCssHtmlHeader()%>
<title><%= P_CON_TITLE %></title>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

<%	If aplngErrorCd = 0 Then%>

	//画面を閉じる
	window.close();

<%	End If%>

})

//-->
</script>
</head>

<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="95%">
	<tr valign="center">
		<td nowrap align="center">
			<font color="red"><strong><%=xMessage%></strong></font>
		</td>
	</tr>
</table>
</body>
</html>
<%
End Sub
%>