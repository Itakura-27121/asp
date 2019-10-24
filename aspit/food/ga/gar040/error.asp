<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  版数		: 001
'*  機能概要	: エラー画面を表示
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<%
	Dim xMsg
	
	Select Case CInt(Trim(CStr(Request("errorCd"))))
		Case 1
			xMsg = "企業マスタより決算月・決算日を取得できませんでした"
		Case 2
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case SQL_DATA_NONE
			xMsg = "検索データがありませんでした"
		Case SQL_NG
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<font color="red" size="4"><strong><%= xMsg%><br></strong></font>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		<input type="submit" value="ﾒﾆｭｰに戻る" style="height:25px; width:100px">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>