<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  版数		: 001
'*  機能概要	: 該当データ無しを表示
'*  備考		:
'*  更新履歴	: 2009/04/14 Rev 9.4.14 新規作成  by tamura
'*				: 2009/12/8 Rev 9.12.8 カロリー計算の補助機能を付加	by Seike
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>
<%
	Dim xMsg
	Select Case Trim(CStr(Request("errorCd")))
		Case "0"
			xMsg = "業態マスタに必要なデータがありませんでした"
		Case "1"
			xMsg = "店舗マスタに必要なデータがありませんでした"
		Case "3"
			xMsg = "検索データはありませんでした"
		Case "4"
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case "5"
			xMsg = "ﾒﾆｭｰｸﾞﾙｰﾌﾟが設定されていません"
		Case "6"
			xMsg = "ﾒﾆｭｰ部門が設定されていません"
		Case "7"
			xMsg = "業態マスタまたは店舗マスタに必要なデータがありませんでした"
		Case "99"
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<html>
<head>
<title>該当データなしまたはDBエラー</title>
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%= xMsg%><br></strong></font>
		<%If CInt(Request("Phase")) = 0 Then%>
		<p>
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
		</form>
		<%Else%>
		<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 100px" id=bunnton1 name=btnClose onclick="top.window.close();">
		<%End If%>
		</center>
	</td>
</tr>
</table>
</body>
</html>
