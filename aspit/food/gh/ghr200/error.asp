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
'*  版数		: 002
'*  機能概要	: ｴﾗｰを表示
'*  備考		:
'*  更新履歴	: 2004/03/24 Ver 001 版数を001とする  by 山村
'*				: 2008/01/16 Ver 8.1.16 ボタンを「ﾒﾆｭｰに戻る」⇒「閉じる」に修正 by 飯塚
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'************************************************************************
	Dim xMsg
	
	Select Case CInt(Trim(CStr(Request("hiErr"))))
		Case 1
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case 2
			xMsg = "科目マスタに必要なデータが存在しませんでした"
		Case 3
			xMsg = "発注入力項目設定マスタに必要なデータが存在しませんでした"
		Case 4
			xMsg = "メニュー分類マスタに必要なデータが存在しませんでした"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
// ウインドウを閉じる
function afWindowClose()
{
	top.window.close();
}
-->
</script>
<title>該当データなしまたはDBエラー</title>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center><b><font color="red" size="4"><%= xMsg%></font></b>
		<p>
		<!--画面を閉じる-->
		<input type="button" value="閉じる" onclick="afWindowClose();" style="height:25px; width:100px;">
		</center>
	</td>
</tr>
</table>
</body>
</html>
