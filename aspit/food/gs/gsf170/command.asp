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
'*  ファイル名	: command.asp
'*  版数		: 003
'*  機能概要	: コマンド画面を表示
'*  備考		:
'*  更新履歴	: 2004/09/30 Rev 4.9.30 新規登録 by やまむら
'*				: 2004/11/09 Rev 4.11.9 処理ステータス見直し by やまむら
'*				: 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入実績ダウンロード</title>
</head>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afMenuimg1()
{
document.imgMenuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTopimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTopimg.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "仕入実績ダウンロード" %>
	return true;
}
//-->
</script>
</head>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" align="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--メニューに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="メニューに戻る"
				 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る"  
				 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<!--メニュー画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ログインID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

