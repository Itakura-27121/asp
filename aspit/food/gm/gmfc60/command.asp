<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/02/20 Rev 6.2.23 新規作成 by Abe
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.imgKensakuimg.src="../images/kensaku.gif";
}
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
	<% csAskEnd "経費実績入力支援マスタ" %>
	return true;
}
-->
</script>
<body>
	<table valign="center" align="center" border="0" cellspacing="0" cellpadding="0" height="20px">
		<tr>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" onclick="frmTenpoList.submit();"
					border="0" width="90px" height="18px"></a></td></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}"
					border="0" width="90px" height="18px"></a></td></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}"
					border="0" width="90px" height="18px">
				</a></td></tr>

	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmTenpoList" target="fraTenpoList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="9">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>"
		method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</table>
</body>
</html>
