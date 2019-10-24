<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@	 : 2001/02/02 Ver 001 ?A???d001?A??E?e  by ????
'*				 : 2001/03/09 Ver 002 ?f?t?H???g?\?|?I?I?X?@by ?R?o
'*				 : 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
function afShinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "客層マスタ" %>
	return true;
}
//-->
</script>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
	<!--新規登録ボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>

		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% End If %>
	
	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="2">
	</form>
	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	<% End If %>
	</table>
</body>
</html>
