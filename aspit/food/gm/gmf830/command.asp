<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/30 Ver 001 版数を001とする  by 宮城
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
<script Language="JavaScript">
<!--

//コマンドボタン動作処理
function imgKensaku1()
{
if (document.imgKensaku.disabled==false){
	document.imgKensaku.src="../images/kensaku_on.gif";}
}
function imgKensaku2()
{
if (document.imgKensaku.disabled==false){
	document.imgKensaku.src="../images/kensaku.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "店舗住所マスタ" %>
	return true;
}
function asjCmdDisable(){
	document.imgKensaku.src="../images/kensaku_disable.gif";
	document.imgKensaku.disabled=true;
}
function asjCmdEnable(){
	document.imgKensaku.src="../images/kensaku.gif";
	document.imgKensaku.disabled=false;
}

history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<%'4=店舗,3=本部
		if cint(Session("WK_ComType"))=3 then%>
			<tr>
				<!--再検索ボタン(使用可)-->
				<td NOWRAP><a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensaku.gif" name="imgKensaku" alt="再検索" onclick="asjCmdDisable();frmKensaku.submit();asjCmdEnable();" border="0" WIDTH="90" 
				HEIGHT="18"></td></a></tr>
		<%else%>
			<tr>
				<!--再検索ボタン(使用不可)-->
				<td NOWRAP>
				<img SRC="../images/kensaku_disable.gif" name="imgKensaku" alt="再検索不可" border="0" WIDTH="90" 
				HEIGHT="18"></td></a></tr>
		<%end if%>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
			onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"
			onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>

	<!--再検索-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" 
	target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
