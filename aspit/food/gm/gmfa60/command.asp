<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 003
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/02/18 Ver 001 版数を001とする  by toho大森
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
function imgKensaku1(){
	document.imgKensaku.src="../images/kensaku_on.gif";}
function imgKensaku2(){
	document.imgKensaku.src="../images/kensaku.gif";}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}
function imgKoushin1(){
	document.imgKoushin.src="../images/koushin_on.gif";}
function imgKoushin2(){
	document.imgKoushin.src="../images/koushin.gif";}

//プログラム終了確認
function afAskEnd(){
	<% csAskEnd "アスピットメニュー選択" %>
	return true;
}

//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<%
Dim apCommandPhase

apCommandPhase = Request("hidCommandPhase")
if apCommandPhase="" then apCommandPhase=1
%>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--再検索ボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensaku.gif" name="imgKensaku" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<%select case apCommandPhase
		  Case "1" '初期表示%>
			<!--更新ボタン(使用不可)-->
			<td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%case else '検索結果表示後%>
			<!--更新ボタン(使用可)-->
			<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="parent.fraMeisai.frmMenu.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%end select%>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>

	<!--再検索-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
