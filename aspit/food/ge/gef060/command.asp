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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*                : 2007/02/15 Rev7.2.16 新勤怠対応 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgKoushin1() {
	if(document.imgKoushin.disabled == false) {
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function imgKoushin2() {
	if(document.imgKoushin.disabled == false) {
		document.imgKoushin.src="../images/koushin.gif";
	}
}
function afMenuimg1() {
	if(document.imgMenu.disabled == false) {
		document.imgMenu.src="../images/menu_on.gif";
	}
}
function afMenuimg2() {
	if(document.imgMenu.disabled == false) {
		document.imgMenu.src="../images/menu.gif";
	}
}
function afTopimg1() {
	if(document.imgTop.disabled == false) {
		document.imgTop.src="../images/top_on.gif";
	}
}
function afTopimg2() {
	if(document.imgTop.disabled == false) {
		document.imgTop.src="../images/top.gif";
	}
}
function asDisable(apMode) {
	if(apMode == 0) {
		document.imgKensaku.src = "../images/kensakukaishi_disable.gif";
		document.imgKensaku.disabled = true;
		document.imgKoushin.src = "../images/koushin_disable.gif";
		document.imgKoushin.disabled = true;
	} else if(apMode == 1) {
		document.imgKensaku.src = "../images/kensakukaishi.gif";
		document.imgKensaku.disabled = false;
		document.imgKoushin.src = "../images/koushin.gif";
		document.imgKoushin.disabled = false;
	} else {
		document.imgKensaku.src = "../images/kensakukaishi.gif";
		document.imgKensaku.disabled = false;
		document.imgKoushin.src = "../images/koushin_disable.gif";
		document.imgKoushin.disabled = true;
	}
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "シフト入力" %>
	return true;
}

//-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
					onclick="asDisable(0);parent.fraSearch.afSearch();" 
					border="0" width="90px" height="18px"></td></a></tr>
<%
		select case Request("hidCommandPhase")
		Case "1"
		'検索結果表示後	
%>
			<!--更新ボタン(使用可)-->
			<tr>
				<td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
				<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" border="0" WIDTH="90" HEIGHT="18"
				onclick="asDisable(0);parent.fraMeisai.afUpdate();"></a></td></tr>
<%
		case else
		'初期表示	
%>
		<!--更新ボタン(使用不可)-->
			<tr>
				<td align="center" NOWRAP>
				<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
		end select
%>			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a></tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>
