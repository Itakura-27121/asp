<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2007/12/05 Rev7.12.10 新規作成 by 安倍 
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1() {
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2() {
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afMenuimg1() {
	if (afIsEnabled(document.imgMenu)) {
		document.imgMenu.src="../images/menu_on.gif";
	}
}
function afMenuimg2() {
	if (afIsEnabled(document.imgMenu)) {
		document.imgMenu.src="../images/menu.gif";
	}
}
function afTopimg1() {
	if (afIsEnabled(document.imgTop)) {
		document.imgTop.src="../images/top_on.gif";
	}
}
function afTopimg2() {
	if (afIsEnabled(document.imgTop)) {
		document.imgTop.src="../images/top.gif";
	}
}
//プレビューボタン無効化
function asDisablePreviewButton() {
	imgKensaku.setAttribute("disabled", true);
	imgKensaku.src="../images/preview_disable.gif";
}
//プレビューボタン有効化
function asEnablePreviewButton() {
	imgKensaku.removeAttribute("disabled");
	imgKensaku.src="../images/preview.gif";
}
function afAskEnd() {
	//プログラム終了確認
	<% csAskEnd "シフト表" %>
	return true;
}
function afChk() {
	return true;
}
function afPreview() {
	parent.list.frmSearch.action='../ger160/crw.asp?hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.list.frmSearch.submit();
}
-->
</script>
</head>
<%
call csGetCookie
call csSetCookie
%>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
<!--			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="parent.list.afSearch()" border="0" width="90" height="18"></td></a>-->
			<img SRC="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="parent.list.afSearch()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</BODY>
</HTML>

