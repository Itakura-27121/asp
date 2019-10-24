<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Dim ShoriMode
Dim kirikaeUrl
Dim kirikaeImg
Dim kirikaeImgOn
Dim kirikaeAlt
Const MENU_MODE="menu"
Const TENPO_MODE="tenpo"

if Request("type") <> TENPO_MODE then
	ShoriMode = "menu"
	kirikaeUrl = "default.asp?type=tenpo"
	kirikaeImg = "../images/TenpoSitei.gif"
	kirikaeImgOn = "../images/TenpoSitei_on.gif"
	kirikaeAlt = "店舗指定"
else
	ShoriMode = "tenpo"
	kirikaeUrl = "default.asp?type=menu"
	kirikaeImg = "../images/menusitei.gif"
	kirikaeImgOn = "../images/menusitei_on.gif"
	kirikaeAlt = "メニュー指定"
end if
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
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
function afKirikaeimg1()
{
document.imgKirikaeimg.src="<% =kirikaeImgOn %>";
}
function afKirikaeimg2()
{
document.imgKirikaeimg.src="<% =kirikaeImg %>";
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
// 初期ロード時の処理
function afOnloadFunction()
{
	var apintShiborikomiKensu = csGetCookie("Default<% =ShoriMode %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	frmShiborikomi.selHyoujiKensuList.value=apintShiborikomiKensu;
	frmShiborikomi.ShoriMode.value='<% =ShoriMode %>';
	frmShiborikomi.submit();
//	window.top.fraMeisai.location.href='../null.asp';
	// fraListについては、fraShiborikomi読み込み後に表示（fraListからfraShiborikomiを制御のため）
}
function afSaikensaku()
{
	
	var apintKensu = csGetCookie("Default<% =ShoriMode %>ListKensu");
	if (apintKensu=="") {
		apintKensu=5;
	}
	frmList.KensakuPhase.value='0';
	frmList.selHyoujiKensuList.value=apintKensu;
	frmList.ShoriMode.value='<% =ShoriMode %>';
	frmList.submit();
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "店舗実施メニュー選択マスタ" %>
	return true;
}
-->
</script>
<%
	call csGetCookie
%>
</head>
<body onload="afOnloadFunction()">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--再検索ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" onclick="afSaikensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<!--切り替えボタン(使用可)-->
		<td NOWRAP>
			<a href="<% =kirikaeUrl %>" target="_top" onMouseOver="afKirikaeimg1()" onMouseOut="afKirikaeimg2()">
			<img src="<% =kirikaeImg %>" name="imgKirikaeimg" alt="<% =kirikaeAlt %>" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<tr>
		<!--メニューに戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenuimg" alt="メニューに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a>
		</td>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a>
		</td>
	</tr>
	</table>
	<!--fraList表示切替の処理（再検索用）-->
	<form action="list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
		<input type="hidden" name="ShoriMode" value="<% =ShoriMode %>">
		<input type="hidden" name="KensakuPhase" value="0">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
	<!--fraShiborikomi表示切替の処理-->
	<form action="shiborikomi.asp" method="POST" name="frmShiborikomi" target="fraShiborikomi" onsubmit="return false">
		<input type="hidden" name="ShoriMode" value="<% =ShoriMode %>">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
	<!--メニュー画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ログインID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>
