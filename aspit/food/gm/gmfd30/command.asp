<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Dim shiteiType
Dim kirikaeUrl
Dim kirikaeImg
Dim kirikaeImgOn
Dim kirikaeAlt
if Request("type") = "menu" then
	shiteiType = "menu"
	kirikaeUrl = "default.asp?type=bunrui"
	kirikaeImg = "../images/bunruisitei.gif"
	kirikaeImgOn = "../images/bunruisitei_on.gif"
	kirikaeAlt = "分類指定"
else
	shiteiType = "bunrui"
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
	var apintShiborikomiKensu = csGetCookie("Default<% =shiteiType %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	frmShiborikomi.selHyoujiKensuList.value=apintShiborikomiKensu;
	frmShiborikomi.ShiteiType.value='<% =shiteiType %>';
	frmShiborikomi.submit();
	window.top.fraMeisai.location.href='../null.asp';
	// fraListについては、fraShiborikomi読み込み後に表示（fraListからfraShiborikomiを制御のため）
}
function afSaikensaku()
{
	var apintKensu = csGetCookie("Default<% =shiteiType %>ListKensu");
	if (apintKensu=="") {
		apintKensu=5;
	}
	frmList.KensakuPhase.value='0';
	frmList.selHyoujiKensuList.value=apintKensu;
	frmList.ShiteiType.value='<% =shiteiType %>';
	frmList.submit();
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニュー分類選択マスタ" %>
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
			<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索"
			 onclick="afSaikensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<!--切り替えボタン(使用可)-->
		<td NOWRAP>
			<a href="<% =kirikaeUrl %>" target="_top" onMouseOver="afKirikaeimg1()" onMouseOut="afKirikaeimg2()">
			<img src="<% =kirikaeImg %>" name="imgKirikaeimg" alt="<% =kirikaeAlt %>"
			 border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<tr>
		<!--メニューに戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenuimg" alt="メニューに戻る"
			 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a>
		</td>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTopimg" alt="topに戻る"  
			 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a>
		</td>
	</tr>
	</table>
	<!--fraList表示切替の処理（再検索用）-->
	<form action="./list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
		<input type="hidden" name="ShiteiType" value="bunrui">
		<input type="hidden" name="KensakuPhase" value="0">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
	<!--fraShiborikomi表示切替の処理-->
	<form action="./shiborikomi.asp" method="POST" name="frmShiborikomi" target="fraShiborikomi" onsubmit="return false">
		<input type="hidden" name="ShiteiType" value="bunrui">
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

