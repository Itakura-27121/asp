<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'*                  : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) 
{
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgHakko1()
{
    if (afIsEnabled(document.imgHakko)) {
		document.imgHakko.src="../images/hakko_on.gif";
	}
}
function imgHakko2()
{
    if (afIsEnabled(document.imgHakko)) {
        document.imgHakko.src="../images/hakko.gif";
	}
}
function imgSaihakko1()
{
    if (afIsEnabled(document.imgSaihakko)) {
        document.imgSaihakko.src="../images/saihakko_on.gif";
	}
}
function imgSaihakko2()
{
    if (afIsEnabled(document.imgSaihakko)) {
        document.imgSaihakko.src="../images/saihakko.gif";
	}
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

// 発行ボタン/再発行ボタンの有効化
function asEnableButtons()
{
    imgHakko.removeAttribute("disabled");
	imgHakko.src = "../images/hakko.gif";
	imgSaihakko.removeAttribute("disabled");
	imgSaihakko.src = "../images/saihakko.gif";
}
// 発行ボタン/再発行ボタンの無効化
function asDisableButtons()
{
    imgHakko.setAttribute("disabled", true);
	imgHakko.src = "../images/hakko_disable.gif";
	imgSaihakko.setAttribute("disabled", true);
	imgSaihakko.src = "../images/saihakko_disable.gif";
}
// 発行ボタンの処理
function afHakko()
{
    if (afIsEnabled(document.imgHakko)) {
        if (parent.fraKensaku.afCheckCondition()) {
            asDisableButtons();
            parent.fraKensaku.afCloseSubWin();
            parent.fraKensaku.document.frmKensaku.hidPhase.value = "9"
            parent.fraKensaku.document.frmKensaku.submit();
        }
    }
}
// 再発行ボタンの処理
function afSaihakko()
{
    if (afIsEnabled(document.imgSaihakko)) {
        if (parent.fraKensaku.afCheckCondition()) {
            asDisableButtons();
            parent.fraKensaku.afCloseSubWin();
            parent.fraKensaku.document.frmKensaku.hidPhase.value = "0"
            parent.fraKensaku.document.frmKensaku.submit();
        }
    }
}
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "請求書発行" %>
	return true;
}
-->
</script>
<%
call csSetCookie
call csGetCookie
%>
</head>
<body>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" VALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--発行ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
			<img src="../images/hakko.gif" name="imgHakko" alt="発行"
			 onclick="afHakko()" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<tr>
		<!--再発行ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="imgSaihakko1()" onMouseOut="imgSaihakko2()">
			<img src="../images/saihakko.gif" name="imgSaihakko" alt="再発行"
			 onclick="afSaihakko()" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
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
	<!--メニュー画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ログインID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</td>
</tr>
</table>
</body>
</html>

