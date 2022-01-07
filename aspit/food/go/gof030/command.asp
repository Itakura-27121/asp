<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*                  : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgExec1()
{
    if (afIsEnabled(document.imgExec)){
		document.imgExec.src="../images/jikko_on.gif";
	}
}
function imgExec2()
{
    if (afIsEnabled(document.imgExec)){
        document.imgExec.src="../images/jikko.gif";
	}
}
function imgKakutei1()
{
    if (afIsEnabled(document.imgKakutei)){
        document.imgKakutei.src="../images/kakutei_on.gif";
	}
}
function imgKakutei2()
{
    if (afIsEnabled(document.imgKakutei)){
        document.imgKakutei.src="../images/kakutei.gif";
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

// 検索ボタンのみの有効化
function asEnableKensakuButton()
{
    imgKensaku.removeAttribute("disabled");
	imgKensaku.src = "../images/kensakukaishi.gif";
}

// 実行ボタンの有効化
function asEnableButtons()
{
    imgKensaku.removeAttribute("disabled");
	imgKensaku.src = "../images/kensakukaishi.gif";
	imgExec.removeAttribute("disabled");
	imgExec.src = "../images/jikko.gif";
	imgKakutei.removeAttribute("disabled");
	imgKakutei.src = "../images/kakutei.gif";
}
// 実行ボタンの無効化
function asDisableButtons()
{
    imgKensaku.setAttribute("disabled", true);
	imgKensaku.src = "../images/kensakukaishi_disable.gif";
	imgExec.setAttribute("disabled", true);
	imgExec.src = "../images/jikko_disable.gif";
	imgKakutei.setAttribute("disabled", true);
	imgKakutei.src = "../images/kakutei_disable.gif";
}
// 検索ボタンの処理
function afKensaku()
{
    if (afIsEnabled(document.imgKensaku)){
        if (parent.fraKensaku.afCheckCondition()) {
            asDisableButtons();
            parent.fraKensaku.document.frmKensaku.hidPhase.value = "0"
            console.log("検索押した");
            parent.fraKensaku.document.frmKensaku.submit();
        }
    }
}
// 実行ボタンの処理
function afExec()
{
    if (afIsEnabled(document.imgExec)){
		asDisableButtons();
		parent.fraMeisai.frmMeisai.hidPhase.value=2;
		console.log("実行押した");
		parent.fraMeisai.frmMeisai.submit();
	}
}
// 確定ボタンの処理
function afKakutei()
{
    if (afIsEnabled(document.imgKakutei)){
		if (confirm("確定処理を行いますか？")==true){
			asDisableButtons();
			parent.fraMeisai.frmMeisai.hidPhase.value=9;
			console.log("確定押した");
			parent.fraMeisai.frmMeisai.submit();
		}
	}
}
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "請求処理" %>
	return true;
}
-->
</script>
</head>
<body>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" VALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--検索ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索"
			 onclick="afKensaku()" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<tr>
		<!--実行ボタン(使用不可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="imgExec1()" onMouseOut="imgExec2()">
			<img src="../images/jikko_disable.gif" name="imgExec" alt="実行"
			 onclick="afExec()" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
	</tr>
	<tr>
		<!--確定ボタン(使用不可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKakutei1()" onMouseOut="imgKakutei2()">
			<img src="../images/kakutei_disable.gif" name="imgKakutei" alt="請求確定処理"
			 onclick="afKakutei()" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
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

