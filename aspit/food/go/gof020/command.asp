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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2000/02/20 Ver 001 版数を001とする  by 林田
'*              : 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=GO_STYLESHEET%>">
</head>

<%call csSetCookie%>

<script Language="JavaScript">
<!--

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1(){
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2(){
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.src="../images/kensakukaishi.gif";
    }
}

function afKousinimg1(){
	if (afIsEnabled(document.imgKousin)) {
		document.imgKousin.src="../images/koushin_on.gif";
	}
}
function afKousinimg2(){
	if (afIsEnabled(document.imgKousin)) {
		document.imgKousin.src="../images/koushin.gif";
	}
}

function afMenuimg1(){
	imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2(){
	imgMenu.src="../images/menu.gif";
}
function afTopimg1(){
	imgTop.src="../images/top_on.gif";
}
function afTopimg2(){
	imgTop.src="../images/top.gif";
}

//ｴﾗｰﾁｪｯｸ
function afErrChk()
{
	parent.fraList.asSetCookie();
	if(parent.fraList.afErrChk()==false){return false};
	return true;
	
}

function asKensakuChk()
{
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif";

        if(afErrChk()){
            parent.fraList.document.frmSearch.submit();
        }
        else{
            imgKensaku.removeAttribute("disabled");
            imgKensaku.src="../images/kensakukaishi.gif";
        }
    }
    else{
        imgKensaku.removeAttribute("disabled");
        imgKensaku.src="../images/kensakukaishi.gif";
    }
}

function asOnClickKoushin()
{
    if (afIsEnabled(document.imgKousin)) {
        imgKousin.setAttribute("disabled", true);
        imgKousin.src="../images/koushin_disable.gif";

        if(parent.fraMeisai.afCheckData()== true){
            parent.fraMeisai.document.frmAction.hidPhaseFlg.value=3;
            parent.fraMeisai.document.frmAction.submit();
        }
        else{
            imgKousin.removeAttribute("disabled");
            imgKousin.src="../images/koushin.gif";
        }
    }
    else{
        imgKousin.removeAttribute("disabled");
        imgKousin.src="../images/koushin.gif";
    }
}

//終了MSG
function askEnd()
{
	<% csAskEnd "入金入力" %>
	return true;
}

//-->
</script>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr><td NOWRAP>
		<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18" onclick="asKensakuChk();"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afKousinimg1()" onMouseOut="afKousinimg2()">
			<img SRC="../images/koushin_disable.gif" name="imgKousin" alt="更新" border="0" WIDTH="90" HEIGHT="18" onclick="asOnClickKoushin()" disabled></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" border="0" WIDTH="90" HEIGHT="18" onclick="if(askEnd()){frmMenu.submit();}"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>

	</td></tr>
	</table>
</body>
</html>
