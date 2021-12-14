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
'*  更新履歴    : 2004/03/26 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afExecimg1(){
	if (afIsEnabled(document.imgExec)) {
		document.imgExec.src="../images/jikko_on.gif";
	}
}
function afExecimg2(){
	if (afIsEnabled(document.imgExec)) {
		document.imgExec.src="../images/jikko.gif";
	}
}
function afMenuimg1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2(){
	document.imgMenu.src="../images/menu.gif";
}
function afTopimg1(){
	document.imgTop.src="../images/top_on.gif";
}
function afTopimg2(){
	document.imgTop.src="../images/top.gif";
}

function afChkSearch(){
	if (parent.fraList.frmList.selShime.value==''){
		alert("締日を選択してください");
		return false;}
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgExec.setAttribute("disabled", true);
	document.imgExec.src="../images/jikko_disable.gif";
	parent.fraList.frmList.submit();
}

function afChkData(){
	parent.fraMeisai.frmMeisai.hidPhase.value=1;
	parent.fraMeisai.frmMeisai.submit();
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "ＦＣ買掛締" %>
	return true;
}
//-->
</script>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr><td NOWRAP>
	<!--コマンドボタン-->
	<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--検索ボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afChkSearch();" border="0" WIDTH="90" HEIGHT="18"></td></a>	</tr>
		<!--実行ボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
			<img SRC="../images/jikko.gif" name="imgExec" alt="実行" onclick="afChkData();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr>
	</table>
</body>

</html>
