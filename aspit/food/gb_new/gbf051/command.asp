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
'*  更新履歴    : 2001/08/06 Ver 001 版数を001とする  by 山村
'*              : 2005/03/29 Rev 5.3.29 FC対応 by nishimura
'*              : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'*              : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afUpdateimg1(){
	if (afIsEnabled(document.imgUpdateimg)) {
		imgUpdateimg.src="../images/koushin_on.gif";
	}
}
function afUpdateimg2(){
	if (afIsEnabled(document.imgUpdateimg)) {
		imgUpdateimg.src="../images/koushin.gif";
	}
}
function afSearchimg1(){
	if (afIsEnabled(document.imgSearchimg)) {
		imgSearchimg.src="../images/kensakukaishi_on.gif";
	}
}
function afSearchimg2(){
	if (afIsEnabled(document.imgSearchimg)) {
		imgSearchimg.src="../images/kensakukaishi.gif";
	}
}
function ajOnAllUpdate(){
	if (afIsEnabled(document.imgAllUpdate)) {
		imgAllUpdate.src="../gbf050/images/kyousei_on.gif";
	}
}
function ajOffAllUpdate(){
	if (afIsEnabled(document.imgAllUpdate)) {
		imgAllUpdate.src="../gbf050/images/kyousei.gif";
	}
}
function afMenuimg1() {
	document.imgMenuimg.src="../images/menu_on.gif";
}
function afMenuimg2() {
	document.imgMenuimg.src="../images/menu.gif";
}
function afTopimg1() {
	document.imgTopimg.src="../images/top_on.gif";
}
function afTopimg2() {
	document.imgTopimg.src="../images/top.gif";
}
//待ち画面ウインドウ表示
var dialogWin;
function ShowWaitWindow(apIdx){
    var xTop = window.screenY + ((window.outerHeight - 40) / 2);
    var xLeft = window.screenX + ((window.outerWidth - 600) / 2);
    dialogWin = window.open("../gbf050/wait.asp?hidPhase=" + apIdx, "", "width=600,height=40,top=" + xTop + ",left=" + xLeft);
}
function asWinClose()
{
	dialogWin.close()
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "勤怠入力" %>
	return true;
}

//-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" height="100%" width="100%" >
	<tr>
		<td  align="center" valign="center">
		<table border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afSearchimg1()" onMouseOut="afSearchimg2()">
				<img src="../images/kensakukaishi.gif" name="imgSearchimg" alt="検索" onclick="parent.fraSearch.afSearch();" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--更新ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afUpdateimg1()" onMouseOut="afUpdateimg2()">
				<img src="../images/koushin_disable.gif" name="imgUpdateimg" alt="更新" onclick="parent.fraList.afCheck(0);" disabled border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--強制更新ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="ajOnAllUpdate()" onMouseOut="ajOffAllUpdate()">
				<img src="../gbf050/images/kyousei_disable.gif" name="imgAllUpdate" alt="全更新" onclick="parent.fraList.ajAllUpd(1);parent.fraList.afCheck(1);" disabled border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る"  
				 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る"  
				 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a></tr>

			<!--更新-->
			<form action="list_search.asp" method="POST" name="frmUpdate" target="fraList" onsubmit="return false">
				<input type="hidden" name="hidPhase" value="2"></form>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>	
	
		</table></td></tr>
	</table>

</body>
</html>

