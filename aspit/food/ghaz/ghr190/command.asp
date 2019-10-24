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
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ部表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/17 Ver 001 版数を001とする  by yamamura 
'*  更新履歴　    : 2007/03/23 Rev 7.3.23 ｸｯｷｰ処理の追加     by 飯塚
'*				  : 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	
	
//コマンドボタン動作処理
function preview1(){
	if (document.preview.disabled==false){document.preview.src="../images/preview_on.gif";}
}
function preview2(){
	if (document.preview.disabled==false){document.preview.src="../images/preview.gif";}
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
function afPreview(intPhase,pPop){
	if (parent.fraList.afShiteiChk(intPhase) == false) {
		return;
	}
	//設定で再出力する場合は出力方法の値を非ポップアップに設定
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=0;
	}
	parent.fraList.frmSearch.action='../ghr190/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.target='fraMeisai'
	parent.fraList.frmSearch.submit();
	//設定で再出力する場合は出力方法の値をポップアップに戻す
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=1;
	}

}
function afPreview_Pop(intPhase,pPop){
	if (parent.fraList.afShiteiChk(intPhase) == false) {
		return;
	}
	//設定で再出力する場合は出力方法の値をポップアップに設定
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=1;
	}
	
	document.preview.disabled=false;
	document.preview.src="../images/preview.gif";

	parent.fraList.frmSearch.action='../ghr190/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.target='fraMeisai'
	parent.fraList.frmSearch.submit();
	//設定で再出力する場合は出力方法の値を非ポップアップに戻す
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=0;	
	}

}

function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "入荷予定一覧" %>
	return true;
}

// ｳｲﾝﾄﾞｳを閉じる
var Win
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
//-->
</script>
</head>

<%
	Call csSetCookie()
	Call csGetCookie()
%>

<body onunload="asWindowChk();">

	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr height="100%"><td width="100%" nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<!--プレビューボタン(使用可)-->
		<td NOWRAP ALIGN="center">
			<a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
			<img SRC="../images/preview.gif" name="preview" alt="プレビュー" 
			onclick="if(parent.fraList.afPopChk()){asWindowChk();afPreview(0);}else{asWindowChk();afPreview_Pop(0);}"
			border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<tr>
	    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){asWindowChk();frmMenu.submit();}" border="0" width="90px" height="18px"></td></a></tr>
	<tr>
	    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){asWindowChk();frmLogin.submit();}" border="0" width="90px" height="18px"></td></a></tr>
	</table>
	</td></tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>

</body>
</html>