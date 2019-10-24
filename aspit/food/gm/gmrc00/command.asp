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
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : 2005/03/24 Ver 001 版数を001とする  by 元野
'************************************************************************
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
function imgPreview1(){
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview_on.gif";}
}
function imgPreview2(){
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview.gif";}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

function askEnd()
{
	
	//プログラム終了確認
	<% csAskEnd "配送確認カレンダ" %>
	return true;
}

function afFrmInfo(pPop){
	
	//設定で再出力する場合は出力方法の値を一時的に変更
	if(pPop == 1){
		parent.fraList.document.frmSearch.hidPop.value=0;	
	}else{
		if(pPop == 2){
			parent.fraList.document.frmSearch.hidPop.value=1;		
		}
	}
	parent.fraList.frmSearch.action = "../gmrc00/crw.asp?hidPage=" + csGetCookie("hidPage") + "&hidDate=" + csGetCookie("hidDate") + "&hidTime=" + csGetCookie("hidTime");
	parent.fraList.ajSearch();
	
	//設定で再出力する場合は出力方法の値を戻す
	if(pPop == 1){
		parent.fraList.document.frmSearch.hidPop.value=1;
	}else{
		if(pPop == 2){
			parent.fraList.document.frmSearch.hidPop.value=0;
		}
	}
}
function afSetCookie() {
	var apTemp;

	var xintPop       = parent.fraList.frmSearch.hidPop.value;
	csSetCookie("DefaultPop", xintPop);		
			
<%	Select Case CLng(Session("wk_ComType")) %>
<%		Case 3 %>
			// 本部ログイン時のみ
			if(parent.fraList.frmSearch.rdoDisp[0].checked == true) {
				apTemp = 0;
			} else {
				apTemp = 1;
			}
			
			csSetCookie("DefaultHyoujiTani", apTemp);
			
<%	End Select %>

}

//-->
</script>

<%
call csGetCookie	'クッキー取得関数の呼び出し
Call csSetCookie
%>
</head>

<body onunload="parent.fraList.asWindowChk();">

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td NOWRAP>
	<!--コマンドボタン-->
	<table ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<!--プレビューボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgPreview1()" onMouseOut="imgPreview2()">
		<img SRC="../images/preview.gif" name="imgPreview" alt="プレビュー" border="0" WIDTH="90" HEIGHT="18"
			onclick="afSetCookie();parent.fraList.asWindowChk();parent.fraList.ajSearch();"></a></td></tr>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr><td NOWRAP ALIGN="center">
		<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
	<tr><td NOWRAP ALIGN="center">
		<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>
	</td></tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>

