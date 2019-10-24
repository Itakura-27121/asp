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
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1(){
	if (imgKensaku.disabled==false){
		imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2(){
	if (imgKensaku.disabled==false){
		imgKensaku.src="../images/kensakukaishi.gif";}
}
function afExecimg1(){
	if (imgExec.disabled==false){
		imgExec.src="../images/jikko_on.gif";}
}
function afExecimg2(){
	if (imgExec.disabled==false){
		imgExec.src="../images/jikko.gif";}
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

function jfImgControl(){
	imgKensaku.disable=true;
	imgExec.disable=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgExec.src="../images/jikko_disable.gif";
}

function jfExecute(){
	if (parent.fraMeisai.afSentakuOnCheck()==true){
		if (confirm("買掛締を行います。よろしいですか？")==true){
			parent.fraMeisai.frmIchiran.submit();}
	}else{
		alert("締対象を選択してください")
	}											
}

//締日パターンチェック
function jfSearch(){
	var jIdx=0;
	var jRowCnt = parent.fraList.document.frmSearch.selShimebiList.length;

	parent.fraList.asSetCookie();
	//1件も選択されていない場合エラー
	for (jIdx=0;jIdx<jRowCnt;jIdx++){
		if (parent.fraList.document.frmSearch.selShimebiList[jIdx].selected == true){
			jfImgControl();
			parent.fraList.document.frmSearch.submit();
			return true;
		}
	}
	if (jRowCnt <= jIdx){
		alert("締日パターンを選択してください");
		parent.fraList.document.frmSearch.selShimebiList.focus();
		return false;
	}
	
	
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "買掛締" %>
	return true;
}
//-->
</script>
</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr><td NOWRAP>
	<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="jfSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
			<img SRC="../images/jikko_disable.gif" name="imgExec" alt="実行" onclick="jfExecute();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</table>
</body>
</html>
