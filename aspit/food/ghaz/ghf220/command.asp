<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2005/09/26 Rev 5.9.26 版数を001とする  by toho大森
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
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kekkakensaku_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kekkakensaku.gif";}
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";
}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
	document.imgTop.src="../images/top.gif";
}
function imgUpLoad1(){
	if (imgUpLoad.disabled==false){
		document.imgUpLoad.src="../images/upload_on.gif";}
}
function imgUpLoad2(){
	if (imgUpLoad.disabled==false){
		document.imgUpLoad.src="../images/upload.gif";}
}
function imgDL1(){
	document.imgDL.src="../images/file_on.gif";
}
function imgDL2(){
	document.imgDL.src="../images/file.gif";
}

//クッキー保存(検索ボタン押下時)
function afCookieSet()
{
	parent.fraList.asSetDispCnt(parent.fraList.document.frmSearch.selHyoujiKensuList.value);
	parent.fraList.asSetDispCnt2(parent.fraList.document.frmSearch.selHyoujiKensuList2.value);
	parent.fraList.asSetDispSort(parent.fraList.document.frmSearch.hidSort.value);
	parent.fraList.asSetDispMeisai(parent.fraList.document.frmSearch.hidMeisai.value);
}
//エラーチェック
//対象日チェック(検索ボタン押下時)
function afErrChk()
{
	//妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.TaishoFrom_Year", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Month", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Day" %>
			     
	<% csChkDate "parent.fraList.document.frmSearch.TaishoTo_Year", _
			     "parent.fraList.document.frmSearch.TaishoTo_Month", _
			     "parent.fraList.document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "parent.fraList.document.frmSearch.TaishoFrom_Year", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Month", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Day", _
					 "parent.fraList.document.frmSearch.TaishoTo_Year", _
					 "parent.fraList.document.frmSearch.TaishoTo_Month", _
					 "parent.fraList.document.frmSearch.TaishoTo_Day" %>

	document.imgKensaku.disabled = true;
	document.imgKensaku.src = "../images/kekkakensaku_disable.gif";
	document.imgUpLoad.disabled = true;
	document.imgUpLoad.src = "../images/upload_disable.gif";
	return true;
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "発注データアップロード" %>
	return true;
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--更新結果検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kekkakensaku.gif" name="imgKensaku" alt="更新結果検索"
				 onclick="if(afErrChk()){afCookieSet();parent.fraList.document.frmSearch.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ダウンロードボタン(使用可)-->
			<!--			<tr><td align="center" NOWRAP>				<a href="command.asp#" target="_self" onMouseOver="imgDL1()" onMouseOut="imgDL2()">				<img SRC="../images/file.gif" name="imgDL" alt="ﾌｧｲﾙﾚｲｱｳﾄﾀﾞｳﾝﾛｰﾄﾞ" onclick="frmDL.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>			-->
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../../gm/images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../../gm/images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ｱｯﾌﾟﾛｰﾄﾞ-->
		<form action="upload.asp" method="POST" name="frmUpLoad" target="fraMeisai"></form>
		<!--ﾀﾞｳﾝﾛｰﾄﾞ-->
		<form action="upload.asp?hidDL=1" method="POST" name="frmDL" target="fraMeisai"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
