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
'*  更新履歴		: 2002/09/12 Ver 001 版数を001とする  by 宮城
'*  　　　　	　　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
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
function imgMenu1(){
	imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	imgMenu.src="../images/menu.gif";}
	
function imgTop1(){
	imgTop.src="../images/top_on.gif";}
function imgTop2(){
	imgTop.src="../images/top.gif";}
	
function imgKakutei1(){
	imgUpLoad.src="../images/upload_on.gif";}
function imgKakutei2(){
	imgUpLoad.src="../images/upload.gif";}

function jDown_On(){
	imgDownload.src="../images/download_on.gif";}
function jDown_Off(){
	imgDownload.src="../images/download.gif";}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "店舗メニューアップロード" %>
	return true;
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKakutei1()" onMouseOut="imgKakutei2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="parent.fraSerch.frmUpLoad.hidULDLFlg.value=0;parent.fraSerch.frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="jDown_On()" onMouseOut="jDown_Off()">
				<img SRC="../images/download.gif" name="imgDownload" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="parent.fraSerch.frmUpLoad.hidULDLFlg.value=1;parent.fraSerch.frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<% End If %>

		</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
