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
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2011/04/07 Ver 001 版数を001とする  by oisi
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";}
}
function afKensakuimg2()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";}
}
function afDownloadimg1()
{
	if (imgDownload.disabled==false){
		document.imgDownload.src="../images/download_on.gif";}
}
function afDownloadimg2()
{
	if (imgDownload.disabled==false){
		document.imgDownload.src="../images/download.gif";}
}
function imgMenu1()
{
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
	document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
	document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "在庫帳票" %>
	
	return true;
}
function afPreview()
{
	parent.fraKensaku.asSetDefault();
	imgKensaku.disabled=true;
	imgKensaku.src="../images/preview_disable.gif";
	imgDownload.disabled=true;
	imgDownload.src="../images/download_disable.gif";
	parent.fraKensaku.frmKensaku.action='crw.asp?hidEditFlg=1';
	parent.fraKensaku.frmKensaku.submit();
}
function afDownload()
{
	parent.fraKensaku.asSetDefault();
	parent.fraKensaku.frmKensaku.action='crw.asp?hidEditFlg=2';
	parent.fraKensaku.frmKensaku.submit();
}
//-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキーセット関数の呼び出し
%>
<body>

	<table height="100%" width="100%">
	<tr><td valign="middle" ALIGN="center">
<%	'HTML文作成
	'初期表示
	%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
<!--
		<tr><td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" 
						onclick="if(parent.fraKensaku.afChkPreview()){afPreview();}" 
						border="0" width="90" height="18"></a></td></tr>
-->
		<!--CSVﾀﾞｳﾝﾛｰﾄﾞボタン(使用可)-->
<!--
		<tr><td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afDownloadimg1()" onMouseOut="afDownloadimg2()">
					<img src="../images/download.gif" name="imgDownload" alt="CSVﾀﾞｳﾝﾛｰﾄﾞ" 
						onclick="if(parent.fraKensaku.afChkPreview()){afDownload();}" 
						border="0" width="90" height="18"></a></td></tr>
-->
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	
	</td></tr></table>
		
</body>
</html>
