<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 本部受注照会のコマンドボタン部
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/12 Ver 001 版数を001とする  by 田中
'*                : 2010/03/25 Rev 10.3.25 帳票設定修正 by 田中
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	
//コマンドボタン動作処理
function preview1(){
	if (document.preview.disabled==false){
		document.preview.src="../images/preview_on.gif";}
}
function preview2(){
	if (document.preview.disabled==false){
		document.preview.src="../images/preview.gif";}
}function download1(){
	if (download.disabled==false){document.download.src="../images/download_on.gif";}
}
function download2(){
	if (download.disabled==false){document.download.src="../images/download.gif";}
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

function afShiteiChk()
{
	//指定日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Shitei_Year", _
			     "parent.fraList.document.frmSearch.Shitei_Month", _
			     "parent.fraList.document.frmSearch.Shitei_Day" %>		     
	return true;
}
function afPreview()
{
	document.preview.disabled=true;
	document.preview.src="../images/preview_disable.gif";
	document.download.disabled=true;
	document.download.src="../images/download_disable.gif";
	
	parent.fraList.asjSetCookie();

	parent.fraList.frmSearch.action='crw.asp?hidDownLoadFlg=0&hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}
function afDownload()
{
	
	parent.fraList.asjSetCookie();

	parent.fraList.frmSearch.action='crw.asp?hidDownLoadFlg=1&hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "本部受注照会" %>
	return true;
}
-->
</script>
<%
	call csGetCookie
	call csSetCookie
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
			<img SRC="../images/preview.gif" name="preview" alt="プレビュー"
			 onclick="if (afShiteiChk())if (parent.fraList.afSelect_TikuM()==true && parent.fraList.afSelect_TenpoM()==true){afPreview();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ダウンロードボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
			<a href="#" target="_self" onMouseOver="download1()" onMouseOut="download2()">
			<img src="../images/download.gif" name="download" alt="ダウンロード"
			 onclick="if (afShiteiChk())if (parent.fraList.afSelect_TikuM()==true && parent.fraList.afSelect_TenpoM()==true){afDownload();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>		
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>

</body>
</html>