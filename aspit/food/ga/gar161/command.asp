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
'*  更新履歴      : 2010/03/03 Ver 10.3.3 FCｼﾞｰ対応(gar490より移行)  by 後藤
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afPreviewimg1()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview_on.gif";}
}
function afPreviewimg2()
{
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

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "ABC分析" %>
	return true;
}

function afPreview(jFlg)
{
	if (parent.fraList.afTaisyoChk()==false){return;}
	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	parent.fraList.document.frmSearch.hidPrevFlg.value=jFlg
	//parent.fraList.document.frmSearch.action='../gar490/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.document.frmSearch.action='../gar160/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.document.frmSearch.submit();
}
//-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="afPreview(1);" border="0" width="90px" height="18px"></td></a>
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