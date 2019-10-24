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
'*  更新履歴　　　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴      : 2006/11/20 Rev 6.11.21 クレジット明細を下部（チケット売上）に表示できる機能追加 by 安倍
'*  更新履歴　    : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'*  更新履歴　　　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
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
	<% csAskEnd "売上日報" %>
	return true;
}

function afPreview()
{
	afSetCookie();

	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	parent.fraList.document.frmSearch.action='../gar010/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.document.frmSearch.submit();
}

function afSetCookie() {
	var apValue;

	parent.fraList.asjSetCookie();
	
	/*→クッキー保存は各list.aspにて設定
	//明細表示のｸｯｷｰ保存
	if(parent.fraList.document.frmSearch.rdoMeisaiHyouji[0].checked == true) {
		apValue = 1;
	} else {
		apValue = 2;
	}
	csSetCookie("DefaultMeisaiHyouji", apValue);
	
	//表示金額のｸｯｷｰ保存
	if(parent.fraList.document.frmSearch.rdoUriageKbn[0].checked == true) {
		apValue = 0;
	} else {
		apValue = 1;
	}
	csSetCookie("DefaultHyoujiUriage", apValue);
	*/
}
-->
</script>
<% 
	Call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
				onclick="if(parent.fraList.afPreview_Chk()){afPreview();}" 
				border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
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
