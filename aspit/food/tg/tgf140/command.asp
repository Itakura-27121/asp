<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.7.29 アイビー向け開発のためggf140より分割し作成 by 江崎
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
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理

//検索
function afKensakuimg1()
{
//document.imgKensaku.src="../images/kensakukaishi_on.gif";
if (imgKensaku.disabled == false){document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2()
{
//document.imgKensaku.src="../images/kensakukaishi.gif";
if (imgKensaku.disabled == false){document.imgKensaku.src="../images/kensakukaishi.gif";}
}
//プレビュー
function afPreviewimg1()
{
//document.imgPreview.src="../images/preview_on.gif";
if (imgPreview.disabled == false){document.imgPreview.src="../images/preview_on.gif";}
}
function afPreviewimg2()
{
//document.imgPreview.src="../images/preview.gif";
if (imgPreview.disabled == false){document.imgPreview.src="../images/preview.gif";}
}
//メニューへ戻る
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
//トップに戻る
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "食材入出庫照会" %>
	return true;
}

//明細表示
function afPreview(apEditFlg)
{
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	
	parent.fraList.frmSearch.action='../tgf140/meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&hidEditFlg=' + apEditFlg;
	parent.fraList.frmSearch.submit();
}

-->
</script>

<% 
	'クッキー取得関数の呼び出し
	call csGetCookie
	call csSetCookie
%>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr><td NOWRAP valign="middle" ALIGN="center">
		<!--コマンドボタン-->
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(parent.fraList.afErrChk(1)){afPreview(1);}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
 			<tr>
				<!--プレビューボタン(使用可)-->
				<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
				<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="if(parent.fraList.afErrChk(2)){afPreview(2);}" border="0" width="90" height="18"></a></td></tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</td></tr>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>

</body>
</html>

