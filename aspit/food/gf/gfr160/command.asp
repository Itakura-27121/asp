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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/03/21 Ver 001 版数を001とする  by 姫原
'*              : 2008/11/17 Ver 8.11.18 ダウンロードの追加  by 北原
'*              : 2010/03/26 Ver 003 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加、閉店店舗対応 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

// コマンドボタン動作処理
function afPreview1()
{
	if (afIsEnabled(document.imgKensaku)) {
	    document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afPreview2()
{
	if (afIsEnabled(document.imgKensaku)) {
	    document.imgKensaku.src="../images/preview.gif";
	}
}
function imgDownload1()
{
	if (afIsEnabled(document.imgDownload)) {
	    document.imgDownload.src="../images/download_on.gif";
	}
}
function imgDownload2()
{
	if (afIsEnabled(document.imgDownload)) {
	    document.imgDownload.src="../images/download.gif";
	}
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
	<% csAskEnd "小口現金出納帳" %>
	return true;
}
//プレビュー
function afPreview()
{
	// クッキー保存
	parent.fraKensaku.asjSetCookie();
	
	document.imgKensaku.src="../images/preview_disable.gif"
	document.imgKensaku.setAttribute("disabled", true);

	parent.fraKensaku.frmKensaku.action='../gfr160/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&DownLoadFlg=0';
	parent.fraKensaku.frmKensaku.submit();
}
//ダウンロード
function asDownLoad()
{	
	// クッキー保存
	parent.fraKensaku.asjSetCookie();
	
	parent.fraKensaku.frmKensaku.action='../gfr160/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&DownLoadFlg=1';
	parent.fraKensaku.frmKensaku.submit();
}
-->
</script>
<%
	'クッキー操作関数の呼び出し
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
<tr>
	<td nowrap>
		<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" >
		<!--プレビューボタン(使用可)-->
 		<tr>
 			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afPreview1()" onMouseOut="afPreview2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="afPreview();" border="0" width="90" height="18"></a></td>
		</tr>
		<!--ダウンロード(使用可)-->
 		<tr>
 			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="imgDownload1()" onMouseOut="imgDownload2()">
					<img src="../images/download.gif" name="imgDownload" alt="ダウンロード" onclick="asDownLoad();" border="0" width="90" height="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td NOWRAP align="center">
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td NOWRAP align="center">
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
	</td>
</tr>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</table>
</body>
</html>
