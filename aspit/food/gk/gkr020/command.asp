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
'*  更新履歴    : 2001/02/13 Ver 001 ?A???d001?A?・?e  by ?c??
'*              : 2006/06/20 Ver 6.6.20 優先出力コード、表示順の追加 by T.Yoshimura
'*              : 2010/03/30 Ver 003 SVF化 by 鈴木
'*              : 2012/01/20 Rev 12.01.20 支払区分による支払予定日調整機能追加 by 酒匂
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

// コマンドボタン動作処理
function afKensakuimg1()
{
	if (afIsEnabled(document.imgKensaku)) {
	    document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2()
{
	if (afIsEnabled(document.imgKensaku)) {
	    document.imgKensaku.src="../images/preview.gif";
	}
}
function afNyuryokuimg1()
{
	if (afIsEnabled(document.imgNyuryoku)) {
	    document.imgNyuryoku.src="../images/nyuryoku_on.gif";
	}
}
function afNyuryokuimg2()
{
	if (afIsEnabled(document.imgNyuryoku)) {
	    document.imgNyuryoku.src="../images/nyuryoku.gif";
	}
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
	<% csAskEnd "支払予定表" %>
	return true;
}

function afPreview()
{
	// 検索条件をクッキー保存
	parent.fraList.afjSetCookie();
	
	// 支払予定日チェック
	if(parent.fraList.afShiharaiYoteiChk() == false) {return;}
	
	imgKensaku.setAttribute("disabled", true);
	imgNyuryoku.setAttribute("disabled", true);
	imgKensaku.src="../images/preview_disable.gif";
	imgNyuryoku.src="../images/nyuryoku_disable.gif";
	parent.fraList.frmSearch.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}

-->
</script>
</head>

<% 
	Call csGetCookie
	Call csSetCookie
%>

<body>
<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
<tr>
	<td nowrap>
		<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<!--検索ボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="afPreview()" border="0" width="90" height="18"></td></a>
		</tr>
		<!--支払伝票入力画面へ遷移-->
		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afNyuryokuimg1()" onMouseOut="afNyuryokuimg2()">
					<img src="../images/nyuryoku.gif" name="imgNyuryoku" alt="支払伝票一覧へ遷移" 
					 onclick="if(confirm('支払予定表を終了し、支払伝票一覧へ遷移します。よろしいですか？')==true){frmNyuryoku.submit();}" border="0" width="90" height="18"></td></a>
		</tr>		
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
					<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
					<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		</table>
	</td>
</tr>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
<!--支払伝票一覧へ遷移-->
<form action="../gkf070/default.asp" method="POST" name="frmNyuryoku" target="_parent">
</form>	
</table>
</body>
</html>