<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2002/03/15 Ver 001 版数を001とする  by 田代
'*              : 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreviewimg1()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview.gif";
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
	<% csAskEnd "売上総利益報告書（週別）" %>
	return true;
}

function afPreview()
{
	parent.fraList.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}
//-->
</script>
</head>
<% 
	call csSetCookie	'クッキー設定関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
%>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン-->
				<td nowrap align="center">
					<a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="document.imgPreview.setAttribute('disabled', true);document.imgPreview.src='../images/preview_disable.gif';parent.fraList.afSearch();" border="0" width="90px" height="18px"></a></td>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></a></td>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></a></td>
			</tr>
		</table>
	    <!--ﾒﾆｭｰ画面に戻る-->
	    <form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	    <!--ﾛｸﾞｲﾝID入力画面に戻る-->
	    <form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>