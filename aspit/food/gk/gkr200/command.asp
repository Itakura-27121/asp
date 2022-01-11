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
'*  更新履歴    : 2004/04/06 Ver 001 版数を001とする  by toho大森
'*              : 2010/05/28 Ver 002 SVF化 by 鈴木
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
//対象日チェック(検索ボタン押下時)
function afTaisyoChk()
{
	//対象日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Taisyo_Year", _
			     "parent.fraList.document.frmSearch.Taisyo_Month", _
			     "parent.fraList.document.frmSearch.Taisyo_Day" %>
	
	//ボタン制御
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/preview_disable.gif";

	return true;
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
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
	<% csAskEnd "買掛金残高一覧" %>
	return true;
}

function afPreview()
{
    if (afIsEnabled(document.imgKensaku)) {
        if(afTaisyoChk()){
            imgKensaku.setAttribute("disabled", true);
            imgKensaku.src="../images/preview_disable.gif";
            parent.fraList.document.frmSearch.action = 'meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
            parent.fraList.document.frmSearch.submit();
        }
    }
}
-->
</script>
<%
	Call csSetCookie
	Call csGetCookie
%>
</head>
<body>
<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
<tr>
	<td nowrap>
		<!--コマンドボタン-->
		<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<!--検索ボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレピュー" onclick="afPreview()" border="0" width="90" height="18"></td></a>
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
</table>
</body>
</html>