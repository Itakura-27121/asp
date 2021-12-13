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
'*  更新履歴    : 2001/01/17 Ver 001 ?A???d001?A?・?e  by ?a?J
'*              : 2009/02/19 Ver 9.2.19 イートアンド対応 by 北原
'*              : 2012/12/12 Rev 12.12.12 帳票のポップアップ機能追加　by 渡邉
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_StyleSheet %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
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
	<% csAskEnd "分類別仕入実績表" %>
	return true;
}

function afPreview()
{
	imgKensaku.setAttribute("disabled", true);
	imgKensaku.src="../images/preview_disable.gif";
    parent.fraKensaku.document.frmKensaku.action='../gsr070/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.target = "fraPreview";
	parent.fraKensaku.frmKensaku.submit();
}

function afPreview_Pop()
{
	imgKensaku.removeAttribute("disabled");
    Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
    parent.fraKensaku.document.frmKensaku.action='../gsr070/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.target = "RptFrame";
	parent.fraKensaku.frmKensaku.submit();	
}
-->
</script>
<% 
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr>
 			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afPreview1()" onMouseOut="afPreview2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" 
						 onclick="if(parent.fraKensaku.afTaishobiChk()){if(parent.fraKensaku.afPopChk()){afPreview();}else{afPreview_Pop();}}" 
						 border="0" width="90" height="18"></a></td>

		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						 onclick="if(afAskEnd()){frmMenu.submit();}" 
						 border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						 onclick="if(afAskEnd()){frmTop.submit();}" 
						 border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</body>
</html>
