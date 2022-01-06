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
'*  更新履歴    : 2010/06/09 Rev10.6.9 新規作成 by 宮本
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

history.forward(); 

// プレビュー押下時処理
function ajPrebSubmit()
{
	if (afIsEnabled(document.preview)) {
    	// 入力検索条件のチェック
    	if (parent.fraKensaku.afTaishobiChk() == false) {
    		return;
    	}
    	
    	preview.setAttribute("disabled", true);
    	document.preview.src="../images/preview_disable.gif";
    	
    	parent.fraKensaku.frmSearch.action='../gjr260/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
    	parent.fraKensaku.frmSearch.submit();
	}
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function preview1()
{
	if (afIsEnabled(document.preview)) {
	    document.preview.src="../images/preview_on.gif";
	}
}
function preview2()
{
	if (afIsEnabled(document.preview)) {
	    document.preview.src="../images/preview.gif";
	}
}
function menuimg1()
{
	document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
	document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
	document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
	document.topimg.src="../images/top.gif";
}

// プログラム終了確認
function askEnd()
{
	<% csAskEnd "摘要一覧" %>
	return true;
}

-->
</script>
</head>
<%
	'クッキー操作関数呼び出し
	Call csGetCookie
	Call csSetCookie
%>
<body>
<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td>
		<table  width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--プレビューボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
					<img SRC="../images/preview.gif" name="preview" alt="プレビュー" onclick="ajPrebSubmit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
					<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
					<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		</table>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

