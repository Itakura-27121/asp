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
'*  ファイル名	: command.asp
'*  版数		: 002
'*  機能概要	: ｺﾏﾝﾄﾞﾎﾞﾀﾝ部表示
'*  備考		:
'*  更新履歴	: 2005/03/17 Ver 001 版数を001とする  by yamamura
'*				: 2010/04/05 Ver 002 SVF化 by 鈴木 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();
	
// コマンドボタン動作処理
function preview1(){
	if (document.preview.disabled==false){document.preview.src="../images/preview_on.gif";}
}
function preview2(){
	if (document.preview.disabled==false){document.preview.src="../images/preview.gif";}
}

function afMenuimg1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2(){
	document.imgMenu.src="../images/menu.gif";
}
function afTopimg1(){
	document.imgTop.src="../images/top_on.gif";
}
function afTopimg2(){
	document.imgTop.src="../images/top.gif";
}
function afCloseimg1(){
	document.imgClose.src="../images/tojiru_on.gif";
}
function afCloseimg2(){
	document.imgClose.src="../images/tojiru.gif";
}

function afPreview(){
	parent.fraList.afShiteiChk();
}

function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "食材計算結果一覧" %>
	return true;
}
//-->
</script>
</head>
<%
	'クッキー操作関数呼び出し
	Call csGetCookie
	Call csSetCookie
%>
<body>
<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
<tr height="100%">
	<td width="100%" nowrap>
		<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<!--プレビューボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
					<img SRC="../images/preview.gif" name="preview" alt="プレビュー" onclick="afPreview();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<%If Request("hidPhase") <> "" Then%>
		<!--閉じるボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">
					<img src="../images/tojiru.gif" name="imgClose" alt="閉じる" onclick="if(afAskEnd()){parent.window.close();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<%Else%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
					<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
					<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<%End If%>
		</table>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
</body>
</html>