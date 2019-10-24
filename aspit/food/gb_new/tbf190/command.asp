<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/18 Rev 8.12.18 新規作成  by T.Yamamura
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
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
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	//コマンドボタン動作処理
function afKensakuimg1() {
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2() {
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afKensakuimg1() {
    document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2() {
    document.imgKensaku.src="../images/kensakukaishi.gif";
}
function afMenuimg1() {
    document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2() {
    document.imgMenu.src="../images/menu.gif";
}
function afTopimg1() {
    document.imgTop.src="../images/top_on.gif";
}
function afTopimg2() {
    document.imgTop.src="../images/top.gif";
}
//検索ボタン使用不可
function afDisabled() {
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif";
}
//検索ボタン使用不可解除
function afDisabled_Off() {
	imgKensaku.disabled=false;
	imgKensaku.src="../images/kensakukaishi.gif";
}

function afAskEnd() {
	//プログラム終了確認
	<% csAskEnd "勤怠取込エラーリスト" %>
	return true;
}

function afPreview() {
	parent.fraList.frmSearch.hidTenpo.value = parent.fraList.frmSearch.selTenpo.value;
    if (parent.fraList.frmSearch.selTenpo.value == "NOSELECT") {
        parent.fraList.frmSearch.hidTenpo.value = parent.fraList.frmSearch.selTenpo.value;
    }

	afDisabled();
	parent.fraList.frmSearch.submit();
}

-->
</script>
</head>

<%
call csGetCookie	'クッキー取得関数の呼び出し
call csSetCookie	'クッキー取得関数の呼び出し
%>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="90%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(parent.fraList.afSearch()){afPreview()};" border="0" width="90" height="18"></td></a>
		</tr>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	<% End If %>
	</table>
	</td></tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	<% End If %>
	</table>

</body>
</html>
