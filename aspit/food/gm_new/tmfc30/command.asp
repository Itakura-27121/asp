<%@ Language=VBScript %><% Option Explicit %>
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
'*  更新履歴　　　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'*				  : Rev 12.3.19 新勤怠管理対応  by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "勤怠入力制御マスタ" %>
	return true;
}


function afFrmInfo()
{
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraKensaku.document.frmKensaku.submit();	
}


//-->
</script>
</head>


<body>
	<table height="100%" width="100%">
	<tr>
		<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../../gm/images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afFrmInfo();parent.fraKensaku.document.frmNull.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../../gm/images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../../gm/images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<% End If %>
		</table>
	
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	<% End If %>

	</td></tr></table>	

</body>
</html>

