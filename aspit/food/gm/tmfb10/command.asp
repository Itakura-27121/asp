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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/13 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'************************************************************************
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
function kensakuimg1(){
	document.kensakuimg.src="../images/kensaku_on.gif";}
function kensakuimg2(){
	document.kensakuimg.src="../images/kensaku.gif";}
function menuimg1(){
	document.menuimg.src="../images/menu_on.gif";}
function menuimg2(){
	document.menuimg.src="../images/menu.gif";}
function topimg1(){
	document.topimg.src="../images/top_on.gif";}
function topimg2(){
	document.topimg.src="../images/top.gif";}
function fukusyaimg1(){
	document.fukusyaimg.src="../images/menufukusya_on.gif";}
function fukusyaimg2(){
	document.fukusyaimg.src="../images/menufukusya.gif";}


function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "ＰＯＳメニューリンクマスタ" %>
	return true;
}

var subWin

function asOpenMenuCopySubWin(apstrKigyoCd){

	var url	
	var option
	
	url = '../../subwin/menu_copy/default.asp?cgstrKigyoCd=' + apstrKigyoCd

	option = 'width=700,height=500,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open(url,'subWindow',option)
}

//ウインドウを閉じる
function asMenuCopyWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

function ajReSearch()
{
	if (frmKensaku.selHyoujiKensuList.value==''){
		var jKensu = csGetCookie("DefaultKensu");
		if (jKensu==""){
			jKensu=10;
			}		
		frmKensaku.selHyoujiKensuList.value=jKensu;
	}
	frmKensaku.submit();
}

//-->
</script>
</head>

<% 	call csGetCookie %>
<body>

	<table height="100%" width="100%">
	<tr valign="center"><td ALIGN="center">

		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr NOWRAP>
			<!--検索画面ボタン(使用可)-->
			<td NOWRAP align="left">
				<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="ajReSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	<%if cint(Session("Wk_ComType"))=3 then%>
			<!--検索画面ボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="fukusyaimg1()" onMouseOut="fukusyaimg2()">
				<img SRC="../images/menufukusya.gif" name="fukusyaimg" alt="ﾒﾆｭｰ情報複写" onclick="JavaScript:asOpenMenuCopySubWin(<% = Session("wk_ComCd") %>);" border="0" WIDTH="90" HEIGHT="18"></a></td>
	<%end if%>
		</tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<tr NOWRAP>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<% End If %>
			<!--検索画面に戻る-->
			<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
				<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>"></form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
		</table>

	</tr></td>
	</table>

</body>
</html>

