<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  閉店対応 by 酒匂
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
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理

//検索
function afKensakuimg1()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
//新規
function afShinkiimg1()
{
document.imgShinki.src="../images/shinki_on.gif";
}
function afShinkiimg2()
{
document.imgShinki.src="../images/shinki.gif";
}
//メニューへ戻る
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
//トップに戻る
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "メニュー廃棄一覧" %>
	return true;
}

//検索時
function asjKensaku(){
	if(parent.fraSearch.afTaisyobiChk()){
		imgKensaku.disabled=true;
		imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraSearch.frmSearch.submit();		
	}
}

-->
</script>

<% 
	call csGetCookie	'クッキー取得関数の呼び出し
%>

<body>

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%" width="100%">
		<TR><TD NOWRAP valign="middle" ALIGN="center">
		<!--コマンドボタン-->
		<table  ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
				onclick="asjKensaku();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
 			<tr>
				<!--新規ボタン(使用可)-->
				<td nowrap align="center"><a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img src="../images/shinki.gif" name="imgShinki" alt="新規" 
				onclick="if(parent.fraSearch.afTaisyobiChk_From()){JavaScript:parent.fraTitle.asOpenWin('',0,0,'');}" 
				border="0" width="90" height="18"></a></td></tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</TABLE>

</body>
</html>

