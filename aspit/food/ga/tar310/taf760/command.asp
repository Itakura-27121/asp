<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'*  　　　　　　　: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
	
	call csSetCookie

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	history.forward(); 

//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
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

//検索ボタン押下時
function asjClkSearch(){

	//入力チェック
	if(parent.fraKensaku.afjNyuryokuChk()==false){return false};
		
	//表示件数クッキー保存
	csSetCookie("DefaultKensu",parent.fraKensaku.frmKensaku.selHyoujiKensu.value);
	
	parent.fraKensaku.frmKensaku.hidHyoujiKensu.value = parent.fraKensaku.frmKensaku.selHyoujiKensu.value;
	parent.fraKensaku.frmKensaku.submit();

}

function askEnd()
{
	//プログラム終了確認 
	<% csAskEnd "取込メニューエラー一覧" %>
	return true;
}

-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../../../gf/images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="asjClkSearch();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
<!--		
        <tr>
-->
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
<!--			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../../gf/images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
-->
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
<!--			<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../../gf/images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
-->
	</table>
	</td></tr>
	</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>

