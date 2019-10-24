<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//コマンドボタン動作処理
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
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
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "予約入力" %>
	if (AskNoKoushin()==false){return false;}
	return true;
}
//検索開始
function KensakuKaishi()
{
	if (AskNoKoushin()==false){return false;}
	parent.fraTitle.KakuninFlg=false;
	parent.fraKensaku.ChkKensaku();
}
//データ更新開始
function KoushinKaishi()
{
	parent.fraMeisai.document.frmKoushin.submit();
}
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
	}
	return true;
}
function afClose1()
{
document.Closeimg.src="../images/tojiru_on.gif";
}
function afClose2()
{
document.Closeimg.src="../images/tojiru.gif";
}
//ウインドウを閉じる
function CloseWindow(){
	if (afAskEnd()==false){return false;}
	parent.close();
}
-->
</script>
</head>
<body>
<%
if Request("gif090") = "1" then
'GIF090予約一覧からの起動時%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索画面ボタン(使用可)-->
		<tr><td NOWRAP align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
		<!--閉じるボタン(使用可)-->
		<td NOWRAP  align="center">
			<a href="#" target="_self" onMouseOver="afClose1()" onMouseOut="afClose2()">
			<img SRC="../images/tojiru.gif" name="Closeimg" alt="閉じる" 
			onclick="CloseWindow();" 
			border="0" WIDTH="90" HEIGHT="18"></a></td></tr></table>
<%else%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索画面ボタン(使用可)-->
		<tr><td NOWRAP align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>
<%end if%>
</body>
</html>
