<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 志藤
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function imgKoushin1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function imgKoushin2()
{
document.imgKoushin.src="../images/koushin.gif";
}
function imgTojiru1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function imgTojiru2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
//プログラム終了確認
function afAskEnd()
{
	//未更新確認
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
		return true;
	}
	<% csAskEnd "ﾒﾆｭｰ別食材訂正入力" %>
	return true;
}
//検索開始
function KensakuKaishi()
{
	<% if Request("hidCommandPhase") = "1" then %>
		if (parent.fraMeisai.ChkKoushin()==false){
			return false;}
		parent.fraMeisai.frmKoushin.hidPhase.value=3;
		if (parent.fraKensaku.csChkDate_withDataKoushin()==false){
			return false;}
	<% else %>
		if (parent.fraKensaku.csChkDate()==false){
			return false;}
	<% end if %>
	showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
	
}
//更新開始
function KoushinKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	if (parent.fraMeisai.ChkKoushin()== false){
		return false;
	}
	<% if Request("hidCommandPhase") = "1" then %>
		parent.fraMeisai.document.frmKoushin.hidPhase.value = 2;
		parent.fraMeisai.document.frmKoushin.submit();
	<% else %>
		parent.fraKensaku.frmKensaku.hidPhase.value=2;
		parent.fraKensaku.frmKensaku.submit();
		parent.fraKensaku.frmKensaku.hidPhase.value=9;
	<% end if %>
	
}
//ウインドウを閉じる
function afWindowClose()
{
	top.window.close();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>
<%	'HTML文作成
	select case Request("hidCommandPhase")
	Case "1","2"
	'検索後表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%"><tr><td>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
			onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTojiru1()" onMouseOut="imgTojiru2()">
			<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" 
			onclick="if(afAskEnd()){afWindowClose();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</tr></td></table></table>
		<%
	Case else
	'初期表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%"><tr><td>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" border="0" WIDTH="90" HEIGHT="18"></td>
			</tr>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTojiru1()" onMouseOut="imgTojiru2()">
			<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" 
			onclick="if(afAskEnd()){afWindowClose();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr></td></table></table>
		<%
	end select
%>
</body>
</html>
