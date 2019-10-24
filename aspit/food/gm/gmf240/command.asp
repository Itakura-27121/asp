<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 食材地区マスタ(gmf230)の99%コピー
'*  更新履歴　　　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
dim apintPhase

	apintPhase = Request("hidCommandPhase")
	if  Request("hidCommandPhase") = "" then
		apintPhase = 0
	else
		apintPhase = Request("hidCommandPhase")
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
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
function imgMenu1()
{
document.imgMenu.src="../images/tojiru_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/tojiru.gif";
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
	<% csAskEnd "食材店舗単価マスタ" %>
	return true;
}
//検索開始
function KensakuKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraList.document.frmKensaku.submit();
	
}
//データ更新開始
function KoushinKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraTable.document.frmKoushin.hidPhase.value = 1;
	parent.fraTable.document.frmKoushin.submit();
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
//閉じる
function WindowClose(){
	top.window.close();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>
<%	'HTML文作成
	select case apintPhase
	Case "1"
	'検索後表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
			onclick="if(AskNoKoushin()){KensakuKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" 
			onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/tojiru.gif" name="imgMenu" alt="閉じる" 
			onclick="if(afAskEnd()){WindowClose();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		<%
	Case "0"
	'初期表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(AskNoKoushin()){KensakuKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
			</tr>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/tojiru.gif" name="imgMenu" alt="閉じる" onclick="if(afAskEnd()){WindowClose();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		<%
	end select
%>
</body>
</html>
