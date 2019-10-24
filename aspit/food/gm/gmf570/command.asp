<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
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
		if (confirm("更新していませんが、終了してもよろしいですか？")==false){
			return false;
		}
		return true;
	}
	<% csAskEnd "店舗メニューマスタ" %>
	return true;
}
//検索開始
function KensakuKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraList.frmKensaku.submit();
	parent.fraList.frmUpdate.submit();
}
//データ更新開始
function KoushinKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraTable.document.frmUpdate.hidPhase.value = 1;
	parent.fraTable.document.frmUpdate.submit();
}
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんが、よろしいですか？")==false){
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
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
			onclick="if(AskNoKoushin()){KensakuKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
<%	'HTML文作成
	select case Request("hidCommandPhase")
	Case "1"
	'検索後表示
		%>
			</tr>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" 
			onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		<%
	Case else
	'初期表示
		%>
			</tr>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
			</tr>
		<%
	end select
%>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/tojiru.gif" name="imgMenu" alt="閉じる" 
			onclick="if(afAskEnd()){WindowClose();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		
		</table>
		
</body>
</html>
