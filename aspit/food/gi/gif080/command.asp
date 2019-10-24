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
//コマンドボタン動作処理
function imgKensakuHyoji1()
{
document.imgKensakuHyoji.src="../images/kensakujokenshitei_on.gif";
}
function imgKensakuHyoji2()
{
document.imgKensakuHyoji.src="../images/kensakujokenshitei.gif";
}
function imgKokyaku1()
{
document.imgKokyaku.src="../images/kokyakuichiran_on.gif";
}
function imgKokyaku2()
{
document.imgKokyaku.src="../images/kokyakuichiran.gif";
}
function imgModoru1()
{
document.imgModoru.src="../images/modoru_on.gif";
}
function imgModoru2()
{
document.imgModoru.src="../images/modoru.gif";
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
	CloseWindow();
	return true;
}
//検索開始
var xKetteiKokyakuCd = '<%=Request("KetteiKokyakuCd")%>';
function KensakuKaishi(){
	if (AskNoKoushin()==false){return false;}
	parent.fraTitle.KakuninFlg=false;
	//明細画面起動
	parent.fraMeisai.location.href = "meisai.asp?selTenpoList=<%=Request("selTenpoList")%>&hidYoyakuDate=<%=Request("hidYoyakuDate")%>&txtYoyakuNum=<%=Request("txtYoyakuNum")%>&hidPhase=9&KetteiKokyakuCd=" + xKetteiKokyakuCd
}
var subWinKokyaku;
//顧客一覧を開く
function OpenKokyakuichiran(){
	var url;
	var option;
	
	KensakuKaishi();
	url = '../gif180/default.asp?gif080=1'
	option = 'width=750,height=520,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	subWinKokyaku = window.open(url,'subWinKokyaku',option)
}
function CloseWindow(){
	if (subWinKokyaku==null){
		return true;
	}
	if (subWinKokyaku.closed){
		return true;
	}else{
		subWinKokyaku.close();
	}
}

//戻る開始
function ModoruKaishi()
{
	if (confirm("予約入力（部屋）に戻りますか？")==false){
		return false;
	}
	if (AskNoKoushin()==false){return false;}
	CloseWindow();
	top.location.href = "../gif060/default.asp?selTenpoList=<%=Request("selTenpoList")%>&hidYoyakuDate=<%=Request("hidYoyakuDate")%>&txtYoyakuNum=<%=Request("txtYoyakuNum")%>&gif090=<%=Request("gif090")%>"
}
//戻る開始(予約実績入力に戻る)
function ModoruKaishi_gif100()
{
	if (confirm("予約実績入力に戻りますか？")==false){
		return false;
	}
	if (AskNoKoushin()==false){return false;}
	CloseWindow();
	top.location.href = "../gif100/default.asp?selTenpoList=<%=Request("selTenpoList")%>&hidYoyakuDate=<%=Request("hidYoyakuDate")%>&txtYoyakuNum=<%=Request("txtYoyakuNum")%>&gif090=<%=Request("gif090")%>"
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
-->
</script>
</head>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<!--検索条件指定ボタン(使用可)-->
	<tr><td NOWRAP align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgKensakuHyoji1()" onMouseOut="imgKensakuHyoji2()">
	<img SRC="../images/kensakujokenshitei.gif" name="imgKensakuHyoji" alt="検索条件指定" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<!--顧客一覧ボタン(使用可)-->
	<tr><td NOWRAP align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgKokyaku1()" onMouseOut="imgKokyaku2()">
	<img SRC="../images/kokyakuichiran.gif" name="imgKokyaku" alt="顧客一覧" onclick="OpenKokyakuichiran();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
<%
if Request("gif100") = "1" then%>
	<!--戻るボタン(使用可)-->
	<tr><td NOWRAP align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgModoru1()" onMouseOut="imgModoru2()">
	<img SRC="../images/modoru.gif" name="imgModoru" alt="戻る" onclick="ModoruKaishi_gif100();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
<%else%>
	<!--戻るボタン(使用可)-->
	<tr><td NOWRAP align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgModoru1()" onMouseOut="imgModoru2()">
	<img SRC="../images/modoru.gif" name="imgModoru" alt="戻る" onclick="ModoruKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
<%end if

if Request("gif090") = "1" then
'GIF090予約一覧からの起動時は以下を表示しない
else%>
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
<%end if%>
</table>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</body>
</html>
