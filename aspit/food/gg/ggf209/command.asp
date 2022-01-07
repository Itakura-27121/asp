<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/18 Ver 001 版数を001とする  by 田代
'* 　             : 2008/07/07 Rev 8.7.7 棚卸単位変換対応 by 大庭
'*                : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*				  : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				  : Rev 13.11.6 棚卸制御区分対応 by 原田
'*				  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function afKoushinimg1()
{
    if (afIsEnabled(document.imgKoushin)){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function afKoushinimg2()
{
    if (afIsEnabled(document.imgKoushin)){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgUpLoad1(){
    if (afIsEnabled(document.imgUpLoad)){
		document.imgUpLoad.src="../images/upload_on.gif";}
}
function imgUpLoad2(){
    if (afIsEnabled(document.imgUpLoad)){
		document.imgUpLoad.src="../images/upload.gif";}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
function afKensakuTankaUpdimg1()
{
    if (afIsEnabled(document.imgKensakuTankaUpd)){
		document.imgKensakuTankaUpd.src="../images/kensakuTankaUpd_on.gif";}
}
function afKensakuTankaUpdimg2()
{
    if (afIsEnabled(document.imgKensakuTankaUpd)){
		document.imgKensakuTankaUpd.src="../images/kensakuTankaUpd.gif";}
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "棚卸入力" %>
	return true;
}

function asOnclickKensaku() {
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.setAttribute("disabled", true);
        document.imgKensaku.src="../images/kensakukaishi_disable.gif";
        parent.fraList.frmSearch.hidTankaUpdFlg.value='0';
        parent.fraList.afSearch();
    }
}
function asOnclickKensakuTankaUpd() {
    if (afIsEnabled(document.imgKensakuTankaUpd)) {
        document.imgKensakuTankaUpd.setAttribute("disabled", true);
        document.imgKensakuTankaUpd.src="../images/kensakuTankaUpd_disable.gif";
        parent.fraList.frmSearch.hidTankaUpdFlg.value='1';
        parent.fraList.afSearch();
    }
}
function asOnclickKoushin() {
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.setAttribute("disabled", true);
        document.imgKoushin.src="../images/koushin_disable.gif";
        parent.fraMeisai.afUpdate();
    }
}
function ajUpload()
{
    if (afIsEnabled(document.imgUpLoad)) {
        document.imgKoushin.setAttribute("disabled", true);
        document.imgKoushin.src="../images/koushin_disable.gif";
        document.imgUpLoad.setAttribute("disabled", true);
        document.imgUpLoad.src="../images/upload_disable.gif";
        frmUpLoad.submit();
    }
}

//-->
</script>
</head>
<%
call asMain

sub asMain

	Dim xTemp()
	Dim xSql
	Dim xCnt
	Dim xUploadFlg 
	Dim xIdx

	'アップロード機能を使えるか判定　--Rev 13.11.6(棚卸制御区分追加)
	xSql = " SELECT 単価単位使用区分,発注単位使用区分,調理単位使用区分,棚卸単位使用区分,分類別棚卸区分, 棚卸制御区分"
	xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ"
	if SESSION("PROCID") ="GGF209" then
		xSql = xSql & " WHERE 企業CD = " & Session("Wk_ComCD")
	else
		xSql = xSql & " WHERE 企業CD IN "
		xSql = xSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & " GROUP BY 企業CD)"
	end if
		
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asMain(command.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))	
		exit sub
		
	end select
		
	xUploadFlg=1
	for xIdx = 0 to ubound(xTemp,2)
		if cint(xTemp(0,xIdx))=2 and cint(xTemp(1,xIdx))=0 and cint(xTemp(2,xIdx))=0 and cint(xTemp(4,xIdx))=0 then
		else
			xUploadFlg=0  '対象外企業が1つでもあれば、UPLOAD使用不可
			exit for
		end if
	next

	'-----------------Rev 13.11.6------------------------------
	If xTemp(5,0) <> "0" Then
	    xUploadFlg = 0
	End If
	'-----------------------------------------------------------
%>	

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnclickKensaku();" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
				<!--最新単価検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuTankaUpdimg1()" onMouseOut="afKensakuTankaUpdimg2()">
				<img src="../images/kensakuTankaUpd.gif" name="imgKensakuTankaUpd" alt="最新単価検索" onclick="asOnclickKensakuTankaUpd();" border="0" width="90px" height="18px"></td></a></tr>

			<tr>
				<!--更新ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="asOnclickKoushin();" border="0" width="90px" height="18px" disabled></td></a></tr>
			<%if xUploadFlg=1 then%>
			    <!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="ajUpload();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<%else%>
			    <!--アップロードボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self">
				<img SRC="../images/upload_disable.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" disabled border="0" WIDTH="90" HEIGHT="18"></a></td></tr>			
			<%end if%>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></a></td></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></a></td></tr>
		</table>
				<input type=hidden name="hidUpdateFlg" value="<%=xUploadFlg%>">
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ｱｯﾌﾟﾛｰﾄﾞ-->
	<form action="../ggf209/upload.asp" method="POST" name="frmUpLoad" target="fraMeisai"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>
</body>
</html>
<%
end sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/01/21 Rev 9.1.21 複数棚卸単位対応  by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>