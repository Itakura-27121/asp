<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 本部受注照会のコマンドボタン部
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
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

//ブラウザの戻るボタンを無効化
    history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
	
//コマンドボタン動作処理
function preview1(){
    if (afIsEnabled(document.preview)){
		document.preview.src="../images/preview_on.gif";}
}
function preview2(){
    if (afIsEnabled(document.preview)){
		document.preview.src="../images/preview.gif";}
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

//「プレビュー」ボタンの連打対応
function afPreviewOnclick(){
    if (afIsEnabled(document.preview)) {
        parent.fraList.asSetCookie();
        if (afShiteiChk())if (parent.fraList.afSelect_TikuM()==true && parent.fraList.afSelect_TenpoM()==true){afPreview();}
    }
}

function afShiteiChk()
{
	//指定日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Shitei_Year", _
			     "parent.fraList.document.frmSearch.Shitei_Month", _
			     "parent.fraList.document.frmSearch.Shitei_Day" %>		     
	//更新日妥当チェック
	var xYear=parent.fraList.document.frmSearch.Koushinbi_Year.value;
	var xMonth=parent.fraList.document.frmSearch.Koushinbi_Month.value;
	var xDay=parent.fraList.document.frmSearch.Koushinbi_Day.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	var xHour=parent.fraList.document.frmSearch.Koushin_Hour.value;
	var xMin=parent.fraList.document.frmSearch.Koushin_Min.value;
	
	if (xYear==9999 && xMonth==99 && xDay==99 && xHour==99 && xMin==99){
	}else if (xYear!=9999 && xMonth!=99 && xDay!=99 && xHour!=99 && xMin!=99){
		if (xYear==''){
			alert("日付の設定が誤っています");
			<%'ロックされていない場合のみセットフォーカス%>
			if (parent.fraList.document.frmSearch.Koushinbi_Year.disabled == false){
				parent.fraList.document.frmSearch.Koushinbi_Year.focus();}
			return false;
		}
		chkMonth = xDate.getMonth();
		if (xMonth - 1 != chkMonth){
			alert("日付の設定が誤っています");
			<%'ロックされていない場合のみセットフォーカス%>
			if (parent.fraList.document.frmSearch.Koushinbi_Year.disabled == false){
				parent.fraList.document.frmSearch.Koushinbi_Year.focus();}
			return false;
		}
	}else if (xYear!=9999 || xMonth!=99 || xDay!=99 || xHour!=99 || xMin!=99){
		if (xYear==9999){
			alert("年を選択してください");
			parent.fraList.document.frmSearch.Koushinbi_Year.focus();
			return false;}
		if (xMonth==99){
			alert("月を選択してください");
			parent.fraList.document.frmSearch.Koushinbi_Month.focus();
			return false;}
		if (xDay==99){
			alert("日を選択してください");
			parent.fraList.document.frmSearch.Koushinbi_Day.focus();
			return false;}
		if (xHour==99){
			alert("時間を選択してください");
			parent.fraList.document.frmSearch.Koushin_Hour.focus();
			return false;}
		if (xMin==99){
			alert("分を選択してください");
			parent.fraList.document.frmSearch.Koushin_Min.focus();
			return false;}
	}
	return true;
}
function afPreview()
{
    document.preview.setAttribute("disabled", true);
	document.preview.src="../images/preview_disable.gif";
//	parent.fraList.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "配送部門用ピッキングリスト" %>
	return true;
}

-->
</script>

<%
call csGetCookie	'クッキー取得関数の呼び出し
Call csSetCookie
%>

</head>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--プレビューボタン(使用可)-->
<%			if Request("preview") = "1" then	%>
				<td NOWRAP ALIGN="center">
				<img SRC="../images/preview_disable.gif" name="preview" alt="プレビュー" border="0" WIDTH="90" HEIGHT="18"></td>
<%			else	%>
				<td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
				<img SRC="../images/preview.gif" name="preview" alt="プレビュー" onclick="afPreviewOnclick();" border="0" WIDTH="90" HEIGHT="18"></td></a>
<%			end if	%>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>

</body>
</html>