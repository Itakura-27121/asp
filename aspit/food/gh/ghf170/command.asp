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
'*  更新履歴		 : 2004/03/17 Ver 001 版数を001とする  by 山村
'*  更新履歴      : 2007/08/08 Rev 7.8.8 発注済検索機能変更対応 by 安倍
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
Dim apTitleNm

	apTitleNm = "マルチ発注入力"
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoushinzumiKensaku1() {
    if (afIsEnabled(document.imgKoushinzumiKensaku)) {
		document.imgKoushinzumiKensaku.src = "../images/hacchuzumi_on.gif";
//		document.imgKoushinzumiKensaku.src = "../images/koushinzumi_on.gif";
	}
}
function imgKoushinzumiKensaku2() {
    if (afIsEnabled(document.imgKoushinzumiKensaku)) {
		document.imgKoushinzumiKensaku.src = "../images/hacchuzumi.gif";
//		document.imgKoushinzumiKensaku.src = "../images/koushinzumi.gif";
	}
}
function imgHacchuzumiKensaku1(){
    if (afIsEnabled(document.imgHacchuzumiKensaku)) {
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi_on.gif";}
}
function imgHacchuzumiKensaku2(){
    if (afIsEnabled(document.imgHacchuzumiKensaku)) {
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";}
}
function imgKoushin1(){
    if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
    if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgJokyoichiran1(){
	document.imgJokyoichiran.src="images/hacchujokyoichiran_on.gif";}
function imgJokyoichiran2(){
	document.imgJokyoichiran.src="images/hacchujokyoichiran.gif";}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}
function imgJokenshitei1(){
	document.imgJokenshitei.src="images/jokenshiteigamen_on.gif";}
function imgJokenshitei2(){
	document.imgJokenshitei.src="images/jokenshiteigamen.gif";}
	
//プログラム終了確認
function afAskEnd()
{
	//未更新確認
	if (parent.fraTitle.frmKensaku.hidUpdFlg.value != "0"){
//		if (confirm("更新していませんがよろしいですか？")==false){
		if(confirm("更新されていないデータがあります。発注入力を続けますか？") == true) {
			return false;
		}
		return true;
	}
	<% csAskEnd apTitleNm %>
	return true;
}
//検索開始
var dialogWin;
function KensakuKaishi(xWhich)
{

    if(xWhich == 0) {
        if (afIsEnabled(document.imgKensaku)==false) {return false;}
    }else if(xWhich == 1) {
        if (afIsEnabled(document.imgHacchuzumiKensaku)==false) {return false;}
    }else{
        if (afIsEnabled(document.imgKoushinzumiKensaku)==false) {return false;}
    }

	if (parent.fraKensaku.frmKensaku.selKamoku.value!=0){
		if (confirm("科目 【" + parent.fraKensaku.frmKensaku.selKamoku[parent.fraKensaku.frmKensaku.selKamoku.selectedIndex].text + "】 が指定されていますが、よろしいですか？")==false){
			return false;
		}
	}
	if (parent.fraKensaku.frmKensaku.hidBaseDay.value<parent.fraKensaku.frmKensaku.hidToDay.value){
		alert("過去日付は入力できません");
		return false;
	}

	if (parent.fraTitle.frmKensaku.selTenpo.value!=""){
		if (parent.fraTitle.frmKensaku.selTenpo.value!=parent.fraKensaku.frmKensaku.selTenpo.value 
		 || parent.fraTitle.frmKensaku.selBumon.value!=parent.fraKensaku.frmKensaku.selBumon.value
		 || parent.fraTitle.frmKensaku.hidrdoDate.value!=parent.fraKensaku.frmKensaku.hidrdoDate.value
		 || parent.fraTitle.frmKensaku.hidBaseDay.value!=parent.fraKensaku.frmKensaku.hidBaseDay.value){
			if (parent.fraTitle.frmKensaku.hidUpdFlg.value!="0"){
//				if (confirm("更新していませんがよろしいですか？")==false){
				if(confirm("更新されていないデータがあります。発注入力を続けますか？") == true) {
					return false;
				}
			}
			parent.fraKensaku.frmKensaku.hidWkTime.value="";
			parent.fraKensaku.frmKensaku.hidChkTime.value="";
			parent.fraTitle.frmKensaku.hidUpdFlg.value=0
		}
	}
	var jStrHTML;
	jStrHTML =            "<table border='1' CELLSPACING='1' CELLPADDING='1' width='280px' bordercolor='<% = ORDER_TABLE_BORDERCOLOR %>' bordercolordark='<% = ORDER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = ORDER_TABLE_BORDERCOLORLIGHT %>'>";
	jStrHTML = jStrHTML + "<tr height='14px'><td width='300px' colspan='2' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP align='center'>";
	jStrHTML = jStrHTML + "<font color='white'>発注入力 条件</font></td>";
	jStrHTML = jStrHTML + "<tr height='14px'><td width='100px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	jStrHTML = jStrHTML + "<font color='white'>店舗名</font></td>";
<%	if cstr(Session("WK_ComType"))=CON_HONBU then	%>
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selTenpo[parent.fraKensaku.frmKensaku.selTenpo.selectedIndex].text+"</td></tr>";
<%	else %>
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.hidTenpoNm.value+"</td></tr>";
<%	end if	%>
	jStrHTML = jStrHTML + "<tr height='14px'><td width='100px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	jStrHTML = jStrHTML + "<font color='white'>部門名</font></td>";
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selBumon[parent.fraKensaku.frmKensaku.selBumon.selectedIndex].text+"</td></tr>";
	jStrHTML = jStrHTML + "<tr height='14px'><td width='100px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	if (parent.fraKensaku.frmKensaku.rdoDate[0].checked==true){
		jStrHTML = jStrHTML + "<font color='white'>納品日指定</font></td>";}
	else{
		if(parent.fraKensaku.frmKensaku.rdoDate[1].checked==true) {
			jStrHTML = jStrHTML + "<font color='white'>発注日指定</font></td>";
		} else {
			jStrHTML = jStrHTML + "<font color='white'>直近納品日指定</font></td>";
		}
	}
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selBase_Year.value;
	jStrHTML = jStrHTML + "年"+parent.fraKensaku.frmKensaku.selBase_Month.value;
	jStrHTML = jStrHTML + "月"+parent.fraKensaku.frmKensaku.selBase_Day.value;
	jStrHTML = jStrHTML + "日" + parent.fraKensaku.idYoubi.innerText
	if(parent.fraKensaku.frmKensaku.rdoDate[2].checked==true) {jStrHTML = jStrHTML + ' 以降';}
	jStrHTML = jStrHTML + "</td></tr>";
	jStrHTML = jStrHTML + "<tr height='14px'><td width='100px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	jStrHTML = jStrHTML + "<font color='white'>指定科目</font></td>";
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selKamoku[parent.fraKensaku.frmKensaku.selKamoku.selectedIndex].text+"</td></tr>";
	
	parent.fraTitle.idInputJoken.innerHTML = jStrHTML;
	parent.fraTitle.frmKensaku.selTenpo.value=parent.fraKensaku.frmKensaku.selTenpo.value;
	parent.fraTitle.frmKensaku.selBumon.value=parent.fraKensaku.frmKensaku.selBumon.value;
	parent.fraTitle.frmKensaku.hidrdoDate.value=parent.fraKensaku.frmKensaku.hidrdoDate.value;
	parent.fraTitle.frmKensaku.hidBaseDay.value=parent.fraKensaku.frmKensaku.hidBaseDay.value;
	
	var xPhase = "<% = Request("hidCommandPhase") %>";
	parent.fraKensaku.document.frmKensaku.hidZumiKensaku.value = xWhich;
	
//	if (xPhase != "1"){
	if(xPhase != "1" || xWhich == 2) {
		if(xPhase != "" && xWhich == 2) {
			// 初回検索時で無い場合で、更新済検索が押下された場合
//			if(confirm("入力中のデータは破棄されます。よろしいですか？") == false) {
			if(confirm("更新されていないデータは破棄されます。発注入力を続けますか？") == true) {
				return false;
			}
			// 初回検索モードに強制変更
			parent.fraKensaku.document.frmKensaku.hidPhase.value="";
			parent.fraKensaku.document.frmKensaku.hidWkTime.value="";
			parent.fraKensaku.document.frmKensaku.hidUpdFlg.value=0
		}
	    //待ち画面ウインドウ表示
		var xTop = window.screenY + ((window.outerHeight - 50) / 2);
		var xLeft = window.screenX + ((window.outerWidth - 600) / 2);
		dialogWin = window.open("../wait.asp", "", "width=600,height=50,top=" + xTop + ",left=" + xLeft);
		parent.fraKensaku.document.frmKensaku.submit();
	}else{
		if (parent.fraList.ChkKoushin()){
			parent.fraList.document.frmKoushin.hidPhase.value=3;
			parent.fraList.document.frmKoushin.action="meisai.asp";
		    //待ち画面ウインドウ表示
			var xTop = window.screenY + ((window.outerHeight - 50) / 2);
			var xLeft = window.screenX + ((window.outerWidth - 600) / 2);
			dialogWin = window.open("../wait.asp", "", "width=600,height=50,top=" + xTop + ",left=" + xLeft);
			parent.fraList.document.frmKoushin.submit();}
		else{
			return false;
		}
	}
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushinzumiKensaku.setAttribute("disabled", true);
	document.imgKoushinzumiKensaku.src="../images/hacchuzumi_disable.gif";
//	document.imgKoushinzumiKensaku.src="../images/koushinzumi_disable.gif";
	document.imgHacchuzumiKensaku.setAttribute("disabled", true);
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/koushin_disable.gif";
}

//「更新」押下時処理
function afKoushinOnclick(){
    if (afIsEnabled(document.imgKoushin)) {
        if(parent.fraList.ChkKoushin()){KoushinKaishi();}
    }
}

//データ更新開始
function KoushinKaishi()
{
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushinzumiKensaku.setAttribute("disabled", true);
	document.imgKoushinzumiKensaku.src="../images/hacchuzumi_disable.gif";
//	document.imgKoushinzumiKensaku.src="../images/koushinzumi_disable.gif";
	document.imgHacchuzumiKensaku.setAttribute("disabled", true);
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraTitle.idInputJoken.innerHTML = "";
	parent.fraTitle.frmKensaku.hidUpdFlg.value=0;
	parent.fraList.document.frmKoushin.action="meisai.asp";
	parent.fraList.document.frmKoushin.submit();
}
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.frmKensaku.hidUpdFlg.value==1){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
	}
	return true;
}
//TODO待ち画面ウィンドウ閉じる
function asWinClose() {
    if (dialogWin && dialogWin.close) {
        dialogWin.close();
    }
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<!--検索ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi(0);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<tr><td align="center" nowrap>
		<a href="#" target="_self" onMouseOver="imgKoushinzumiKensaku1();" onMouseOut="imgKoushinzumiKensaku2();">
		<img src="../images/hacchuzumi.gif" name="imgKoushinzumiKensaku" alt="更新済検索" onclick="KensakuKaishi(2);" border="0" width="90px" height="18px"></a></td></tr>
<%	' 発注済検索機能は使用不可状態にしています	%>
	<tr style="visibility:hidden;"><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgHacchuzumiKensaku1()" onMouseOut="imgHacchuzumiKensaku2()">
		<img SRC="../images/hacchuzumi.gif" name="imgHacchuzumiKensaku" alt="発注済検索" onclick="KensakuKaishi(1);" border="0" WIDTH="0" HEIGHT="0"></a></td></tr>
<%
	if Request("hidCommandPhase") = "1" then
%>
	<!--更新ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="afKoushinOnclick();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
	else
%>
	<!--更新ボタン(使用不可)-->
	<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
<%
	end if
%>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

		<!--発注条件設定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		<form action="wait.asp" method="POST" name="frmWait" target="WaitWindow"></form>

	</table>
	
</body>
</html>
