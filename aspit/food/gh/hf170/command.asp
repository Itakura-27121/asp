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

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgHacchuzumiKensaku1(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi_on.gif";}
}
function imgHacchuzumiKensaku2(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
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
	if (parent.fraTitle.hidUpdFlg!="0"){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
		return true;
	}
	<% csAskEnd apTitleNm %>
	return true;
}
//検索開始
function KensakuKaishi(xWhich)
{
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
				if (confirm("更新していませんがよろしいですか？")==false){
					return false;
				}
			}
			parent.fraKensaku.frmKensaku.hidWkTime.value="";
			parent.fraKensaku.frmKensaku.hidChkTime.value="";
			parent.fraTitle.frmKensaku.hidUpdFlg.value=0;
		}
	}
	var jStrHTML;
	jStrHTML =            "<table border='1' CELLSPACING='1' CELLPADDING='1' width='280px' bordercolor='<% = ORDER_TABLE_BORDERCOLOR %>' bordercolordark='<% = ORDER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = ORDER_TABLE_BORDERCOLORLIGHT %>'>";
	jStrHTML = jStrHTML + "<tr height='20px'><td width='280px' colspan='2' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP align='center'>";
	jStrHTML = jStrHTML + "<font color='white'>発注入力 条件</font></td>";
	jStrHTML = jStrHTML + "<tr height='20px'><td width='80px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	jStrHTML = jStrHTML + "<font color='white'>店舗名</font></td>";
<%	if cstr(Session("WK_ComType"))=CON_HONBU then	%>
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selTenpo[parent.fraKensaku.frmKensaku.selTenpo.selectedIndex].text+"</td></tr>";
<%	else %>
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.hidTenpoNm.value+"</td></tr>";
<%	end if	%>
	jStrHTML = jStrHTML + "<tr height='20px'><td width='80px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	jStrHTML = jStrHTML + "<font color='white'>部門名</font></td>";
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selBumon[parent.fraKensaku.frmKensaku.selBumon.selectedIndex].text+"</td></tr>";
	jStrHTML = jStrHTML + "<tr height='20px'><td width='80px' bgcolor='<% = ORDER_TABLE_TITLE %>' NOWRAP>";
	if (parent.fraKensaku.frmKensaku.rdoDate[0].checked==true){
		jStrHTML = jStrHTML + "<font color='white'>納品日指定</font></td>";}
	else{
		jStrHTML = jStrHTML + "<font color='white'>発注日指定</font></td>";}
	jStrHTML = jStrHTML + "<td width='200px' bgcolor='<% = ORDER_TABLE_FIELD %>' NOWRAP>"+parent.fraKensaku.frmKensaku.selBase_Year.value;
	jStrHTML = jStrHTML + "年"+parent.fraKensaku.frmKensaku.selBase_Month.value;
	jStrHTML = jStrHTML + "月"+parent.fraKensaku.frmKensaku.selBase_Day.value;
	jStrHTML = jStrHTML + "日"+parent.fraKensaku.idYoubi.innerText+"</td></tr></table>";
	
	parent.fraTitle.idInputJoken.innerHTML = jStrHTML;
	parent.fraTitle.frmKensaku.selTenpo.value=parent.fraKensaku.frmKensaku.selTenpo.value;
	parent.fraTitle.frmKensaku.selBumon.value=parent.fraKensaku.frmKensaku.selBumon.value;
	parent.fraTitle.frmKensaku.hidrdoDate.value=parent.fraKensaku.frmKensaku.hidrdoDate.value;
	parent.fraTitle.frmKensaku.hidBaseDay.value=parent.fraKensaku.frmKensaku.hidBaseDay.value;
	
	var xPhase = "<% = Request("hidCommandPhase") %>";
	parent.fraKensaku.document.frmKensaku.hidZumiKensaku.value = xWhich;
	
	if (xPhase != "1"){
		//待ち画面ウインドウ表示
		showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
		parent.fraKensaku.document.frmKensaku.submit();
	}else{
		if (parent.fraList.ChkKoushin()){
			parent.fraList.document.frmKoushin.hidPhase.value=3;
			parent.fraList.document.frmKoushin.action="meisai.asp";
			//待ち画面ウインドウ表示
			showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
			parent.fraList.document.frmKoushin.submit();}
		else{
			return false;
		}
	}
//	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgHacchuzumiKensaku.disabled=true;
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
}
//データ更新開始
function KoushinKaishi()
{
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgHacchuzumiKensaku.disabled=true;
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.disabled=true;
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
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgHacchuzumiKensaku1()" onMouseOut="imgHacchuzumiKensaku2()">
		<img SRC="../images/hacchuzumi.gif" name="imgHacchuzumiKensaku" alt="発注済検索" onclick="KensakuKaishi(1);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
	if Request("hidCommandPhase") = "1" then
%>
	<!--更新ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if(parent.fraList.ChkKoushin()){KoushinKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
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
