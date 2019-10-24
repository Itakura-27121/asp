<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンド画面を表示
'*  備考			:
'*  更新履歴		: 2003/03/05 Ver 001 版数を001とする  by 不老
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function koushinimg1()
{
document.imgKoushin.src="images/koushinsyori_on.gif";
}
function koushinimg2()
{
document.imgKoushin.src="images/koushinsyori.gif";
}
function koushinimg3()
{
document.imgKoushin.src="images/koushinsyori_disable.gif";
}
function menuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function menuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function topimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function topimg2()
{
document.imgTop.src="../images/top.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "売上更新処理" %>
	return true;
}

function afChkMukou()
{	
	if((parent.fraList.document.frmList.hidUpdt.value)==1)
	{
		if (confirm("入力が無効になりますが、キャンセルしてよろしいですか？")==true)
		{		
			return true;
		} else {
			return false;
		}
	}
	return true;
}

function afChkMinyuryoku()
{
	if((parent.fraList.document.frmList.hidUpdt.value)==0) {
		alert("1件以上新売上日を設定してください");
		return false;
	}
	else {
		if (afChkYmd()==true) {
			if (confirm("更新します。よろしいですか？")==true) {		
				return true;
			}
			else {
				return false;
			}
		}
		else
		{
			return false;
		}	
	}
	return true;
}

//検索ボタン押下時設定
function asKensaku()
{
	if(parent.fraKensaku.afChkKikan()==true)
	{
		frmList.hidPhase.value = 0;
		frmList.hidKoushinCnt.value = 0;
		frmList.selKensu.value = parent.fraKensaku.document.frmKensaku.selKensu.value;
		frmList.selKigyo.value = parent.fraKensaku.document.frmKensaku.selKigyo.value;
		frmList.selTenpo.value = parent.fraKensaku.document.frmKensaku.selTenpo.value;
		frmList.selYearF.value = parent.fraKensaku.document.frmKensaku.selYearF.value;
		frmList.selMonthF.value = parent.fraKensaku.document.frmKensaku.selMonthF.value;
		frmList.selDayF.value = parent.fraKensaku.document.frmKensaku.selDayF.value;
		frmList.selYearT.value = parent.fraKensaku.document.frmKensaku.selYearT.value;
		frmList.selMonthT.value = parent.fraKensaku.document.frmKensaku.selMonthT.value;
		frmList.selDayT.value = parent.fraKensaku.document.frmKensaku.selDayT.value;
		frmList.submit();
	}
}

//日付の妥当性チェック
function afChkYmd()
{
	var i
	
	for (i=0; i<parent.fraList.document.frmList.hidKoushinCnt.value; i++){
		switch (i){
			case 0:
				if (parent.fraList.document.frmList.selYY0.value != "0000" || parent.fraList.document.frmList.selMM0.value != "00" || parent.fraList.document.frmList.selDD0.value != "00"){
					<% csChkDate "parent.fraList.document.frmList.selYY0","parent.fraList.document.frmList.selMM0","parent.fraList.document.frmList.selDD0" %>}
				break;	
			case 1:
				if (parent.fraList.document.frmList.selYY1.value != "0000" || parent.fraList.document.frmList.selMM1.value != "00" || parent.fraList.document.frmList.selDD1.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY1","parent.fraList.document.frmList.selMM1","parent.fraList.document.frmList.selDD1" %>};
				break;	
			case 2:
				if (parent.fraList.document.frmList.selYY2.value != "0000" || parent.fraList.document.frmList.selMM2.value != "00" || parent.fraList.document.frmList.selDD2.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY2","parent.fraList.document.frmList.selMM2","parent.fraList.document.frmList.selDD2" %>};
				break;	
			case 3:
				if (parent.fraList.document.frmList.selYY3.value != "0000" || parent.fraList.document.frmList.selMM3.value != "00" || parent.fraList.document.frmList.selDD3.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY3","parent.fraList.document.frmList.selMM3","parent.fraList.document.frmList.selDD3" %>};
				break;	
			case 4:
				if (parent.fraList.document.frmList.selYY4.value != "0000" || parent.fraList.document.frmList.selMM4.value != "00" || parent.fraList.document.frmList.selDD4.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY4","parent.fraList.document.frmList.selMM4","parent.fraList.document.frmList.selDD4" %>};
				break;	
			case 5:
				if (parent.fraList.document.frmList.selYY5.value != "0000" || parent.fraList.document.frmList.selMM5.value != "00" || parent.fraList.document.frmList.selDD5.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY5","parent.fraList.document.frmList.selMM5","parent.fraList.document.frmList.selDD5" %>};
				break;	
			case 6:
				if (parent.fraList.document.frmList.selYY6.value != "0000" || parent.fraList.document.frmList.selMM6.value != "00" || parent.fraList.document.frmList.selDD6.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY6","parent.fraList.document.frmList.selMM6","parent.fraList.document.frmList.selDD6" %>};
				break;	
			case 7:
				if (parent.fraList.document.frmList.selYY7.value != "0000" || parent.fraList.document.frmList.selMM7.value != "00" || parent.fraList.document.frmList.selDD7.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY7","parent.fraList.document.frmList.selMM7","parent.fraList.document.frmList.selDD7" %>};
				break;	
			case 8:
				if (parent.fraList.document.frmList.selYY8.value != "0000" || parent.fraList.document.frmList.selMM8.value != "00" || parent.fraList.document.frmList.selDD8.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY8","parent.fraList.document.frmList.selMM8","parent.fraList.document.frmList.selDD8" %>};
				break;	
			case 9:
				if (parent.fraList.document.frmList.selYY9.value != "0000" || parent.fraList.document.frmList.selMM9.value != "00" || parent.fraList.document.frmList.selDD9.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY9","parent.fraList.document.frmList.selMM9","parent.fraList.document.frmList.selDD9" %>};
				break;	
			case 10:
				if (parent.fraList.document.frmList.selYY10.value != "0000" || parent.fraList.document.frmList.selMM10.value != "00" || parent.fraList.document.frmList.selDD10.value != "00"){
					<% csChkDate "parent.fraList.document.frmList.selYY10","parent.fraList.document.frmList.selMM10","parent.fraList.document.frmList.selDD10" %>}
				break;	
			case 11:
				if (parent.fraList.document.frmList.selYY11.value != "0000" || parent.fraList.document.frmList.selMM11.value != "00" || parent.fraList.document.frmList.selDD11.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY11","parent.fraList.document.frmList.selMM11","parent.fraList.document.frmList.selDD11" %>};
				break;	
			case 12:
				if (parent.fraList.document.frmList.selYY12.value != "0000" || parent.fraList.document.frmList.selMM12.value != "00" || parent.fraList.document.frmList.selDD12.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY12","parent.fraList.document.frmList.selMM12","parent.fraList.document.frmList.selDD12" %>};
				break;	
			case 13:
				if (parent.fraList.document.frmList.selYY13.value != "0000" || parent.fraList.document.frmList.selMM13.value != "00" || parent.fraList.document.frmList.selDD13.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY13","parent.fraList.document.frmList.selMM13","parent.fraList.document.frmList.selDD13" %>};
				break;	
			case 14:
				if (parent.fraList.document.frmList.selYY14.value != "0000" || parent.fraList.document.frmList.selMM14.value != "00" || parent.fraList.document.frmList.selDD14.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY14","parent.fraList.document.frmList.selMM14","parent.fraList.document.frmList.selDD14" %>};
				break;	
			case 15:
				if (parent.fraList.document.frmList.selYY15.value != "0000" || parent.fraList.document.frmList.selMM15.value != "00" || parent.fraList.document.frmList.selDD15.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY15","parent.fraList.document.frmList.selMM15","parent.fraList.document.frmList.selDD15" %>};
				break;	
			case 16:
				if (parent.fraList.document.frmList.selYY16.value != "0000" || parent.fraList.document.frmList.selMM16.value != "00" || parent.fraList.document.frmList.selDD16.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY16","parent.fraList.document.frmList.selMM16","parent.fraList.document.frmList.selDD16" %>};
				break;	
			case 17:
				if (parent.fraList.document.frmList.selYY17.value != "0000" || parent.fraList.document.frmList.selMM17.value != "00" || parent.fraList.document.frmList.selDD17.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY17","parent.fraList.document.frmList.selMM17","parent.fraList.document.frmList.selDD17" %>};
				break;	
			case 18:
				if (parent.fraList.document.frmList.selYY18.value != "0000" || parent.fraList.document.frmList.selMM18.value != "00" || parent.fraList.document.frmList.selDD18.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY18","parent.fraList.document.frmList.selMM18","parent.fraList.document.frmList.selDD18" %>};
				break;	
			case 19:
				if (parent.fraList.document.frmList.selYY19.value != "0000" || parent.fraList.document.frmList.selMM19.value != "00" || parent.fraList.document.frmList.selDD19.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY19","parent.fraList.document.frmList.selMM19","parent.fraList.document.frmList.selDD19" %>};
				break;	
			case 20:
				if (parent.fraList.document.frmList.selYY20.value != "0000" || parent.fraList.document.frmList.selMM20.value != "00" || parent.fraList.document.frmList.selDD20.value != "00"){
					<% csChkDate "parent.fraList.document.frmList.selYY20","parent.fraList.document.frmList.selMM20","parent.fraList.document.frmList.selDD20" %>}
				break;	
			case 21:
				if (parent.fraList.document.frmList.selYY21.value != "0000" || parent.fraList.document.frmList.selMM21.value != "00" || parent.fraList.document.frmList.selDD21.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY21","parent.fraList.document.frmList.selMM21","parent.fraList.document.frmList.selDD21" %>};
				break;	
			case 22:
				if (parent.fraList.document.frmList.selYY22.value != "0000" || parent.fraList.document.frmList.selMM22.value != "00" || parent.fraList.document.frmList.selDD22.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY22","parent.fraList.document.frmList.selMM22","parent.fraList.document.frmList.selDD22" %>};
				break;	
			case 23:
				if (parent.fraList.document.frmList.selYY23.value != "0000" || parent.fraList.document.frmList.selMM23.value != "00" || parent.fraList.document.frmList.selDD23.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY23","parent.fraList.document.frmList.selMM23","parent.fraList.document.frmList.selDD23" %>};
				break;	
			case 24:
				if (parent.fraList.document.frmList.selYY24.value != "0000" || parent.fraList.document.frmList.selMM24.value != "00" || parent.fraList.document.frmList.selDD24.value != "00") {
					<% csChkDate "parent.fraList.document.frmList.selYY24","parent.fraList.document.frmList.selMM24","parent.fraList.document.frmList.selDD24" %>};
				break;	
		}
	}
	return true;
}

//-->
</script>

<body onload="">
<table height="100%" width="100%">
	<tr align="center"><td>
<!--コマンドボタン表示-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<%if request("hidCommandPhase") = 1 then%>
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="if (afChkMukou()){asKensaku();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%else%>
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="asKensaku()" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%end if%>
		<tr>
			<%if request("hidCommandPhase") = 1 then%>
				<!--更新ボタン(使用可)-->
				<td NOWRAP><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
				<img SRC="images/koushinsyori.gif" name="imgKoushin" alt="更新" 
				onclick="if (afChkMinyuryoku()){parent.fraList.document.frmList.hidPhase.value=2;parent.fraList.document.frmList.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%else%>
				<!--更新不可ボタン(使用可)-->
				<td NOWRAP>
				<img SRC="images/koushinsyori_disable.gif" name="imgKoushin" alt="更新不可" 
				border="0" WIDTH="90" HEIGHT="18" disabled></td>
			<%end if%>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<%if request("hidCommandPhase") = 1 then%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){if (afChkMukou()){parent.fraList.document.frmList.hidPhase.value=3;parent.fraList.document.frmList.submit();frmMunu.submit();}}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%else%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%end if%>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<%if request("hidCommandPhase") = 1 then%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
				onclick="if(askEnd()){if (afChkMukou()){parent.fraList.document.frmList.hidPhase.value=3;parent.fraList.document.frmList.submit();frmLogin.submit();}}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%else%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<%end if%>
		</tr>

<!--リスト-->
<form action="list.asp" method="post" name="frmList" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>">
	<input type="hidden" name="hidKoushinCnt" value="<%=Request("hidKoushinCnt")%>">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpdt" value="0">
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
	<input type="hidden" name="selKigyo" value="<%=Request("selKigyo")%>">
	<input type="hidden" name="selTenpo" value="<%=Request("selTenpo")%>">
	<input type="hidden" name="selYearF" value="<%=Request("selYearF")%>">
	<input type="hidden" name="selMonthF" value="<%=Request("selMonthF")%>">
	<input type="hidden" name="selDayF" value="<%=Request("selDayF")%>">
	<input type="hidden" name="selYearT" value="<%=Request("selYearT")%>">
	<input type="hidden" name="selMonthT" value="<%=Request("selMonthT")%>">
	<input type="hidden" name="selDayT" value="<%=Request("selDayT")%>">
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false">
</form>

<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>	
</table>
</td></tr></table>

</body>

</html>

