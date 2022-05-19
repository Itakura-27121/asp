<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="ghf320common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴      : 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">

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
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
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
function afModoruimg1()
{
    if (afIsEnabled(document.imgModoru)) {
		document.imgModoru.src="../images/playback_on.gif";
	}
}
function afModoruimg2()
{
    if (afIsEnabled(document.imgModoru)) {
		document.imgModoru.src="../images/playback.gif";
	}
}

//検索ボタン押下時
function afKensaku(intKubun)
{	
	//ボタン制御
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKensaku.setAttribute("disabled", true);
	console.log("afKensaku");
	
	//ｸｯｷｰ保存
	parent.fraKensaku.asjSetCookie();

	//明細画面呼び出し
	if (intKubun == '0') {
		//通常検索用
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value = '';
		//検索ﾍﾟｰｼﾞのﾘｾｯﾄ
		if (parent.fraKensaku.document.frmKensaku.hidKensakuHoukou){parent.fraKensaku.document.frmKensaku.hidKensakuHoukou.value = 0};
		if (parent.fraKensaku.document.frmKensaku.hidRcdNumber){parent.fraKensaku.document.frmKensaku.hidRcdNumber.value = 0};
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '1') {
		//アラート検索用
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value = '';
		//検索ﾍﾟｰｼﾞのﾘｾｯﾄ
		if (parent.fraKensaku.document.frmKensaku.hidKensakuHoukou){parent.fraKensaku.document.frmKensaku.hidKensakuHoukou.value = 0};
		if (parent.fraKensaku.document.frmKensaku.hidRcdNumber){parent.fraKensaku.document.frmKensaku.hidRcdNumber.value = 0};
		parent.fraKensaku.document.frmKensaku.action = "meisai_alert.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '2') {
	    //入出庫明細検索用
	    document.imgKensaku.setAttribute("disabled", true);
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value = '';
		parent.fraKensaku.document.frmKensaku.action = "meisai_nyusyukko.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '3') {
		//入出庫明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value = '';
		parent.fraKensaku.document.frmKensaku.action = "meisai_nyusyukko.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '4') {
	    //出荷明細検索用
	    document.imgKensaku.setAttribute("disabled", true);
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_syukka.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else {
		//出荷明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_syukka.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
}

//検索ボタン押下時(画面遷移時)
function afKensaku2(intKubun)
{	
	//ボタン制御
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKensaku.setAttribute("disabled", true);
	console.log("afKensaku2");
	
	//明細画面呼び出し
	if (intKubun == '0') {
		//通常検索用
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '1') {
		//アラート検索用
		parent.fraKensaku.document.frmKensaku.action = "meisai_alert.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '2') {
		//入出庫明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_nyusyukko.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '3') {
		//入出庫明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_nyusyukko.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else if (intKubun == '4') {
		//出荷明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_syukka.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();

	} else {
		//出荷明細検索用
		document.imgModoru.src="../images/playback_disable.gif";
		document.imgModoru.setAttribute("disabled", true);
		parent.fraKensaku.document.frmKensaku.action = "meisai_syukka.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
}

// 2重クリック防止
function afDisable()
{
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
//	imgModoru.src="../images/playback_disable.gif"
//	imgModoru.setAttribute("disabled", true);
}

//「検索」押下時の連打対応
function afKensakuOnclick(intKubun){
    console.log(afIsEnabled(document.imgKensaku));
    if (afIsEnabled(document.imgKensaku)) {
        if(parent.fraKensaku.afInputChk()){afKensaku(intKubun);}
    }
}

function afAskEnd(intAlertKubun)
{
	if (intAlertKubun == '1') {
		<% csAskEnd "在庫照会（アラート検索）" %>
	} else {
		<% csAskEnd "在庫照会" %>	
	}
	return true;
}

//-->
</script>
</head>
<% 
Dim intKubun

	call csSetCookie
	call csGetCookie	'クッキー取得関数の呼び出し
	
	if Request("hidAlertKubun") = "" and Request("hidCommandHyojiFlg") = "" then
		intKubun = 0	'初期在庫画面照会

	elseif Request("hidAlertKubun") = "1" and Request("hidCommandHyojiFlg") = "" then
		intKubun = 1	'初期在庫ｱﾗｰﾄ検索画面照会

	elseif Request("hidAlertKubun") = "" and Request("hidCommandHyojiFlg") = "0" then
		intKubun = 2	'入出庫明細画面照会(通常在庫照会遷移)

	elseif Request("hidAlertKubun") = "1" and Request("hidCommandHyojiFlg") = "0" then
		intKubun = 3	'入出庫明細画面照会(ｱﾗｰﾄ検索在庫照会遷移)

	elseif Request("hidAlertKubun") = "" and Request("hidCommandHyojiFlg") = "1" then
		intKubun = 4	'出荷明細照会画面(通常在庫照会遷移)

	elseif Request("hidAlertKubun") = "" and Request("hidCommandHyojiFlg") = "1" then
		intKubun = 5	'出荷明細照会画面(ｱﾗｰﾄ検索在庫照会遷移)

	end if
	
%>
<%	if Request("hidKensakuFlg") = "1" then	%>
<body onload="afKensaku2(<%=intKubun%>)">
<%	else	%>
<body>
<%	end if	%>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensakuOnclick(<%=intKubun%>);" border="0" width="90px" height="18px"></td></a></tr>
		<%	if Request("hidCommandHyojiFlg") = "0" then	%>
			<tr>
				<!-- 前画面へ戻る -->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afModoruimg1()" onMouseOut="afModoruimg2()">
				<img src="../images/playback.gif" name="imgModoru" alt="前画面に戻る"  
					onclick="JavaScript:frmModoru.submit();" border="0" width="90px" height="18px"></a></td></tr>
		<%	elseif Request("hidCommandHyojiFlg") = "1" then %>
			<tr>
				<!-- 前画面へ戻る -->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afModoruimg1()" onMouseOut="afModoruimg2()">
				<img src="../images/playback.gif" name="imgModoru" alt="前画面に戻る"  
					onclick="JavaScript:frmModoru2.submit();" border="0" width="90px" height="18px"></a></td></tr>
		<%	end if	%>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd(<%=Request("hidAlertKubun")%>)){JavaScript:frmMenu.submit();}" border="0" width="90px" height="18px"></a></td></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd(<%=Request("hidAlertKubun")%>)){JavaScript:frmLogin.submit();}" border="0" width="90px" height="18px"></a></td></tr>
		</table>

	<!--前画面に戻る(在庫照会初期画面)-->
	<%	if Request("hidAlertKubun") = "" then	%>
	<form action="default.asp" method="POST" name="frmModoru" target="_parent">
	<%	else	%>
	<form action="default_alert.asp" method="POST" name="frmModoru" target="_parent">
	<%	end if	%>
		<input type="hidden" name="hidSessionID" value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="hidDispKensu" value="<%=Request("hidDispKensu")%>">
		<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
		<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani" value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidUpdPhase" value="0">
	    <input type="hidden" name="hidDefaultHyojiFlg" value="10">
	    <input type="hidden" name="hidCommandHyojiFlg" value="0">
	</form>

	<!--前画面に戻る(在庫入出庫明細画面)-->
	<%	if Request("hidAlertKubun") = "" then	%>
	<form action="default.asp" method="POST" name="frmModoru2" target="_parent">
	<%	else	%>
	<form action="default_alert.asp" method="POST" name="frmModoru2" target="_parent">
	<%	end if	%>
		<input type="hidden" name="hidSessionID" value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
		<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani" value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidUpdPhase" value="0">
		<input type="hidden" name="hidSiiresakiCd" value="<%=Request("hidSiiresakiCd")%>">	
		<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">	
		<input type="hidden" name="hidEigyosyoNm" value="<%=Request("hidEigyosyoNm")%>">	
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">	
		<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">	
		<input type="hidden" name="hidSyokuzaiCd" value="<%=Request("hidSyokuzaiCd")%>">	
		<input type="hidden" name="hidSyokuzaiNm" value="<%=Request("hidSyokuzaiNm")%>">	
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">	
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">	
		<input type="hidden" name="hidKikaku" value="<%=Request("hidKikaku")%>">	
		<input type="hidden" name="hidTani" value="<%=Request("hidTani")%>">	
		<input type="hidden" name="hidIrisu" value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidZaikoTani" value="<%=Request("hidZaikoTani")%>">
	    <input type="hidden" name="hidDefaultHyojiFlg" value="11">
	    <input type="hidden" name="hidCommandHyojiFlg" value="1">
	</form>

	<!--検索-->
	<%	if Request("hidAlertKubun") = "" then	%>
	<form action="default.asp" method="POST" name="frmKensakukaisi" target="_parent">
	<%	else	%>
	<form action="default_alert.asp" method="POST" name="frmKensakukaisi" target="_parent">
	<%	end if	%>
		<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
	    <input type="hidden" name="hidDefaultHyojiFlg" value="10">
	    <input type="hidden" name="hidCommandHyojiFlg" value="1">
	</form>
	
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	    <input type="hidden" name="hidCommandPhase" value="<%=Request("hidCommandPhase")%>">
	</form>

	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>
