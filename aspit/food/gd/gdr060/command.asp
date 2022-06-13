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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2006/01/17 Ver 001 版数を001とする  by toho大森
'*              : Rev 15.7.22 No.15_024 請求業務改善対応 by 森川
'*              : Rev 15.8.19 No.15_024 請求業務改善(二次) 検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

// コマンドボタン動作処理
function imgHakko1()
{
	if (afIsEnabled(document.imgHakko)) {
	    document.imgHakko.src="images/Hakko_on.gif";
	}
}
function imgHakko2()
{
	if (afIsEnabled(document.imgHakko)) {
	    document.imgHakko.src="images/Hakko.gif";
	}
}
function imgSaihakko1()
{
	if (afIsEnabled(document.imgSaihakko)) {
	    document.imgSaihakko.src="images/saihakko_on.gif";
	}
}
function imgSaihakko2()
{
	if (afIsEnabled(document.imgSaihakko)) {
	    document.imgSaihakko.src="images/saihakko.gif";
	}
}
function imgKensaku1()
{
	document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
	document.imgKensaku.src="../images/kensakukaishi.gif";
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

function afAskEnd()
{
	// プログラム終了確認
	<% csAskEnd "請求書発行" %>
	return true;
}

var Win;
// ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

function afFrmInfo(xFlg)
{
    asDisableButtons();

	asWindowChk();

	if (xFlg == 0){
		//発行
		var url;
		var kubun;
		var ymf;
		var ymt;
		var yusen;
		var zero;
		var zeroNomi;
		var webFukumu;
		var webNomi;
		var chgMst;
		var mstChangeYMD_From;
		var mstChangeYMD_To;
		var diffDeposit;
		var autoWithdraw;
		var bankTransfer;
		
		if (parent.fraKensaku.document.frmKensaku.rdoKbn[0].checked == true){
			kubun = 3;			
		}else if (parent.fraKensaku.document.frmKensaku.rdoKbn[1].checked == true){
			kubun = 2;
		}else{
		    kubun = 6;
		}
		
		ymf = parent.fraKensaku.document.frmKensaku.TaishoFrom_Month.value;
		ymt = parent.fraKensaku.document.frmKensaku.TaishoTo_Month.value;
		if (parent.fraKensaku.document.frmKensaku.rdoYusenzyuni[0].checked == true){
			yusen = 3;			
		}else if (parent.fraKensaku.document.frmKensaku.rdoYusenzyuni[1].checked == true){
			yusen = 2;
		}else if (parent.fraKensaku.document.frmKensaku.rdoYusenzyuni[2].checked == true){
			yusen = 1;
		}else{
		    yusen = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkZero.checked == true){
			zero = 1;			
		}else{
		    zero = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkZeroNomi.checked == true){
			zeroNomi = 1;			
		}else{
		    zeroNomi = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkWebHakkouFukumu.checked == true){
			webFukumu = 1;			
		}else{
		    webFukumu = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkWebHakkouNomi.checked == true){
			webNomi = 1;			
		}else{
		    webNomi = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkChangeMst.checked == true){
		    chgMst = 1;			
		}else{
		    chgMst = 0;
		}
		mstChangeYMD_From = parent.fraKensaku.document.frmKensaku.MstChangeKikanFrom_Year.value + '/'
            + parent.fraKensaku.document.frmKensaku.MstChangeKikanFrom_Month.value + '/'
            + parent.fraKensaku.document.frmKensaku.MstChangeKikanFrom_Day.value;
		mstChangeYMD_To = parent.fraKensaku.document.frmKensaku.MstChangeKikanTo_Year.value + '/'
            + parent.fraKensaku.document.frmKensaku.MstChangeKikanTo_Month.value + '/'
            + parent.fraKensaku.document.frmKensaku.MstChangeKikanTo_Day.value;
		if (parent.fraKensaku.document.frmKensaku.chkDifferenceOfDeposit.checked == true){
		    diffDeposit = 1;			
		}else{
		    diffDeposit = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkAutomaticWithdrawal.checked == true){
		    autoWithdraw = 1;			
		}else{
		    autoWithdraw = 0;
		}
		if (parent.fraKensaku.document.frmKensaku.chkBankTransfer.checked == true){
		    bankTransfer = 1;			
		}else{
		    bankTransfer = 0;
		}
	
		url = 'crw.asp?hidPage='+ csGetCookie('hidPage') + 
			'&hidDate=' + csGetCookie('hidDate') + 
			'&hidTime=' + csGetCookie('hidTime') + 
			'&hidSessionId=' + parent.fraKensaku.document.frmKensaku.hidSessionId.value + 
			'&hidWkTime=' + parent.fraKensaku.document.frmKensaku.hidWkTime.value + 
			'&hidHakkoKbn=0' + 
			'&hidUserId=' + parent.fraKensaku.document.frmKensaku.hidUserId.value + 
			'&hidKigyoKbn=' + kubun + 
			'&hidSeiYMF=' + parent.fraKensaku.document.frmKensaku.TaishoFrom_Year.value + 
			'/' + ymf + 
			'&hidSeiYMT=' + parent.fraKensaku.document.frmKensaku.TaishoTo_Year.value + 
			'/' + ymt + 
			'&hidKigyoCdF=' + parent.fraKensaku.document.frmKensaku.txtFrom.value + 
			'&hidKigyoCdT=' + parent.fraKensaku.document.frmKensaku.txtTo.value + 
            '&hidTenpoCdF=' + parent.fraKensaku.document.frmKensaku.txtTenpoEigyoshoCDFrom.value + 
			'&hidTenpoCdT=' + parent.fraKensaku.document.frmKensaku.txtTenpoEigyoshoCDTo.value + 
			'&hidSeiNoF=' + parent.fraKensaku.document.frmKensaku.txtSeiNoFrom.value + 
			'&hidSeiNoT=' + parent.fraKensaku.document.frmKensaku.txtSeiNoTo.value + 
			'&hidKigyoNM=' + parent.fraKensaku.document.frmKensaku.txtKana.value + 
			'&hidZero=' + zero + 
			'&hidZeroNomi=' + zeroNomi + 
			'&hidWebHakkouFukumu=' + webFukumu + 
			'&hidWebHakkouNomi=' + webNomi + 
            '&hidChangeMst=' + chgMst +
            '&hidChangeMstKikanF=' + mstChangeYMD_From +
            '&hidChangeMstKikanT=' + mstChangeYMD_To +
            '&hidDiffDeposit=' + diffDeposit + 
            '&hidAutoWithdraw=' + autoWithdraw + 
            '&hidBankTransfer=' + bankTransfer + 
			'&hidYusenzyuni=' + yusen;
		Win = window.open(url,"RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	}
	else{
		//再発行
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
}

//発行ボタン押下時
function asOnClickHakko()
{
    if(parent.fraKensaku.afTaisyobiChk()){
        if (afIsEnabled(document.imgHakko)) {
      
            asDisableButtons();
            afFrmInfo(0);

        }
    }
    
}
//再発行ボタン押下時
function asOnClickSaiHakko()
{
    if(parent.fraKensaku.afTaisyobiChk()){
        if (afIsEnabled(document.imgSaihakko)) {
      
            asDisableButtons();
            afFrmInfo(1);

        }
    }
    
}
//発行・再発行ボタン無効化
function asDisableButtons()
{
    imgHakko.setAttribute("disabled", true);
    imgHakko.src="images/hakko_disable.gif";
    imgSaihakko.setAttribute("disabled", true);
    imgSaihakko.src="images/saihakko_disable.gif";
}
-->
</script>
</head>
<%
	Call csGetCookie
	Call csSetCookie
%>
<body onUnload="asWindowChk();">
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--発行ボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
					<img SRC="images/Hakko.gif" name="imgHakko" alt="発行" onclick="asOnClickHakko()" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--再発行ボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgSaihakko1()" onMouseOut="imgSaihakko2()">
					<img SRC="images/saihakko.gif" name="imgSaihakko" alt="再発行" onclick="asOnClickSaiHakko()" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
	</td>
</tr>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
<form action="kensaku.asp" name="frmKensaku" target="fraKensaku">
</form>
</table>
</body>
</html>
