<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/03/23 Ver 001 ?A???d001?A?・?e  by ?c??
'*              : 2004/06/22 Ver 4.6.22 ２重ｸﾘｯｸ防止追加 by 山村
'*              : 2006/06/30 Ver 6.6.30 クッキー設定処理追加 by T.Yoshimura
'*              : 2010/03/24 Ver 10.3.24 SVF対応 by 樋野
'*              : 2012/12/20 Rev 12.12.20 帳票のポップアップ機能追加　by 渡邉
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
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
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreviewimg1()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2()
{
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview.gif";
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

// プレビューボタン押下時の処理
function afPreview(pPop)
{
	if(!parent.fraList.afPreview_Chk()) {
		return false;
	}
	
	//設定で再出力する場合は出力方法の値を非ポップアップに設定
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=0;
	}
	
	imgPreview.setAttribute("disabled", true);
	imgPreview.src="../images/preview_disable.gif";
	
	var searchAction = '../gsr080/meisai.asp'
		+ '?hidPage=' + csGetCookie('hidPage')
		+ '&hidDate=' + csGetCookie('hidDate')
		+ '&hidTime=' + csGetCookie('hidTime');
	
	parent.fraList.document.frmSearch.action = searchAction;
	parent.fraList.document.frmSearch.target = "fraMeisai";
	parent.fraList.document.frmSearch.submit();
	
	//設定で再出力する場合は出力方法の値をポップアップに戻す
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=1;
	}
	
	parent.fraList.afjWinClose();
}

// プレビューボタン押下時の処理
function afPreview_Pop(pPop)
{
	if(!parent.fraList.afPreview_Chk()) {
		return false;
	}
	
	//設定で再出力する場合は出力方法の値をポップアップに設定
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=1;
	}
	
	imgPreview.removeAttribute("disabled");
	Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	imgPreview.src="../images/preview.gif";
	
	var searchAction = '../gsr080/meisai.asp'
		+ '?hidPage=' + csGetCookie('hidPage')
		+ '&hidDate=' + csGetCookie('hidDate')
		+ '&hidTime=' + csGetCookie('hidTime');
	
	parent.fraList.document.frmSearch.action = searchAction;
	parent.fraList.document.frmSearch.target = "RptFrame";
	parent.fraList.document.frmSearch.submit();
	
	//設定で再出力する場合は出力方法の値を非ポップアップに戻す
	if(pPop==1) {
		parent.fraList.document.frmSearch.hidPop.value=0;	
	}
	parent.fraList.afjWinClose();
}

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "仕入先別順位表" %>
	return true;
}

// ｳｲﾝﾄﾞｳを閉じる
var Win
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

//-->
</script>
<%
	'ActiveReport画面から呼ばれるため必須
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー設定関数の呼び出し
%>
</head>

<body onunload="asWindowChk();">
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
				<img src="../images/preview.gif" name="imgPreview" alt="プレビュー"
				 onclick="if(parent.fraList.afPopChk()){asWindowChk();afPreview(0);}else{asWindowChk();afPreview_Pop(0);}"
				 border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"
				 onclick="if(afAskEnd()){asWindowChk();frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"
				 onclick="if(afAskEnd()){asWindowChk();frmLogin.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
	</td></tr>
	</table>
	
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>
