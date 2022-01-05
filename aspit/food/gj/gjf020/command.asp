<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by山本
'*              : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev.12.2.3  明細表示ボタンの制御処理追加 by 土井
'*              : Rev 12.8.21 gjf029ダウンロード機能追加 by 酒匂
'*              : Rev 12.9.12 発注コメント機能追加対応 by tamura
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
<script type="text/javascript" language="javascript">
<!--
	history.forward(); 

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function saikensakuimg1()
{
	if (afIsEnabled(document.saikensakuimg)) {
	    document.saikensakuimg.src="../images/kensaku_on.gif";
	}
}
function saikensakuimg2()
{
	if (afIsEnabled(document.saikensakuimg)) {
	    document.saikensakuimg.src="../images/kensaku.gif";
	}
}
function meisaiimg1()
{
	if (afIsEnabled(document.meisaiimg)) {
	    document.meisaiimg.src="../images/meisai_on.gif";
	}
}
function meisaiimg2()
{
	if (afIsEnabled(document.meisaiimg)) {
	    document.meisaiimg.src="../images/meisai.gif";
	}
}
function closeimg1()
{
	document.closeimg.src="../images/tojiru_on.gif";
}
function closeimg2()
{
	document.closeimg.src="../images/tojiru.gif";
}

function preview1()
{
	if (afIsEnabled(document.preview)) {
	    document.preview.src="../images/preview_on.gif";
	}
}
function preview2()
{
	if (afIsEnabled(document.preview)) {
	    document.preview.src="../images/preview.gif";
	}
}
function download1(){
	if (afIsEnabled(document.download)) {
	    document.download.src="../images/download_on.gif";
	}
}
function download2(){
	if (afIsEnabled(document.download)) {
	    document.download.src="../images/download.gif";
	}
}
function menuimg1()
{
	document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
	document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
	document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
	document.topimg.src="../images/top.gif";
}

//チェックボックスの店舗選択チェック length:オブジェクトの数を返す
function asChkselect() {
    var j = 0;
    
    if (parent.fraMeisai.document.forms[0].chkSyoukai.length==null) {
        if (parent.fraMeisai.document.forms[0].chkSyoukai.checked == true)
             j++;
    } else {
        for (i = 0; i < parent.fraMeisai.document.forms[0].chkSyoukai.length; i++) {
            if (parent.fraMeisai.document.forms[0].chkSyoukai[i].checked == true)
                 j++;
        }
    }
    
    if (j == 0){
        alert("店舗を選択してください")
        return false;
    }
    return true;
}

//*************************ｳｲﾝﾄﾞｳの制御(start)**************************
var Win;
//出力用aspをオープンする
function asOpenRpt(){
	
	//Rev 12.2.3 明細画面の表示完了後に伝票表示処理を行うように修正
	var datachk = parent.fraMeisai.document.frmMeisai.hidDataChk.value;
	if (datachk == '1') {
		//RptWinは第3ｳｲﾝﾄﾞｳの名前
		Win = window.open("","RptWin","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		afPreview();
	}
}

//再検索
function asjSaikensaku(){
	//二重クリック防止
	asjButtondisable();

	parent.fraKensaku.document.frmSearch.hidSaikensaku.value = "1";
	parent.fraKensaku.document.frmSearch.submit();
}

//明細表示ボタン押下
function afPreview()
{
	//二重クリック防止
	asjButtondisable();

	//クッキー保存
	csSetCookie("idchkKamokuTanni", parent.fraKensaku.document.frmSearch.chkKamokuTanni.checked);
	if(parent.fraKensaku.document.frmSearch.chkHattyuCommentDisp != undefined){
		csSetCookie("HattyuCommentCheckbox", parent.fraKensaku.document.frmSearch.chkHattyuCommentDisp.checked);
	}
	parent.fraMeisai.document.frmMeisai.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraMeisai.document.frmMeisai.submit();
}

//二重クリック防止
function asjButtondisable(){
	<% If SESSION("PROCID") = P_CON_PROGRAM_ID_SHIIRE Then %>
	//明細表示ボタン
	document.meisaiimg.setAttribute("disabled", true);
	document.meisaiimg.src="../images/meisai_disable.gif";
	
	//再検索ボタン
	document.saikensakuimg.setAttribute("disabled", true);
	document.saikensakuimg.src="../images/kensaku_disable.gif";
	<% End If %>
}

//プレビューボタン押下
function asjPreviewKigyou()
{
    //二重クリック防止
	document.preview.setAttribute("disabled", true);
	document.preview.src="../images/preview_disable.gif";
	document.download.setAttribute("disabled", true);
	document.download.src="../images/download_disable.gif";	

	parent.fraKensaku.document.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage')
												 + '&hidDate=' + csGetCookie('hidDate')
												 + '&hidTime=' + csGetCookie('hidTime')
												 ;
	parent.fraKensaku.document.frmSearch.submit();
}

//ダウンロードボタン押下
function asjDownload()
{
    //二重クリック防止
	//preview.disabled=true;
	//document.preview.src="../images/preview_disable.gif";    
	//download.disabled=true;
	//document.download.src="../images/download_disable.gif";

    //日付の妥当チェック
    <% csChkDate "parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>

	//クッキー保存
	csSetCookie("idchkKamokuTanni", parent.fraKensaku.document.frmSearch.chkKamokuTanni.checked);

	parent.fraKensaku.document.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage')
												 + '&hidDate=' + csGetCookie('hidDate')
												 + '&hidTime=' + csGetCookie('hidTime')
												 + '&hidDownloadKigyo=1'
												 ;
	parent.fraKensaku.document.frmSearch.submit();
}

function asCloseRpt()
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

//*************************ｳｲﾝﾄﾞｳの制御(end)**************************

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd P_CON_TITLE %>
	return true;
}
function asWindowClose()
{
    top.window.close();
}
-->
</script>
<%
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body  onload="asjButtondisable();" onUnload="asCloseRpt();">
<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td>
		<table  width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<%
Select Case SESSION("PROCID")
'仕入先ログイン時
Case P_CON_PROGRAM_ID_SHIIRE
%>
		<!--再検索(使用不可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="saikensakuimg1()" onMouseOut="saikensakuimg2()">
					<img SRC="../images/kensaku_disable.gif" id="saikensakuimg" name="saikensakuimg" alt="再検索"
						 border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--明細表示ボタン(使用不可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="meisaiimg1()" onMouseOut="meisaiimg2()">
					<img SRC="../images/meisai_disable.gif" name="meisaiimg" alt="明細出力"
						 onclick="if (asChkselect()){asOpenRpt();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--閉じるボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="closeimg1()" onMouseOut="closeimg2()">
					<img SRC="../images/tojiru.gif" name="closeimg" alt="ｳｲﾝﾄﾞｳを閉じる"  
						 onclick="asWindowClose()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
<%
'企業ログイン時
Case P_CON_PROGRAM_ID_KIGYOU
%>
		<!--プレビューボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
					<img SRC="../images/preview.gif" id="preview" name="preview" alt="プレビュー"  border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ダウンロードボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="download1()" onMouseOut="download2()">
					<img src="../images/download.gif" name="download" alt="ダウンロード"
						 onclick="asjDownload();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
					<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
					<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
<%
End Select
%>
		</table>
	</td>
</tr>
</table>
<form action="meisai.asp" method="POST" name="frmInfo" target="fraMeisai">
    <input type="hidden" name="hidSelectKigyoCd">
    <input type="hidden" name="hidHattyubi">
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

<script type="text/javascript" language="javascript">
<!--
//=================================================
// 画面ロード時
//=================================================
$(function() {
//------------------------------------------------
// プレビューボタン押下時処理
//------------------------------------------------
    $("#preview").click(function () {
        if (afIsEnabled(document.preview)) {

            //日付の妥当チェック
            <% csChkDate "parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>

            //クッキー保存
            csSetCookie("idchkKamokuTanni", parent.fraKensaku.document.frmSearch.chkKamokuTanni.checked);

            asjPreviewKigyou();
        }
    });

//------------------------------------------------
// 再検索ボタン押下時処理
//------------------------------------------------
    $("#saikensakuimg").click(function(){
        if (afIsEnabled(document.saikensakuimg)) {
            if (confirm("検索条件：科目名を保持しますか？")==true){
                //クッキー保存
                csSetCookie("chkKamokuTanni"+"<%=Request("hidSelectKigyoCd")%>", parent.fraKensaku.document.frmSearch.selKamoku.value);
                csSetCookie("idchkKamokuTanni", parent.fraKensaku.document.frmSearch.chkKamokuTanni.checked);
                if(parent.fraKensaku.document.frmSearch.chkHattyuCommentDisp != undefined){
                    csSetCookie("HattyuCommentCheckbox", parent.fraKensaku.document.frmSearch.chkHattyuCommentDisp.checked);
                }
            }
            asjSaikensaku();
        }
    });
})

-->
</script>
