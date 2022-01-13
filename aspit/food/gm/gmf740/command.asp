<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2001/12/07 Ver 001 版数を001とする  by 山村
'*  　　　　		: 2009/02/26 Rev 9.2.26 登録状況ﾀﾞｳﾝﾄｰﾄﾞ機能追加(ｲｰﾄｱﾝﾄﾞ様対応)  by 土井
'*  　　　　		: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgKoushin1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function imgKoushin2()
{
document.imgKoushin.src="../images/koushin.gif";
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
function imgClose1()
{
document.imgClose.src="../images/tojiru_on.gif";
}
function imgClose2()
{
document.imgClose.src="../images/tojiru.gif";
}
function imgDownLoad1()
{
    if (afIsEnabled(document.imgDownLoad)) {
		document.imgDownLoad.src="../images/download_on.gif";
	}
}
function imgDownLoad2()
{
    if (afIsEnabled(document.imgDownLoad)) {
		document.imgDownLoad.src="../images/download.gif";
	}
}
function imgUpLoad1()
{
    if (afIsEnabled(document.imgUpLoad)) {
        document.imgUpLoad.src="../images/upload_on.gif";
    }
}
function imgUpLoad2()
{
    if (afIsEnabled(document.imgUpLoad)) {
        document.imgUpLoad.src="../images/upload.gif";
    }
}
function imgKakunin1()
{
document.imgKakunin.src="../images/ikkatukakunin_on.gif";
}
function imgKakunin2()
{
document.imgKakunin.src="../images/ikkatukakunin.gif";
}
//登録状況ダウンロード
function imgTJDownLoad1()
{
document.imgTJDownLoad.src="images/tj_download_on.gif";
}
function imgTJDownLoad2()
{
document.imgTJDownLoad.src="images/tj_download.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "オーダブックダウンロード" %>
	return true;
}
<%
	call csFuncChkDate
%>
//検索
function asSearch()
{
    if (afIsEnabled(document.imgKensaku)) {
        asDisableButton();
        if (parent.fraSearch.afChkSearch() == false){
            document.imgKensaku.removeAttribute("disabled");
            return false;
        }
        parent.fraSearch.asjSetCookie();
        return true;
    }
}

function asDownLoad()
{
	parent.fraList.frmChgPage.DownLoadFlg.value=1;
	parent.fraList.frmChgPage.submit();
	parent.fraList.frmChgPage.DownLoadFlg.value=0;
}

function asUpLoad()
{
    if (afIsEnabled(document.imgUpLoad)) {
        imgUpLoad.setAttribute("disabled", true);
        imgUpLoad.src="../images/upload_disable.gif";
        frmUpLoad.submit();
    }
}

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

var subWinDL;
function asWindowChkDL()
{
	if (subWinDL==null){
		return true;
	}
	if (subWinDL.closed){
		return true;
	}else{
		subWinDL.close();
	}
}	

//登録状況ダウンロード押下
function asTJDownLoadSubWin()
{
	var url
	var option
	
	asWindowChk();
	
	url = 'download.asp?hidPhase=0';
	option = 'width=500,height=230,'
	//option = 'width=500,height=830,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWinDL = window.open(url,'subWindowDL',option)
}

//検索時、検索ボタンとダウンロードボタンを押下不可とする
function asDisableButton() {
    document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgDownLoad.setAttribute("disabled", true);
	document.imgDownLoad.src="../images/download_disable.gif";
}

//-->
</script>
</head>

<body onunload="asWindowChkDL();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

	<%	'HTML文作成
		select case Request("hidCommandPhase")
		case "0"
		'検索後表示
			%>
			<!--ダウンロードボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
				<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ不可" WIDTH="90" HEIGHT="18"></td></tr>
			<%
		case else
		'初期表示
			%>
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asDownLoad();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<%
		end select	%>
			<!--アップロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="asUpLoad();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<% if cstr(Session("WK_ComType")) <> CON_SIIRE then %>
			<!--Rev 9.2.26 登録状況ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTJDownLoad1()" onMouseOut="imgTJDownLoad2()">
				<img SRC="images/tj_download.gif" name="imgTJDownLoad" alt="登録状況ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asTJDownLoadSubWin();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<% end if %>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ｱｯﾌﾟﾛｰﾄﾞ-->
		<form action="list.asp?DownLoadFlg=2" method="POST" name="frmUpLoad" target="fraList"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
