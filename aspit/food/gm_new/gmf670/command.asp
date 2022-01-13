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
'*  更新履歴		: 2001/11/29 Ver 001 版数を001とする  by 山村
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
document.imgDownLoad.src="../images/download_on.gif";
}
function imgDownLoad2()
{
document.imgDownLoad.src="../images/download.gif";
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "従業員ダウンロード" %>
	return true;
}
<%
	call csFuncChkDate
%>
//検索
function asSearch()
{
    if (afIsEnabled(document.imgKensaku)) {
        parent.fraSearch.afChkFromTo();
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
//-->
</script>
</head>

<body>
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
