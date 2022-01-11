<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/03/01 Ver 001 版数を001とする  by 中本
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)){
        document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2()
    {
    if (afIsEnabled(document.imgKensaku)){
        document.imgKensaku.src="../images/kensakukaishi.gif";}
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
function afKoushinimg1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function afKoushinimg2()
{
document.imgKoushin.src="../images/koushin.gif";
}
function imgFukusya1(){
    if (afIsEnabled(document.imgFukusya)){
		document.imgFukusya.src="../images/fukusya_on.gif";}
}
function imgFukusya2(){
    if (afIsEnabled(document.imgFukusya)){
		document.imgFukusya.src="../images/fukusya.gif";}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "店舗仕入先選択マスタ" %>
	return true;
}

//検索開始
function KensakuKaishi()
{
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif";

        parent.fraList.asSetDispCnt();
        parent.fraList.frmSearch.submit();
    }
}

var Win;
function afcopy()
{

<%	'別ウィンドウにてオープン → 追加 %>
	Win = window.open('','fraCopyKensaku','Width=770,Height=660,toolbar=no,menubar=no,scrollbar=yes,status=no,location=no,resizable=yes');
	Win.moveTo(0,0);
	frmCopy.submit();
}
//ｳｲﾝﾄﾞｳを閉じる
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

</head>
<body onunload="asWindowChk();">
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--検索ボタン(使用可)-->
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--複写登録ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgFukusya1()" onMouseOut="imgFukusya2()">
		<img SRC="../images/fukusya.gif" name="imgFukusya" alt="複写登録" onclick="afcopy();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
			onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</tr>
	</table>
		<form action="copydef.asp" method="POST" name="frmCopy" target="fraCopyKensaku">
		</form>
	</TD></TR>
	</TABLE>
	
</body>
</html>

