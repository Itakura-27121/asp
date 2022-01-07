<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/07/08 Rev 8.7.2 新規作成  by M.Iiduka
'*                : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
function afIsEnabled(obj) 
{
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKoushin)) {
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
function imgKoushin1(){
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/Koushin_on.gif";
    }
}
function imgKoushin2(){
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/Koushin.gif";
    }
}

//2重クリック防止
function afDisable(){
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
	imgKoushin.src="../images/koushin_disable.gif"
	imgKoushin.setAttribute("disabled", true);	
}
//2重クリック解除(検索)
function afDisOffKensaku(){
	imgKensaku.src="../images/kensakukaishi.gif"
	imgKensaku.removeAttribute("disabled");
}
//2重クリック解除(更新)
function afDisOffKoushin(){
	imgKoushin.src="../images/koushin.gif"
	imgKoushin.removeAttribute("disabled");
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "棚卸単位変換マスタ" %>
	return true;
}

//検索
function afKensaku()
{
    if(afIsEnabled(document.imgKensaku)){
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif"
        parent.fraKensaku.asSetDispCnt();
        parent.fraKensaku.frmSearch.submit();
    }
}

//更新
function afKoushin()
{
    if(afIsEnabled(document.imgKoushin)){
        imgKoushin.setAttribute("disabled", true);
        imgKoushin.src="../images/koushin_disable.gif"

        if (confirm("更新しますか？")==false){
            return false;
        }
        //更新
        if (parent.fraMeisai.afChkData(parent.fraMeisai.frmIchiran.hidDispKensu.value,2)==false){
            return false;
        }
        afDisable();
        parent.fraMeisai.frmIchiran.hidUpFlg.value=2;
        parent.fraMeisai.frmIchiran.submit();		
        return true;
    }
}

//-->
</script>

</head>
<body onload="parent.fraKensaku.location.href='kensaku.asp';">
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--検索ボタン(使用可)-->
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afKensaku()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="afKoushin();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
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

