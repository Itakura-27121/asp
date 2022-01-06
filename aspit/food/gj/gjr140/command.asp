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
'*  更新履歴    : 2004/01/08 Ver 001 版数を001とする  by 山村
'*              : 2009/04/22 Rev 9.4.22 単価、単位、金額表示追加 by M.Iiduka
'*              : 2010/03/17 Rev 10.3.17 SVF化対応 by 大庭
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
history.forward(); 
//日付妥当チェック(検索ボタン押下時)
function ajDateChk()
{
	
	if (parent.fraKensaku.document.frmSearch.rdoDate[0].checked==true){
		<% csChkDate "parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>;
		}
	else if (parent.fraKensaku.document.frmSearch.rdoDate[1].checked==true){
			<% csChkDate "parent.fraKensaku.document.frmSearch.OrderNen","parent.fraKensaku.document.frmSearch.OrderTuki","parent.fraKensaku.document.frmSearch.OrderHi" %>;
			}
	     else {
				<% csChkDate "parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>;
				<% csChkDate "parent.fraKensaku.document.frmSearch.OrderNen","parent.fraKensaku.document.frmSearch.OrderTuki","parent.fraKensaku.document.frmSearch.OrderHi" %>;
			  }

	if (parent.fraKensaku.document.frmSearch.rdoDate[2].checked==true){
		<% csDatecompare "parent.fraKensaku.document.frmSearch.OrderNen","parent.fraKensaku.document.frmSearch.OrderTuki","parent.fraKensaku.document.frmSearch.OrderHi","parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>
	}
		
	document.preview.setAttribute("disabled", true);
	document.preview.src="../images/preview_disable.gif";
	parent.fraKensaku.csSetCookie("DefDisp",afValueGet(parent.fraKensaku.document.frmSearch.rdoDisp));
	parent.fraKensaku.csSetCookie("DefDate",afValueGet(parent.fraKensaku.document.frmSearch.rdoDate));
	parent.fraKensaku.csSetCookie("DefDispJudge",afValueGet(parent.fraKensaku.document.frmSearch.rdoDispJudge));
	parent.fraKensaku.frmSearch.submit();
	return true;
}
//
function afValueGet(ctrlName)
{
	if (ctrlName[0].checked==true){
		return 0;}
	if (ctrlName[1].checked==true){
		return 1;}
	if (ctrlName[2].checked==true){
		return 2;}
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function preview1(){
	if (afIsEnabled(document.preview)) {
		document.preview.src="../images/preview_on.gif";
	}
}
function preview2(){
	if (afIsEnabled(document.preview)) {
		document.preview.src="../images/preview.gif";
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

function asOnClickPreview() {
	if (afIsEnabled(document.preview)) {
		ajDateChk();
	}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "店別仕分リスト" %>
	return true;
}
//-->
</script>
<%	'HTML文作成	

	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>

<body>
	<!--コマンドボタン-->
	<table width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center"><td>
	<table width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="preview1()" onMouseOut="preview2()">
			<img SRC="../images/preview.gif" name="preview" alt="プレビュー" onclick="asOnClickPreview()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>

