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
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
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
    if (afIsEnabled(document.imgKensakuimg)){
        document.imgKensakuimg.src="../images/kensaku_on.gif";}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensakuimg)){
        document.imgKensakuimg.src="../images/kensaku.gif";}
}
function afShinkiimg1()
{
document.imgShinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.imgShinkiimg.src="../images/touroku.gif";
}
function afMenuimg1()
{
document.imgMenuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTopimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTopimg.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "発注分類マスタ" %>
	return true;
}


function asDataGet()
{
	parent.fraCommand.document.frmShinki.hidTenpoKbn.value = parent.fraList.document.frmMeisai.hidTenpoKbn.value;
	parent.fraCommand.document.frmShinki.hidTenpoCd.value = parent.fraList.document.frmMeisai.hidJTenpoCd.value;
	parent.fraCommand.document.frmShinki.hidJyokenKbn.value = parent.fraList.document.frmMeisai.hidJyokenKbn.value;
	parent.fraCommand.document.frmShinki.hidKigyoCd.value = parent.fraList.document.frmMeisai.hidKigyoCd.value;
}

function asKensaku()
{
    if (afIsEnabled(document.imgKensakuimg)) {
        imgKensakuimg.setAttribute("disabled", true);
        imgKensakuimg.src="../images/kensaku_disable.gif";
        frmKensaku.submit();
    }
}

-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" 
					onclick="asDataGet();frmShinki.submit();" border="0" width="90" height="18"></td></a>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" 
					onclick="asKensaku();" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" 
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>

	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="2">
		<input type="hidden" name="hidTenpoKbn">			   
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidJyokenKbn">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidHyojiKbn">
	</form>
	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
