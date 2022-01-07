<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  　　　　　	　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script language=javascript>
<!--
//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "RFM分析照会" %>
	return true;
}
//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.kensakuimg)){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.kensakuimg)){
		document.kensakuimg.src="../images/kensakukaishi.gif";
	}
}
function afDMimg1()
{
document.DMimg.src="../images/DMhakkou_on.gif";
}
function afDMimg2()
{
document.DMimg.src="../images/DMhakkou.gif";
}
function afDMimg3()
{
document.DMimg.src="../images/DMhakkou_disable.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}

function afUpdData(){
	var xTxt = parent.fraMeisai.document.frmMeisai.hidRcdNumber.value;
	parent.fraMeisai.document.frmMeisai.hidPhase.value="3";
	parent.fraMeisai.document.frmMeisai.hidRcdNumber.value=eval(xTxt)-10;
	parent.fraMeisai.frmMeisai.submit();
	
	return true;
}

function asjClkSearch(){
    //2重クリック防止
    if (afIsEnabled(document.kensakuimg)) {
        kensakuimg.setAttribute("disabled", true);
        kensakuimg.src="../images/kensakukaishi_disable.gif";
        parent.fraKensaku.frmKensaku.submit()
    }
}


//-->
</script>

<body>


<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
		<!--検索ボタン-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="asjClkSearch();"
				 border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--<%if request("hidCommandPhase") = "1" then%>
		<tr>	
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afDMimg1()" onMouseOut="afDMimg2()">
				<img SRC="../images/DMhakkou.gif" name="DMimg" alt="DM発行" onclick="if (afUpdData()){}"
				 target="_parent" border="0" WIDTH="90" HEIGHT="18" ></a></td></tr>		
	<%else%>
		<tr>	
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="" onMouseOut="">
				<img SRC="../images/DMhakkou_disable.gif" name="DMimg" alt="DM発行" onclick=""
				 target="_parent" border="0" WIDTH="90" HEIGHT="18" ></a></td></tr>		
	<%end if%>-->
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmLogin.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
		
	</td></tr>
</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>
