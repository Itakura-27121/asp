<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'*                : 2007/07/03 Ver 7.3.3  検索中｢更新｣｢検索｣ボタンdisable制御追加 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{	
	if (document.kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";}
}
function afKensakuimg2()
{
	if (document.kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";}
}
function afkoushinimg1()
{
	if (document.koushinimg.disabled==false){
		document.koushinimg.src="../images/koushin_on.gif";}
}
function afkoushinimg2()
{
	if (document.koushinimg.disabled==false){
		document.koushinimg.src="../images/koushin.gif";}
}
function afkoushinimg3()
{
document.koushinimg.src="../images/koushin_disable.gif";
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "食材在庫情報マスタ" %>
	return true;
}

//処理実行後のコマンド画面の変更処理(更新ボタン使用可能パターン)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//処理実行後のコマンド画面の変更処理(更新ボタン使用付加パターン)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}
//処理中はボタンを非活性にする
function asjBtndisable() {
	document.kensakuimg.src="../images/kensakukaishi_disable.gif";
	document.koushinimg.src="../images/koushin_disable.gif";
	document.kensakuimg.disabled=true;
	document.koushinimg.disabled=true;
}

//検索ボタンクリック時処理
function asjKensakuClk(){
	asjBtndisable();
	parent.fraKensaku.frmKensaku.submit();
	parent.fraKensaku.asSetDispCnt(parent.fraKensaku.frmKensaku.selKensu.value);
	frmCopySub.submit();
}
//更新ボタンクリック時処理
function asjKoushinClk(){
	if (parent.fraMeisai.afNumChk()==true){
		if (parent.fraMeisai.afUpdateMsg()==true){
			asjBtndisable();
			parent.fraMeisai.frmMeisai.submit();
		}
	}
}
//-->
</script>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
		<!--検索ボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="asjKensakuClk();" 
				 border="0" WIDTH="90" HEIGHT="18"></a></td></tr>	 
		<tr>	
		<%	select case request("hidCommandPhase")
			case 1%>  
			<!--更新ボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afkoushinimg1()" onMouseOut="afkoushinimg2()">
				<img SRC="../images/koushin.gif" name="koushinimg" alt="更新" 
				onclick="asjKoushinClk();" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<%	case else%>
			<!--更新ボタン(使用不可)-->
			<td NOWRAP align="center">
				<img SRC="../images/koushin_disable.gif" alt="更新不可"  name="koushinimg" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<%	end select%>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:if (afAskEnd()){parent.fraCommand.frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:if (afAskEnd()){parent.fraCommand.frmLogin.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
	</td></tr>
</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	<form action="copy.asp?hidPhase=0" method="POST" name="frmCopySub" target="fraCopy" onsubmit="return false">
	</form>
</body>
</html>