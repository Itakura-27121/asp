<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/10/05 Ver 001 版数を001とする  by 大谷
'*              : 2006/03/01 Ver 002 システム改変  by toho大森
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetCookie()
{
	csSetCookie("DefaultKensu",parent.fraList.frmKensaku.selKensu.value);
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushin1()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function afKoushin2()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin.gif";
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

function afAskEnd()
{
	if (afIsEnabled(document.imgKoushin)){
		if (parent.fraMeisai.frmMeisai.hidWeekGokeiMoto.value!=parent.fraMeisai.frmMeisai.hidWeekGokei.value){
			if (confirm("更新されていないデータがありますがよろしいでしょうか？")==false){
				return false;
			}else{
				return true;
			}
		}else{
			//プログラム終了確認
			<% csAskEnd "経費実績入力" %>
			return true;
		}
	}else{
		//プログラム終了確認
		<% csAskEnd "経費実績入力" %>
		return true;
	}
}
function afSearch()
{

	parent.fraList.asSetDispCnt(parent.fraList.frmKensaku.selKensu.value);
	parent.fraList.afKensaku_Chk();
}


//-->
</script>

<%
	call csSetCookie
%>

</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン-->
				<td nowrap align="center">
					<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索"
					 onclick="afSearch();" border="0" width="90px" height="18px"></a></td>
			</tr>
			
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="afKoushin1()" onMouseOut="afKoushin2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" 
			onclick="if (parent.fraMeisai.ChkKoushin()){parent.fraMeisai.afUpdateMsg();}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
			</tr>
				
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></a></td>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></a></td>
			</tr>
		</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>