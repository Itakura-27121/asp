<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : 画面表示
'*  備考        :
'*  更新履歴    : 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'*              : 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensaku1()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensaku2()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushin1()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/Koushin_on.gif";
	}
}
function afKoushin2()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/Koushin.gif";
	}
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "月別予算人件費入力" %>
	return true;
}


//検索押下時
function afjClkKensaku(){

	//部署入力ﾁｪｯｸ
	if (parent.fraKensaku.frmKensaku.selBusyo.selectedIndex == -1){
		alert("部署名が選択されていません")
		return false;
	}

	//2重クリック防止
	asjDisable();
	
	parent.fraKensaku.frmKensaku.submit();
}

//更新押下時
function afjClkKoushin(){
		
	if (confirm("更新してもよろしいですか？")){
		
		//2重クリック防止
		asjDisable();	
		
		//入力ﾁｪｯｸ　& 数値化
		parent.fraMeisai.asjChkKoushin();
	
		parent.fraMeisai.frmMeisai.submit();
	}
	
}

//2重クリック防止
function asjDisable(){

	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
	imgKoushin.src="../images/koushin_disable.gif"
	imgKoushin.setAttribute("disabled", true);
}

-->
</script>
</head>
<body>



<%	'HTML文作成

	%>
	<table ALIGN="center" valign="middle" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
		<!--検索ボタン-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="afKensaku1()" onMouseOut="afKensaku2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afjClkKensaku();" border="0" width="90px" height="18px"></a></td>
		</tr>
		
	<%if Request("hidPhase") = "1" then	%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="afKoushin1()" onMouseOut="afKoushin2()">
				<img src="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="afjClkKoushin();" border="0" width="90px" height="18px"></a></td>
		</tr>
	<%else%>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center">
			<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" border="0" width="90px" height="18px"></td>
		</tr>
	<%end if%>
	
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90px" HEIGHT="18px"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<% End If %>

	</table>


	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	

</body>
</html>
