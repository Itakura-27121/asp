<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>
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
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
function imgTop2(){
	document.imgTop.src="../images/top.gif";}
function imgFukusya1(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya_on.gif";}
}
function imgFukusya2(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya.gif";}
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "物流センター取扱商品マスタ" %>
	return true;
}


function afFrmInfo(xFlg)
{

	//選択日付の妥当性チェック
	if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}

	//食材CD、名称ﾁｪｯｸ	
	if(parent.fraKensaku.afSyokuzaiChk()){}else{return false;}

	if (document.imgKoushin.disabled==false){
	
		//発注勧告数ﾁｪｯｸ	
		if(parent.fraMeisai.afNumChk()){}else{return false;}	
	
		//ﾒﾓﾁｪｯｸ	
		if(parent.fraMeisai.afChkMemo()){}else{return false;}	
	
		if (parent.fraMeisai.frmMeisai.hidUpFlg.value==1){
			if (confirm("更新後検索実行しますが、よろしいですか？")){
				parent.fraMeisai.frmMeisai.hidPhase.value=98;
				parent.fraMeisai.frmMeisai.submit();
				return;}
		}
	}

	parent.fraKensaku.afSetDefault();	
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/Koushin_disable.gif";
<% if Session("wk_ComType") = "3" then '企業本部ﾛｸﾞｲﾝ時 %>
	document.imgFukusya.disabled=true;
	document.imgFukusya.src="../images/fukusya_disable.gif";
<% end if%>
	
	parent.fraKensaku.document.frmKensaku.submit();

}

function ajChkCopy()
{
	parent.fraKensaku.frmCopy.submit();
}

//-->
</script>
</head>


<body>
	<table height="100%" width="100%">
	<tr>
		<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
<% SELECT CASE Session("wk_ComType") %>
<% CASE "2" '仕入先ﾛｸﾞｲﾝ時複写登録表示 %>
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

<% CASE "3" '企業本部ﾛｸﾞｲﾝ時複写登録表示%>
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--複写登録ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgFukusya1()" onMouseOut="imgFukusya2()">
			<img SRC="../images/fukusya.gif" name="imgFukusya" alt="複写登録" onclick="ajChkCopy();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<% END SELECT %>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="parent.fraMeisai.afUpdateMsg();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>

	</td></tr></table>	

</body>
</html>

