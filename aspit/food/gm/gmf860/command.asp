<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/04/02 Ver 001 版数を001とする  by 宮城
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
    if (afIsEnabled(document.imgKensakuimg)) {
        document.imgKensakuimg.src="../images/kensakukaishi_on.gif";
    }
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensakuimg)) {
        document.imgKensakuimg.src="../images/kensakukaishi.gif";
    }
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
function imgKoushin1()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin_on.gif";
    }
}
function imgKoushin2()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin.gif";
    }
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "発注分類選択マスタ" %>
	return true;
}
function afCheck()
{
	if (parent.fraList.frmKensaku.selGyosyaList.value==""){
		alert("仕入先を選択して下さい");
		return false;
	}	
	return true;
}
function afCheckMeisai()
{
	var xIdx=0;
	var xCnt=parent.fraMeisai.frmMeisai.hidCnt.value;
	var xFlg=0;
	
	if ((xCnt==1)==false){
	while (xIdx<xCnt){
		if (parent.fraMeisai.document.frmMeisai.elements['check' + xIdx].checked==true){xFlg=1;}		
		xIdx++;}
	}else{
		if (parent.fraMeisai.document.frmMeisai.check0.checked==true){xFlg=1;}	
	}
	xIdx=0;
	if ((xFlg==1)==true){
		if ((xCnt==1)==false){
			while (xIdx<xCnt){
				if (parent.fraMeisai.document.frmMeisai.rdoKiteichi[xIdx].checked==true){
					if (parent.fraMeisai.document.frmMeisai.elements['check' + xIdx].checked==false){
					alert("設定'有'の分類に規定値を設定して下さい");
					return false;
					}
				}
				xIdx++;
			}
		}
	}
		
	if (confirm("更新してもよろしいですか")==false){return false;}
	return true;
}
function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensakuimg)) {
        if (afCheck()) {
            imgKensakuimg.setAttribute("disabled", true);
            imgKensakuimg.src="../images/kensakukaishi_disable.gif";
            parent.fraList.frmKensaku.submit();
        }
    }
}
function asOnClickKoushin() {
    if (afIsEnabled(document.imgKoushin)) {
        if (afCheckMeisai()) {
            imgKoushin.setAttribute("disabled", true);
            imgKoushin.src="../images/koushin_disable.gif";
            parent.fraMeisai.frmMeisai.submit();
        }
    }
}
-->
</script>
</head>
<body>
	<table  height="100%" width="100%" align=center>
	<tr><td>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensakuimg" alt="検索" onclick="asOnClickKensaku();" border="0" width="90" height="18"></td></a></tr>
		<%select case Request("hidCommandPhase")
		Case "1" '検索結果表示後%>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" 
			onclick="asOnClickKoushin();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		<%case else '初期表示%>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		<%end select%>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="command.asp?hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="command.asp?hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></td></a></tr>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
		</form>
	</table>
	</td></tr></table>
</body>
</html>
