<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/07/11 Ver 1.0.0 版数を001とする  by 志藤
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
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
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "在庫基本マスタ" %>
	return true;
}
//データ更新開始
function KoushinKaishi()
{
    if (afIsEnabled(document.imgKoushin)==false) { return; }

	if(parent.fraMeisai.document.frmKoushin.hidChangeFlg.value==1 && parent.fraMeisai.document.frmKoushin.hidPhase.value==1){
		alert("[棚卸使用単位]・[分類別棚卸区分]の変更により、実績データの整合性がとれなくなる場合があります。");
	}
	
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn1.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn1.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn1.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn2.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn2.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn2.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn3.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn3.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn3.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn4.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn4.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn4.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn5.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn5.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn5.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn6.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn6.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn6.value='0';
	}
	if(parent.fraMeisai.document.frmKoushin.chkYobiTanaKbn7.checked==true){
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn7.value='1';
	}else{
		parent.fraMeisai.document.frmKoushin.hidYobiTanaKbn7.value='0';
	}

	imgKoushin.setAttribute("disabled", true);
	imgKoushin.src="../images/koushin_disable.gif";

	parent.fraMeisai.document.frmKoushin.submit();
}
//-->
</script>
</head>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<%if Request("hidCommandPhase") = "1" then%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" 
		 border="0" WIDTH="90" HEIGHT="18"></td>
		</tr>
	<%else%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" 
		onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<%end if%>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
	<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
	onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
	<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
	<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
	onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</table>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</body>
</html>
