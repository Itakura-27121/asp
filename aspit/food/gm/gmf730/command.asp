<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/17 Ver 1.0.0 版数を001とする  by 志藤
'*				  : 2007/09/03 Rev 7.9.3 2重ｸﾘｯｸ防止追加  by 田村
'*				  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgKoushin1()
{
    if (afIsEnabled(document.imgKoushin)){
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function imgKoushin2()
{
    if (afIsEnabled(document.imgKoushin)){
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
function imgKensakuDisableF()
{
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}
function imgKensakuKoushinDisableT()
{
    parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
}
function imgKensakuKoushinDisableF()
{
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
}
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "顧客分析設定マスタ" %>
	return true;
}
//データ検索開始
function KensakuKaishi()
{
    if (afIsEnabled(document.imgKensaku)) {
        imgKensakuKoushinDisableT();
        parent.fraSearch.frmSearch.submit();
    }
}
//データ更新開始
function KoushinKaishi()
{
	if (parent.fraMeisai.ChkKoushin()){
		if (confirm("更新しますか？")==true){
			imgKensakuKoushinDisableT();
			parent.fraMeisai.document.frmKoushin.submit();
		}
	}
}
//-->
</script>
</head>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<tr>
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a>
		</td>
	</tr>
	<tr>
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" disabled
			onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a>
		</td>
	</tr>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr>
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
			onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a>
		</td>
	</tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr>
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
			onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a>
		</td>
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
