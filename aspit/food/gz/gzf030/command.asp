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
'*  機能概要　　　: ｺﾏﾝﾄﾞ部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.imgKensakuimg.src="../images/kensaku.gif";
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
	<% csAskEnd "DL用ローカルPG配置" %>
	return true;
}

//検索ボタン押下時設定
function asKensaku()
{
	//hed.aspのチェック処理をコール
	if(parent.fraHed.ChkSearch()==true)
	{
		//チェック処理OKの場合、当該formオブジェクトに値設定し、body.aspへフォワード
		frmKensaku.hidPhase.value = 0;
		frmKensaku.txtFrom.value = parent.fraHed.document.frmSearch.txtFrom.value;
		frmKensaku.txtTo.value = parent.fraHed.document.frmSearch.txtTo.value;
		frmKensaku.txtKana.value = parent.fraHed.document.frmSearch.txtKana.value;
		frmKensaku.selFilCD.value = parent.fraHed.document.frmSearch.selFilCD.options[parent.fraHed.document.frmSearch.selFilCD.selectedIndex].value;
		frmKensaku.submit();
	}
}
-->
</script>
</head>
<body>
	<table height=100% align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensaku.gif" name="imgKensakuimg" alt="検索" onclick="asKensaku()" border="0" width="90" height="18"></a>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<BR><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<BR><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>

	<!--検索-->
	<form action="body.asp" method="POST" name="frmKensaku" target="fraBody" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="txtFrom">
		<input type="hidden" name="txtTo">
		<input type="hidden" name="txtKana">
		<input type="hidden" name="selFilCD"">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
