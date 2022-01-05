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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2009/02/18 Ver 001 版数を001とする  by Suzuki
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
//ﾌﾟﾚﾋﾞｭｰボタン
function previewimg1()
{
	if (afIsEnabled(document.imgPreview)) {
    	document.imgPreview.src = "../images/preview_on.gif";
    }
}
function previewimg2()
{
	if (afIsEnabled(document.imgPreview)) {
    	document.imgPreview.src = "../images/preview.gif";
	}
}
//ﾒﾆｭｰへ戻るボタン
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
//topへ戻るボタン
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}

//ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ押下時処理
function afFrmInfo(){
	imgPreview.setAttribute("disabled", true);
	imgPreview.src="../images/preview_disable.gif";
	
	//ｸｯｷｰ保存
	parent.fraKensaku.asjSetCookie();
	
	//帳票ﾌﾚｰﾑの表示
	parent.fraKensaku.document.frmKensaku.submit();
}

function asOnClickPreview() {
    if (afIsEnabled(document.imgPreview) && parent.fraKensaku.afChkData()) {
        afFrmInfo();
    }
}

//プログラム終了確認
function AskEnd()
{
	<% csAskEnd "ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ" %>
	return true;
}
-->
</script>
</head>
<%
	Call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie	'クッキー取得関数の呼び出し
%>
<body>
<table border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
<tr>
	<td>
		<table border="0" cellspacing="0" cellpadding="0" align="center">
		<tr>
			<!--ﾌﾟﾚﾋﾞｭｰボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="previewimg1()" onMouseOut="previewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="ﾌﾟﾚﾋﾞｭｰ" onclick="asOnClickPreview()" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
					<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(AskEnd()){menu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
					<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(AskEnd()){login.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
	</td>
</tr>
</table>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
</form>
</body>
</html>
