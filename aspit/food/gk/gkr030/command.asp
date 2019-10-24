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
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/03/02 Ver 001 ?A???d001?A?・?e  by ?c??
'*				 : 2006/06/29 rev 6.6.29 自社仕入先CD出力対応　by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	
//対象日チェック(検索ボタン押下時)
function afTaisyoChk()
{
	//対象日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Taisyo_Year", _
			     "parent.fraList.document.frmSearch.Taisyo_Month", _
			     "parent.fraList.document.frmSearch.Taisyo_Day" %>
	return true;
}
//コマンドボタン動作処理
function afPreviewimg1()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview_on.gif";}
}
function afPreviewimg2()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview.gif";}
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
	//プログラム終了確認
	<% csAskEnd "買掛金残高一覧" %>
	return true;
}

function afPreview()
{
	if(afTaisyoChk()){
		imgPreview.disabled=true;
		imgPreview.src="../images/preview_disable.gif";
		parent.fraList.frmSearch.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		parent.fraList.frmSearch.submit();		
		parent.fraList.asSetCookie();
	}
}
//-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
</head>

<body>

	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレピュー" onclick="afPreview()" border="0" width="90" height="18"></a></td></tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td></tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a></td></tr>
		</table>


		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</td></tr>
	</table>

</body>
</html>