<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/10/02 Ver 001 ?A???d001?A?・?e  by ?E?μ?T?c
'*  ?@?@?@?@?@?@?@: 2004/02/05 Ver 002 ?{?^???n?d?N???b?N?h?~  by toho?a?X
'*                : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asDisplayMsg追加 by 飯塚
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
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
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理
function afPreview1()
{
	<% 'ins-sta Rev 5.4.4 by nishimura ２重クリック防止 %>
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";
	}
	<% 
	'document.imgKensaku.src="../images/preview_on.gif";
	'ins-end Rev 5.4.4
	%>

}
function afPreview2()
{
	<% 'ins-sta Rev 5.3.25 by nishimura ２重クリック防止 %>
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";
	}
	<% 
	'document.imgKensaku.src="../images/preview.gif";
	'ins-end Rev 5.3.25 
	%>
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
	<% csAskEnd "勤怠集計表(部署)" %>
	return true;
}

function afPreview()
{
	//ボタン制御
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/preview_disable.gif";
	parent.fraKensaku.frmKensaku.action='../gbr100/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}
-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>

</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr><td nowrap align="center">
			<a href="command.asp#" target="_self" onMouseOver="afPreview1()" onMouseOut="afPreview2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="if(parent.fraKensaku.afNengetuChk()){afPreview();}" border="0" width="90" height="18"></a></td>
		</tr>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<% End If %>
	</table>

	</td>
	</tr>
	
</table>	


<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
<% End If %>

</body>
</html>
