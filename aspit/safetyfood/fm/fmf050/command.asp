<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ?t?@?C????      : command.asp
'*  ?A??            : 001
'*  ?@?\?T?v        : ?R?}???h?a?E?d?\?|
'*  ?o?l            :
'*  ?X?V???d        : 2008/12/01 Rev 8.12.01 ?V?K?o?^ by ?R?o
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品データ紹介</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afMenuimg1() {
    document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2() {
    document.menuimg.src="../images/menu.gif";
}
function afAskEnd() {
	//プログラム終了確認
	<% csAskEnd "商品データ照会" %>
	return true;
}
//-->
</script>
</head>
<body>
	<table class="tblCommand" align="center" height="100%">	
		<tr>
			<!--ﾒﾆｭｰに戻るボタン-->
			<td NOWRAP valign="middle"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<!--ﾒﾆｭｰ画面に戻る-->
    <% if request("hidKbn") = "" then %>
	    <form action="../../../food/menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
    <% else %>
	    <form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
    <% end if %>
	</form>
	</table>
</body>
</html>

