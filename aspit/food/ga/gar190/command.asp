<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by 中本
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

//コマンドボタン動作処理
function afGraphimg1()
{
	if (imgGraph.disabled==false){
		document.imgGraph.src="../images/graph_on.gif";
	}
}
function afGraphimg2()
{
	if (imgGraph.disabled==false){
		document.imgGraph.src="../images/graph.gif";
	}
}
function afPreviewimg1()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2()
{
	if (imgPreview.disabled==false){
		document.imgPreview.src="../images/preview.gif";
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
	<% csAskEnd "予算実績表（週別）" %>
	return true;
}
function afPreview(apEditFlg)
{

	<%if SESSION("PROCID") <> "GAR190" then%>
	if (parent.fraKensaku.frmKensaku.selTenpo[0].selected==true){
		if (parent.fraKensaku.frmKensaku.selTenpo.length<=1){
			alert("対象店舗が存在しません")
			return false;
		}
	}
	<%end if%>

	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	
	imgGraph.disabled=true;
	imgGraph.src="../images/graph_disable.gif";
	
	parent.fraKensaku.asjSetCookie();
	
	
	parent.fraKensaku.frmKensaku.action='../gar190/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&hidEditFlg=' + apEditFlg;
	parent.fraKensaku.frmKensaku.submit();
}

-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示
	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
 		<tr>
			<!--グラフボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afGraphimg1()" onMouseOut="afGraphimg2()">
					<img src="../images/graph.gif" name="imgGraph" alt="グラフ" 
						onclick="afPreview(1);" 
						border="0" width="90" height="18"></a></td></tr>		
 		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="afPreview(2);" 
						border="0" width="90" height="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						onclick="if(afAskEnd()){frmTop.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>
	<%
%>
	</td>
	</tr>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>	

</body>
</html>
