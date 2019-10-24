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
	if (imgGraph.disabled == false){document.imgGraph.src="../images/graph_on.gif";}
}
function afGraphimg2()
{
	if (imgGraph.disabled == false){document.imgGraph.src="../images/graph.gif";}
}
function afPreviewimg1()
{
	if (imgPreview.disabled == false){document.imgPreview.src="../images/preview_on.gif";}
}
function afPreviewimg2()
{
	if (imgPreview.disabled == false){document.imgPreview.src="../images/preview.gif";}
}
function imgtojiru1()
{
	document.imgtojiru.src="../images/tojiru_on.gif";
}
function imgtojiru2()
{
	document.imgtojiru.src="../images/tojiru.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "予算実績表（日別）" %>
	return true;
}

function afPreview(apEditFlg)
{
	if (parent.fraKensaku.asCheckSearch() == false) {
		return;
	}
	
	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	imgGraph.disabled=true;
	imgGraph.src="../images/graph_disable.gif";

	parent.fraKensaku.frmKensaku.action='../gar180/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&hidEditFlg=' + apEditFlg;
	parent.fraKensaku.frmKensaku.submit();
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

-->
</script>
<% 
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body onload"parent.asjAutoLoad();">
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
 		<!--グラフボタン(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="command_input.asp#" target="_self" onMouseOver="afGraphimg1()" onMouseOut="afGraphimg2()">
					<img src="../images/graph.gif" name="imgGraph" alt="グラフ" 
						onclick="if(parent.fraKensaku.afTenpoChk()){afPreview(1);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<!--プレビューボタン(使用可)-->		
 		<tr>
			<td nowrap align="center">
				<a href="command_input.asp#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="afPreview(2);" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<!--閉じるボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center"><a href="command_input.asp#" target="_self" onMouseOver="imgtojiru1();" onMouseOut="imgtojiru2()">
				<img SRC="../images/tojiru.gif" name="imgtojiru" alt="前画面へ戻る"
					onclick="{asWindowClose();}"
					border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>

</body>
</html>
