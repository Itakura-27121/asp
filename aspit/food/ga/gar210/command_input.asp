<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command_input.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by にしむら
'************************************************************************
%>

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
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function afGraphimg1()
{
document.imgGraph.src="../images/graph_on.gif";
}
function afGraphimg2()
{
document.imgGraph.src="../images/graph.gif";
}
function afPreviewimg1()
{
document.imgPreview.src="../images/preview_on.gif";
}
function afPreviewimg2()
{
document.imgPreview.src="../images/preview.gif";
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
	<% csAskEnd "予算実績表(月別)" %>
	return true;
}
function afPreview(apEditFlg)
{
	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgGraph.disabled=true;
	imgGraph.src="../images/graph_disable.gif";

	parent.fraKensaku.frmKensaku.action='../gar210/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&hidEditFlg=' + apEditFlg;
	parent.fraKensaku.frmKensaku.submit();
}
function asWindowClose()
{
    top.window.close();
}

-->
</script>
<% 
	call csSetCookie	'クッキー設定関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>
<body onload="afPreview(1);">
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示
%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">

 		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
						onclick="if(parent.fraKensaku.afTenpoChk()){afPreview(1);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
 		<tr>
			<!--グラフボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afGraphimg1()" onMouseOut="afGraphimg2()">
					<img src="../images/graph.gif" name="imgGraph" alt="グラフ" 
						onclick="if(parent.fraKensaku.afTenpoSelectChk()){afPreview(2);}" 
						border="0" width="90" height="18"></a></td>
		</tr>		
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="if(parent.fraKensaku.afTenpoSelectChk()){afPreview(3);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<tr>
			<!--閉じるボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="imgtojiru1();" onMouseOut="imgtojiru2()">
				<img SRC="../images/tojiru.gif" name="imgtojiru" alt="前画面へ戻る"
					onclick="{asWindowClose();}"
					border="0" WIDTH="90" HEIGHT="18"></a></td>
			</td>
		</tr>
	</table>
	<%
%>
	</td>
	</tr>
	</table>	

</body>
</html>
