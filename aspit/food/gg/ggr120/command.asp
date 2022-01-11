<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  　　　　		: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*  　　　　		: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afGraphimg1()
{
document.imgGraph.src="../images/graph_on.gif";
}
function afGraphimg2()
{
document.imgGraph.src="../images/graph.gif";
}
function afKensakuimg1()
{
    if (afIsEnabled(imgKensaku)){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(imgKensaku)){
		document.imgKensaku.src="../images/preview.gif";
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
	<% csAskEnd "売上出庫一覧" %>
	return true;
}
function afPreview()
{
    if (afIsEnabled(document.imgKensaku)) {
        if (parent.fraKensaku.afTaisyobiChk()) {
            imgKensaku.setAttribute("disabled", true);
            imgKensaku.src="../images/preview_disable.gif";
            parent.fraKensaku.frmKensaku.action='../ggr120/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
            //parent.fraKensaku.frmKensaku.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&hidEditFlg=' + apEditFlg;
            parent.fraKensaku.frmKensaku.submit();
        }
    }
}

-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示
	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" 
						onclick="afPreview();" 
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
