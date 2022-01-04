<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2003/07/25 Ver 001 版数を001とする  by 藤田
'*  　　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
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
function imgUpLoad1()
{
document.imgUpLoad.src="../images/upload_on.gif";
}
function imgUpLoad2()
{
document.imgUpLoad.src="../images/upload.gif";
}
function imgDL1()
{
document.imgDL.src="../images/file_on.gif";
}
function imgDL2()
{
document.imgDL.src="../images/file.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "勤怠予定アップロード" %>
	return true;
}
function asOnClickDL()
{
    //ダウンロードボタン押下時
    if (afIsEnabled(document.imgDL)) {
        imgDL.setAttribute("disabled", true);
        imgDL.src="../images/file_disable.gif";
        frmDL.submit();
    }
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--アップロードボタン(使用可)-->
			<!--<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			--><!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<!--ダウンロードボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDL1()" onMouseOut="imgDL2()">
				<img SRC="../images/file.gif" name="imgDL" alt="ﾌｧｲﾙﾚｲｱｳﾄﾀﾞｳﾝﾛｰﾄﾞ" onclick="asOnClickDL();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ﾀﾞｳﾝﾛｰﾄﾞ-->
		<form action="list.asp?hidDL=1" method="POST" name="frmDL" target="fraList"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
