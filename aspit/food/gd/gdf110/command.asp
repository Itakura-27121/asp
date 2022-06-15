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
'*  ファイル名	: command.asp
'*  機能概要	: コマンド画面表示
'*  備考		:
'*  更新履歴　　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'*              : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//検索ボタン押下時


//ダウンロードボタン押下時
function ajDounload(){
    
    if (afIsEnabled(document.imgDounload)) {
        imgDounload.setAttribute("disabled", true);
        imgDounload.src="../images/download_disable.gif"
        parent.fraSearch.frmSearch.submit();
    }

}

//プログラム終了確認
function askEnd(){	
	<% csAskEnd "担当者別売上" %>
	return true;
}
//表示件数セット
function asSetCookie(jKensu){		
	csSetCookie("DefaultKensu",jKensu);
}
//コマンドボタン動作処理
function imgDounload1()
{
    if (afIsEnabled(document.imgDounload)) {
        document.imgDounload.src="../images/download_on.gif";
    }
}
function imgDounload2()
{
    if (afIsEnabled(document.imgDounload)) {
        document.imgDounload.src="../images/download.gif";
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

function afCommandOK(){
	imgDounload.disabled=false;
	imgDounload.src="../images/download.gif"
}
//-->
</script>

<%
call csSetCookie
%>

</head>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr height="100%">
		<td NOWRAP width="100%">
		<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--ダウンロードボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self"
               onMouseOver="imgDounload1()" onMouseOut="imgDounload2()">
			<img SRC="../images/download.gif" name="imgDounload" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="ajDounload();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>

		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
		</td></tr>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</table>
	<form action="kakutei.asp" method="post" name="frmCommand" target="fraList">
		<input type="hidden" name="hidKakuteiPhase">
		<input type="hidden" name="hidCommandPhase" value="1">
		<input type="hidden" name="hidYear">
		<input type="hidden" name="hidMonth">
		<input type="hidden" name="hidWkTime" value="<%=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")%>>
		
	</form>
</body>
</html>


