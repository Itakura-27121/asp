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
'*  版数		: 001
'*  機能概要	: コマンド画面表示
'*  備考		:
'*  更新履歴　　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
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

//検索ボタン押下時


//実行ボタン押下時
function ajDounload(){
	imgDounload.disabled=true;
	imgDounload.src="../images/download_disable.gif"
	parent.fraSearch.frmSearch.submit();
	
	//alert("ｺｰﾄﾞには数値を入力してください");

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
function asjMouseEvent(vImg,vNm){
	if (vImg.disabled==false){
		vImg.src="../images/" + vNm + ".gif"
	}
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
<%	'HTML文作成

	select case Request("hidCommandPhase")
	Case "8"
	'検索後表示
%>

			<!--実行ボタン(使用不可)-->
			<!--検索ボタン(使用不可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgDounload,'download_disable')" onMouseOut="asjMouseEvent(imgDounload,'download_disable')">
				<img SRC="../images/download_disable.gif" name="imgDounload" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="ajDounload();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>


<%
	case else
%>
			<!--実行ボタン(使用可)-->
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgDounload,'download_on')" onMouseOut="asjMouseEvent(imgDounload,'download')">
				<img SRC="../images/download.gif" name="imgDounload" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="ajDounload();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
<%
	end select
%>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgMenu,'menu_on')" onMouseOut="asjMouseEvent(imgMenu,'menu')">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgTop,'top_on')" onMouseOut="asjMouseEvent(imgTop,'top')">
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


