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
'*  更新履歴　　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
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
function ajSearch(){
	if(Number(parent.fraSearch.frmSearch.txtCdF.value) != parent.fraSearch.frmSearch.txtCdF.value){
		alert("ｺｰﾄﾞには数値を入力してください");
		parent.fraSearch.frmSearch.txtCdF.focus();
		return false;
	}
	if(Number(parent.fraSearch.frmSearch.txtCdT.value) != parent.fraSearch.frmSearch.txtCdT.value){
		alert("ｺｰﾄﾞには数値を入力してください");
		parent.fraSearch.frmSearch.txtCdT.focus();
		return false;
	}

	<% csNumcompare "parent.fraSearch.frmSearch.txtCdF","parent.fraSearch.frmSearch.txtCdT" %>
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.disabled=true;
	imgExec.src="../images/jikko_disable.gif"
	imgDelete.disabled = true;
	imgDelete.src="../images/delete_disable.gif"
	imgKakutei.disabled = true;
	imgKakutei.src = "../images/kakutei_disable.gif"
	asSetCookie(parent.fraSearch.frmSearch.selHyoujiKensuList.value);
	parent.fraSearch.frmSearch.submit();
}
//実行ボタン押下時
function ajSubmit(){
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.disabled=true;
	imgExec.src="../images/jikko_disable.gif"
	imgDelete.disabled = true;
	imgDelete.src="../images/delete_disable.gif"
	imgKakutei.disabled = true;
	imgKakutei.src = "../images/kakutei_disable.gif"
	parent.fraList.frmIchiran.hidPhase.value=2;
	parent.fraList.frmIchiran.submit();
}
//確定ボタン押下時
function ajKakutei(){
	var		xSeikyu;
	var		xYear;
	var		xMonth;

	if(window.confirm("支払確定処理を行います。よろしいですか？")){
		imgKensaku.disabled=true;
		imgKensaku.src="../images/kensakukaishi_disable.gif"
		imgExec.disabled=true;
		imgExec.src="../images/jikko_disable.gif"
		imgDelete.disabled = true;
		imgDelete.src="../images/delete_disable.gif"
		imgKakutei.disabled=true;
		imgKakutei.src="../images/kakutei_disable.gif";

		document.frmCommand.hidKakuteiPhase.value = 9;
		document.frmCommand.hidYear.value = parent.fraSearch.frmSearch.selYear.value;
		document.frmCommand.hidMonth.value = parent.fraSearch.frmSearch.selMonth.value;
		document.frmCommand.submit();

		imgKensaku.disabled=false;
		imgKensaku.src="../images/kensakukaishi.gif"
		imgExec.disabled=true;
		imgExec.src="../images/jikko_disable.gif"
		imgDelete.disabled = true;
		imgDelete.src="../images/delete_disable.gif"
		imgKakutei.disabled=false;
		imgKakutei.src="../images/kakutei.gif";
	}
}
//削除ボタン押下時
function ajDelete(){
	imgKensaku.disabled=true;
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.disabled=true;
	imgExec.src="../images/jikko_disable.gif"
	imgDelete.disabled = true;
	imgDelete.src="../images/delete_disable.gif"
	imgKakutei.disabled = true;
	imgKakutei.src = "../images/kakutei_disable.gif"

	if(window.confirm("選択された支払書を削除します。よろしいですか？")){
		parent.fraList.frmIchiran.hidPhase.value=5;
		parent.fraList.frmIchiran.submit();
	}

	imgKensaku.disabled=false;
	imgKensaku.src="../images/kensakukaishi.gif"
	imgExec.disabled=false;
	imgExec.src="../images/jikko.gif"
	imgDelete.disabled = false;
	imgDelete.src="../images/delete.gif"
	imgKakutei.disabled = false;
	imgKakutei.src = "../images/kakutei.gif"
}
//強制解除ボタン押下時
function ajKaijyo(){
	if(window.confirm("強制解除すると正しく処理できない可能性があります。よろしいですか？")){
		document.frmCommand.hidKakuteiPhase.value = 4;
		document.frmCommand.submit();

		imgExec.disabled=true;
		imgExec.src="../images/jikko_disable.gif"
		imgDelete.disabled = true;
		imgDelete.src="../images/delete_disable.gif"
	}
}
//プログラム終了確認
function askEnd(){	
	<% csAskEnd "支払集計処理" %>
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
	imgKensaku.disabled=false;
	imgKensaku.src="../images/kensakukaishi.gif"
	imgExec.disabled=true;
	imgExec.src="../images/jikko_disable.gif"
	imgDelete.disabled = true;
	imgDelete.src="../images/delete_disable.gif"
	imgKakutei.disabled=false;
	imgKakutei.src="../images/kakutei.gif";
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
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgKensaku,'kensakukaishi_on')" onMouseOut="asjMouseEvent(imgKensaku,'kensakukaishi')">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="ajSearch();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<tr>
<%	'HTML文作成
	select case Request("hidCommandPhase")
	Case "1"
	'検索後表示
%>
			<!--実行ボタン(使用可)-->
			<td NOWRAP ALIGN="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgExec,'jikko_on')" onMouseOut="asjMouseEvent(imgExec,'jikko')">
				<img SRC="../images/jikko.gif" name="imgExec" alt="実行" onclick="ajSubmit();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<!-- 削除ボタン -->
		<tr>
			<td nowrap align="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgDelete,'delete_on')" onMouseOut="asjMouseEvent(imgDelete,'delete')">
				<img SRC="../images/delete.gif" name="imgDelete" alt="削除" onclick="ajDelete();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
	case else
%>
			<!--実行ボタン(使用不可)-->
			<td NOWRAP ALIGN="center">
			<img SRC="../images/jikko_disable.gif" name="imgExec" alt="実行不可" WIDTH="90" HEIGHT="18"></td></tr>
		<!-- 削除ボタン -->
		<tr>
			<td nowrap align="center"> 
				<img SRC="../images/delete_disable.gif" name="imgDelete" alt="削除不可" border="0" WIDTH="90" HEIGHT="18"></td></tr>
<%
	end select
%>
		<!-- 処理中強制解除 -->
		<tr>
			<td nowrap align="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgKaijyo,'kaijyo_on')" onMouseOut="asjMouseEvent(imgKaijyo,'kaijyo')">
				<img SRC="../images/kaijyo.gif" name="imgKaijyo" alt="処理中強制解除" onclick="ajKaijyo();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!-- 確定処理ボタン -->
		<tr>
			<td nowrap align="center">
			<a href="javascript:void(0)" target="_self" 
			   onMouseOver="asjMouseEvent(imgKakutei,'kakutei_on')" onMouseOut="asjMouseEvent(imgKakutei,'kakutei')">
			<img SRC="../images/kakutei.gif" name="imgKakutei" alt="支払確定処理" onclick="ajKakutei();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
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
		<input type="hidden" name="hidYear">
		<input type="hidden" name="hidMonth">
	</form>
</body>
</html>


