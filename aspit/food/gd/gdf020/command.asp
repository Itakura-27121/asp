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
'*  ファイル名	: title.asp
'*  版数			: 001
'*  機能概要		: タイトル表示
'*  備考			:
'*  更新履歴　　	: 2004/12/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　　	: 2005/11/29 Ver 002 実行ボタン制御バグ対応  by toho大森
'*                  : 2006/06/19 Rev 6.6.22 検索条件追加に対応 by 安倍
'*          　      : 2009/05/08 Rev 9.5.8 請求対象にメーカーを追加 by 鈴木
'*                  : 2011/05/24 Rev 11.5.24 WEB発行確定ﾎﾞﾀﾝの押下不可 バグ対応 by 高木
'*                  : Rev 25.3.6 V2A9-1206 請求書WEB確定通知メールについての対応(help-13259) by 川村
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1(){
	if (!imgKensaku.src.endsWith("kensakukaishi_disable.gif")){
		imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2(){
	if (!imgKensaku.src.endsWith("kensakukaishi_disable.gif")){
		imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afExecimg1(){
	if (!imgExec.src.endsWith("jikko_disable.gif")){
		imgExec.src="../images/jikko_on.gif";
	}
}
function afExecimg2(){
	if (!imgExec.src.endsWith("jikko_disable.gif")){
		imgExec.src="../images/jikko.gif";
	}
}
function afMenuimg1(){
	imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2(){
	imgMenu.src="../images/menu.gif";
}
function afTopimg1(){
	imgTop.src="../images/top_on.gif";
}
function afTopimg2(){
	imgTop.src="../images/top.gif";
}
function afKakuteiImg1(){
	if (!imgKakutei.src.endsWith("kakutei_disable.gif")){
		imgKakutei.src="../images/kakutei_on.gif";
	}
}
function afKakuteiImg2(){
	if (!imgKakutei.src.endsWith("kakutei_disable.gif")){
		imgKakutei.src="../images/kakutei.gif";
	}
}

function afWebImg1(){
	if (!imgWebkakutei.src.endsWith("webkakutei_disable.gif")){
		imgWebkakutei.src="../images/webkakutei_on.gif";
	}
}
function afWebImg2(){
	if (!imgWebkakutei.src.endsWith("webkakutei_disable.gif")){
		imgWebkakutei.src="../images/webkakutei.gif";
	}
}

function afDeleteImg1(){
	if (!imgDelete.src.endsWith("delete_disable.gif")){
		imgDelete.src="../images/delete_on.gif";
	}
}
function afDeleteImg2(){
	if (!imgDelete.src.endsWith("delete_disable.gif")){
		imgDelete.src="../images/delete.gif";
	}
}
function afKaijyoImg1(){
	imgKaijyo.src="../images/kaijyo_on.gif";
}
function afKaijyoImg2(){
	imgKaijyo.src="../images/kaijyo.gif";
}

//表示件数セット
function asSetCookie(jKensu)
{		
	csSetCookie("DefaultKensu",jKensu);
}

// プログラム終了確認
function askEnd(){
	<% csAskEnd "請求処理" %>
	return true;
}

// 処理終了・中止時処理(kakutei.aspから呼び出し)
function afCommandOK(){
	imgKensaku.parentNode.style.pointerEvents="auto";
	imgKensaku.src="../images/kensakukaishi.gif";
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="auto";
	imgKakutei.src="../images/kakutei.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";
}

// 【検索】押下処理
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
	// コード -- 大小チェック
	<% csNumcompare "parent.fraSearch.frmSearch.txtCdF","parent.fraSearch.frmSearch.txtCdT" %>
	//コマンドボタンを非活性にする
	imgKensaku.parentNode.style.pointerEvents="none";
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="none";
	imgKakutei.src = "../images/kakutei_disable.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";
	
	asSetCookie(parent.fraSearch.frmSearch.selHyoujiKensuList.value);
	parent.fraSearch.frmSearch.submit();
}

// 【実行】押下処理
function ajSubmit(){
	//コマンドボタンを非活性にする
	imgKensaku.parentNode.style.pointerEvents="none";
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="none";
	imgKakutei.src = "../images/kakutei_disable.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";

	parent.fraList.frmIchiran.hidPhase.value=2;
	parent.fraList.frmIchiran.submit();
}

// 【確定】押下処理
function ajKakutei(){
	if(!window.confirm("請求確定処理を行います")){
		return;
	}
	//コマンドボタンを非活性にする
	imgKensaku.parentNode.style.pointerEvents="none";
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="none";
	imgKakutei.src="../images/kakutei_disable.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";

	document.frmCommand.hidKakuteiPhase.value = 9;
	if (parent.fraSearch.frmSearch.rdoSeikyu[0].checked == true) {
		document.frmCommand.hidSeikyu.value = 3;
	} else if (parent.fraSearch.frmSearch.rdoSeikyu[1].checked == true) {
		document.frmCommand.hidSeikyu.value = 2;
	} else {
		document.frmCommand.hidSeikyu.value = 6;
	}
	document.frmCommand.hidYear.value = parent.fraSearch.frmSearch.selYear.value;
	document.frmCommand.hidMonth.value = parent.fraSearch.frmSearch.selMonth.value;
	document.frmCommand.submit();
}
// 【WEB発行確定】押下処理
function ajWEBKakutei(){
	if(!window.confirm("選択された請求書をWEB発行確定します。よろしいですか？")){
		return;
	}
	//コマンドボタンを非活性にする
	imgKensaku.parentNode.style.pointerEvents="none";
	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="none";
	imgKakutei.src = "../images/kakutei_disable.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";

	parent.fraList.frmIchiran.hidPhase.value=7;
	parent.fraList.frmIchiran.submit();
}
// 【削除】押下処理
function ajDelete(){
	if(!window.confirm("選択された請求書を削除します。よろしいですか？")){
		return;
	}
	//コマンドボタンを非活性にする
	imgKensaku.parentNode.style.pointerEvents="none";
	imgKensaku.src="../images/kensakukaishi_disable.gif";
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";
	imgKakutei.parentNode.style.pointerEvents="none";
	imgKakutei.src = "../images/kakutei_disable.gif";
	imgWebkakutei.parentNode.style.pointerEvents="none";
	imgWebkakutei.src="../images/webkakutei_disable.gif";

	parent.fraList.frmIchiran.hidPhase.value=5;
	parent.fraList.frmIchiran.submit();
}

// 【強制解除】押下処理
function ajKaijyo(){
	if(!window.confirm("強制解除すると正しく処理できない場合があります。よろしいですか？")){
		return;
	}
	//コマンドボタンを非活性にする
	imgExec.parentNode.style.pointerEvents="none";
	imgExec.src="../images/jikko_disable.gif";
	imgDelete.parentNode.style.pointerEvents="none";
	imgDelete.src="../images/delete_disable.gif";

	document.frmCommand.hidKakuteiPhase.value = 4;
	document.frmCommand.submit();
}
//-->
</SCRIPT>

<%
	Call csSetCookie
%>

</HEAD>

<BODY>

	<TABLE border="0" cellspacing="0" cellpadding="0" height="100%">
	<TR height="100%">
		<TD nowrap width="100%">
			<TABLE width="100%" border="0" cellspacing="0" cellpadding="0">
			<!--検索ボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
						<IMG src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="ajSearch();" border="0" width="90" height="18"></A></TD>
			</TR>
		<%If CStr(Request("hidCommandPhase")) = "1" Then%>
			<%'検索実行後%>
			<!--実行ボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
						<IMG src="../images/jikko.gif" name="imgExec" alt="実行" onclick="ajSubmit();" border="0" width="90" height="18"></A></TD>
			</TR>
			<!-- 削除ボタン -->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afDeleteImg1()" onMouseOut="afDeleteImg2()">
						<IMG src="../images/delete.gif" name="imgDelete" alt="削除" onclick="ajDelete();" border="0" width="90" height="18"></A></TD>
			</TR>
			<!-- WEB発行 -->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afWebImg1()" onMouseOut="afWebImg2()">
						<IMG src="../images/webkakutei.gif" name="imgWebkakutei" alt="WEB発行確定" onclick="ajWEBKakutei();" border="0" width="90" height="18"></A></TD>
			</TR>

		<%Else%>
			<%'検索実行前%>
			<!--実行ボタン(使用不可)-->
			<TR>
				<TD nowrap align="center">
					<IMG src="../images/jikko_disable.gif" name="imgExec" alt="実行不可" width="90" height="18"></TD>
			</TR>
			<!-- 削除不可ボタン -->
			<TR>
				<TD nowrap align="center"> 
					<IMG src="../images/delete_disable.gif" name="imgDelete" alt="削除不可" border="0" width="90" height="18"></TD>
			</TR>
			<!-- WEB発行ボタン -->
			<TR>
				<TD nowrap align="center"> 
					<IMG src="../images/webkakutei_disable.gif" name="imgWebkakutei" alt="WEB発行不可" border="0" width="90" height="18"></TD>
			</TR>
		<%End If%>
			<!-- 処理中強制解除 -->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afKaijyoImg1()" onMouseOut="afKaijyoImg2()">
						<IMG src="../images/kaijyo.gif" name="imgKaijyo" alt="処理中強制解除" onclick="ajKaijyo();" border="0" width="90" height="18"></A></TD>
			</TR>
			<!-- 請求確定処理ボタン -->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afKakuteiImg1()" onMouseOut="afKakuteiImg2()">
						<IMG src="../images/kakutei.gif" name="imgKakutei" alt="請求確定処理" onclick="ajKakutei();" border="0" width="90" height="18"></A></TD>
			</TR>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
						<IMG src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" width="90" height="18"></A></TD>
			</TR>
			<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
						<IMG src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" width="90" height="18"></A></TD>
			</TR>
			</TABLE>
		</TD>
	</TR>
	</TABLE>
	<%'フォーム：メニュー画面に戻る%>
	<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</FORM>
	<%'フォーム：ログインID入力画面に戻る%>
	<FORM action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</FORM>
	<%'フォーム：明細フレームへの値渡し%>
	<FORM action="kakutei.asp" method="post" name="frmCommand" target="fraList">
		<INPUT type="hidden" name="hidKakuteiPhase">
		<INPUT type="hidden" name="hidSeikyu">
		<INPUT type="hidden" name="hidYear">
		<INPUT type="hidden" name="hidMonth">
	</FORM>
	
</BODY>
</HTML>

<%
Sub asDisplayDialog(xMsg)
	Msgbox xMsg
End Sub
%>

