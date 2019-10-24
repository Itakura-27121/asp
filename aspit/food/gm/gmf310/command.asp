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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*  　　　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'*                : 2010/01/22 Rev 9.11.30 検索条件(対象期間)追加 by 池松
'*          　  　: 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

function afKensakuimg1(){
	imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2(){
	imgKensaku.src="../images/kensakukaishi.gif";
}
function imgDownLoad1(){
	if (imgDownLoad.disabled==false){
		imgDownLoad.src="../images/download_on.gif";}
}
function imgDownLoad2(){
	if (imgDownLoad.disabled==false){
		imgDownLoad.src="../images/download.gif";}
}
function imgUpLoad1(){
	imgUpLoad.src="../images/upload_on.gif";
}
function imgUpLoad2(){
	imgUpLoad.src="../images/upload.gif";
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

function askEnd()
{
	<% csAskEnd "レシピマスタ" %>
	return true;
}
function afErrChk()
{
/*
	if (parent.fraList.document.frmSearch.selMenyKBNList.value=="0"){
		if (parent.fraList.document.frmSearch.selGyotaiList.value==""){
			alert ("業態名を選択してください")
			parent.fraList.document.frmSearch.selGyotaiList.focus();
			return false;
		}	
		if (parent.fraList.document.frmSearch.selMenuBumonList.value==""){
			alert ("メニュー部門名を選択してください");
			parent.fraList.document.frmSearch.selMenuBumonList.focus();
			return false;
		}	
	}
*/
var xMenuKbn;
var xLength;

	//表示商品区分
	if(parent.fraList.document.frmSearch.radMenuKbn[0].checked==true){
		xMenuKbn = 0; //ﾒﾆｭｰ
	}else{
		xMenuKbn = 1; //半製品
	}
	
	//全角から半角へ変更(コードFrom)
	if(parent.fraList.document.frmSearch.txtFrom.value != ""){
		<% csToHankaku "parent.fraList.document.frmSearch.txtFrom" %>
		<% csChkMenuCd "parent.fraList.document.frmSearch.txtFrom","コード検索(From)" %>
	
		//桁数チェック(コードFrom)
		xLength = parent.fraList.document.frmSearch.txtFrom.value.length;
		if(xMenuKbn==0){
			if(xLength > 14){
				alert("14桁以上の入力はできません");
				parent.fraList.document.frmSearch.txtFrom.focus();
				return false;
			}
		}else{
			if(xLength > 13){
				alert("13桁以上の入力はできません");
				parent.fraList.document.frmSearch.txtFrom.focus();
				return false;
			}
		}
	}

	//全角から半角へ変更(コードTo)
	if(parent.fraList.document.frmSearch.txtTo.value != ""){
		<% csToHankaku "parent.fraList.document.frmSearch.txtTo" %>
		<% csChkMenuCd "parent.fraList.document.frmSearch.txtTo","コード検索(To)" %>

		//桁数チェック(コードTo)
		xLength = parent.fraList.document.frmSearch.txtTo.value.length;
		if(xMenuKbn==0){
			if(xLength > 14){
				alert("14桁以上の入力はできません");
				parent.fraList.document.frmSearch.txtTo.focus();
				return false;
			}
		}else{
			if(xLength > 13){
				alert("13桁以上の入力はできません");
				parent.fraList.document.frmSearch.txtTo.focus();
				return false;
			}
		}
	}
	
// ---- add-sta (Rev 9.11.30) by y.ikematsu ----
	// 基準日 -- 妥当性チェック
	if (csFuncChkDate(parent.fraList.document.frmSearch.selDateY, parent.fraList.document.frmSearch.selDateM, parent.fraList.document.frmSearch.selDateD) == false) {
		parent.fraList.document.frmSearch.selDateY.focus();
		return false;
	}
// ---- add-end (Rev 9.11.30) by y.ikematsu ----

	parent.fraList.asSetCookie();
	return true;
	
}

<% Call csFuncChkDate%>

//-->
</script>

<body>

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=100%>
	<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18"
			 onclick="if(afErrChk()){parent.fraList.document.frmSearch.submit();}"></a></td></tr>
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
			<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" border="0" WIDTH="90" HEIGHT="18"
			     onclick="parent.fraMeisai.frmAction.DownLoadFlg.value=1;parent.fraMeisai.frmAction.submit();" disabled></a></td></tr>
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
			<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" border="0" WIDTH="90" HEIGHT="18" onclick="if(askEnd()){frmMenu.submit();}" ></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>

		<!--ｱｯﾌﾟﾛｰﾄﾞ-->
		<form action="meisai.asp?DownLoadFlg=2" method="POST" name="frmUpLoad" target="fraMeisai"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>

	</TD></TR>
	</TABLE>

</body>
</html>
