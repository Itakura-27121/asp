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
'*  機能概要　　　: レシピマスタの第二コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/21 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2006/07/13 Ver 002 店舗レシピ、基本食材対応  by 山村
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
function afKousinimg1(){
	if (imgKousin.disabled==false){
		imgKousin.src="../images/koushin_on.gif";}
}
function afKousinimg2(){
	if (imgKousin.disabled==false){
		imgKousin.src="../images/koushin.gif";}
}
function afTojiruimg1(){
	imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2(){
	imgTojiru.src="../images/tojiru.gif";
}

function afUpdateMsg()
{
var xjKensu;
var xjIdx;
	
	xjKensu=parent.fraRecipeMeisai.frmKoushin.hidCount.value;

	if (xjKensu==1){
		if (parent.fraRecipeMeisai.frmKoushin.chkDel.checked==false){
			if (csFuncIsBlank(parent.fraRecipeMeisai.frmKoushin.txtSuryo,"使用数量")==false){return}
			parent.fraRecipeMeisai.frmKoushin.txtSuryo.value=cfChgStrToNum(parent.fraRecipeMeisai.frmKoushin.txtSuryo.value);
			if (csFuncIsNumeric2(parent.fraRecipeMeisai.frmKoushin.txtSuryo,6,3)==false){
				parent.fraRecipeMeisai.frmKoushin.txtSuryo.focus();
				return false;}
				if (parent.fraRecipeMeisai.frmKoushin.txtSuryo.value<=0){
					parent.fraRecipeMeisai.frmKoushin.txtSuryo.focus();
					alert("正の数を入力してください");
					return false;
				}
		}
	}else{
		for (xjIdx=0;xjIdx<xjKensu;xjIdx++){
			if (parent.fraRecipeMeisai.frmKoushin.chkDel[xjIdx].checked==false){
				if (csFuncIsBlank(parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx],"使用数量")==false){return}
				parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx].value=cfChgStrToNum(parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx].value);
				if (csFuncIsNumeric2(parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx],6,3)==false){
					parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx].focus();
					return false;
				}	
				if (parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx].value<=0){
					parent.fraRecipeMeisai.frmKoushin.txtSuryo[xjIdx].focus();
					alert("正の数を入力してください");
					return false;
				}
			}
		}
	}

	if (confirm("更新しますか？")==false){
		return false;
	}

	parent.fraRecipeMeisai.document.frmKoushin.hidPhase.value=1;
	parent.fraRecipeMeisai.document.frmKoushin.submit();
	return true;
}
<%	'フォーマット関数呼び出し
	call csFuncIsNumeric2
	call csFuncIsBlank
%>

-->
</script>

<%
	call cfChgStrToNum
%>
	
<body onload="frmRecipelst.submit();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr><td NOWRAP>
		<table width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td NOWRAP ALIGN="center">
			<a href="#" target="_self" onMouseOver="afKousinimg1();" onMouseOut="afKousinimg2();">
			<img SRC="../images/koushin_disable.gif" name="imgKousin" alt="更新" disabled onclick="if (afUpdateMsg()==false){return false;}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td NOWRAP ALIGN="center">
			<a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
			<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="frmTojiru.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
	</table>

	<!--閉じる-->
	<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_parent" onsubmit="return false"></form>
	<form action="recipeset.asp" method="post" name="frmRecipelst" target="fraRecipeMeisai">
		<input type="hidden" name="selGyotaiList" value=<%=Request("selGyotaiList")%>>
		<input type="hidden" name="selTenpoList" value=<%=Request("selTenpoList")%>>
		<input type="hidden" name="radMenuKbn" value=<%=Request("radMenuKbn")%>>
		<input type="hidden" name="radOldNewKbn" value=<%=Request("radOldNewKbn")%>>
		<input type="hidden" name="radRecipeKbn" value=<%=Request("radRecipeKbn")%>>
		<input type="hidden" name="hidYoyaku" value=<%=Request("hidYoyaku")%>>
		<input type="hidden" name="hidmenuCd" value="<%=Request("hidmenuCd")%>"></form>

</body>
</html>
