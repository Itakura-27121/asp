<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var SubWin_Input_Syonin;
var TankaWin;
var subWin;
var SubWin_Input;
var SubWin_Input_Tiku;
//ウインドウを開く・データセット
function asOpenWin_Syonin(apstrKigyoCd,apstrSyokuzaiCd,apstrShiiresakiCd,apstrGyousyaSokuzaiCd,apstrMoji5,apstrMoji6)
{
    SubWin_Input_Syonin = window.open("../gmf430/default.asp?hdnKigyoCD=" + apstrKigyoCd +
    "&hdnSyokuzaiCD=" + apstrSyokuzaiCd +
    "&hdnSiiresakiCD=" + apstrShiiresakiCd +
    "&hdnGyosyaSyokuzaiCD=" + apstrGyousyaSokuzaiCd +
    "&hdnID=" + apstrMoji5 + 
    "&hdnKidouFlg=1" + 
    "&hdnTankaFlg=" + apstrMoji6
    ,"SubWin_Input_Syonin"
    ,",width=789,height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

//更新時リスト再表示
function asListSubmit()
{
	parent.fraList.frmChgPage.hidKensakuHoukou.value="000";
	parent.fraList.frmChgPage.submit();
}
//検索ウィンドウを閉じる

function asCloseSubwin()
{
	if (parent.fraSearch.subWin==null){
		return true;
	}
	if (parent.fraSearch.subWin.closed){
		return true;
	}else{
		parent.fraSearch.subWin.close();
	}
}
//SUB画面を閉じる
function asCloseSubwin_Input()
{
	if (parent.fraTitle.SubWin_Input==null){
		return true;
	}
	if (parent.fraTitle.SubWin_Input.closed){
		return true;
	}else{
		parent.fraTitle.SubWin_Input.close();
	}
}


//画面を閉じる
function asCloseWin()
{	
	if (SubWin_Input_Syonin!=null){
	if (SubWin_Input_Syonin.closed){
	}else{
		SubWin_Input_Syonin.close();
	}}

	
	if (parent.fraSearch.subWin!=null){
	if (parent.fraSearch.subWin.closed){
	}else{
		parent.fraSearch.subWin.close();
	}}
	return true;
}
//-->
</script>

<body onunload="asCloseSubwin();asCloseSubwin_Input();asCloseWin();">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/kigyosyokuzaiichiranm_title.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td></tr>
<tr>

	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>
	</td>
</tr>
</table>

</body>
</html>