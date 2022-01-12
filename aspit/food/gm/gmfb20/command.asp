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
'*  更新履歴　　　: 2004/11/26 Ver 001 版数を001とする  by 山村
'*                : Rev 22.1.12 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//ボタンが有効か否かの判定
function afIsEnabled(obj) 
{
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgKensaku_on(){
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function imgKensaku_off(){
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.src="../images/kensakukaishi.gif";
    }
}
function imgDelete_on(){
    if (afIsEnabled(document.imgDelete)) {
        imgDelete.src="images/delete_on.gif";
    }
}
function imgDelete_off(){
    if (afIsEnabled(document.imgDelete)) {
        imgDelete.src="images/delete.gif";
    }
}
function imgMenu_on(){
	imgMenu.src="../images/menu_on.gif";}
function imgMenu_off(){
	imgMenu.src="../images/menu.gif";}
function imgTop_on(){
	imgTop.src="../images/top_on.gif";}
function imgTop_off(){
	imgTop.src="../images/top.gif";}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "未使用食材削除" %>
	return true;
}

function ajSearch()
{
    if (afIsEnabled(document.imgKensaku)) {

        csFuncChkSQL(parent.fraSearch.frmSearch.txtSyokuzaiFrom)
        csFuncChkSQL(parent.fraSearch.frmSearch.txtSyokuzaiTo)
        csFuncChkSQL(parent.fraSearch.frmSearch.txtSyokuzaiNm)
        csFuncToHankaku(parent.fraSearch.frmSearch.txtSyokuzaiFrom)
        csFuncToHankaku(parent.fraSearch.frmSearch.txtSyokuzaiTo)
        if (csFuncChkSyokuzaiCd(parent.fraSearch.frmSearch.txtSyokuzaiFrom,"","1")==false){return;}
        if (csFuncChkSyokuzaiCd(parent.fraSearch.frmSearch.txtSyokuzaiTo,"","1")==false){return;}
       
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif";
        imgDelete.setAttribute("disabled", true);
        imgDelete.src="images/delete_disable.gif";
        
        parent.fraSearch.ajSetKensu();
        parent.fraSearch.frmSearch.submit();

    }

}

function ajDelete()
{
    if (afIsEnabled(document.imgDelete)) {

        if (confirm("削除対象の食材に関連するマスタはすべて削除されます。よろしいですか？")){
        
            imgDelete.setAttribute("disabled", true);
            imgDelete.src="images/delete_disable.gif";

            parent.fraList.frmList.hidPhase.value=1;
            parent.fraList.frmList.submit();
        }

    }
}

<%
	call csFuncChkSQL
	call csFuncToHankaku
	call csFuncChkSyokuzaiCd
%>
//-->
</script>
</head>

<body>

	<table height="100%" width="100%">
	<tr><td ALIGN="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku_on()" onMouseOut="imgKensaku_off()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="ajSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgDelete_on()" onMouseOut="imgDelete_off()">
			<img SRC="images/delete_disable.gif" name="imgDelete" alt="削除" onclick="ajDelete();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu_on()" onMouseOut="imgMenu_off()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop_on()" onMouseOut="imgTop_off()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</tr></td>
	</table>
	
</body>
</html>

