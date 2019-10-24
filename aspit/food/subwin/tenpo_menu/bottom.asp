<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　: bottom.asp
'*  版数　　　　: 001
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.5.31 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>

<BODY>
<form name="fraClear" action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>" target="fraBody">
</form>
<form name="frmBottom">
<INPUT type=hidden id=text1 name=hidCd>
<INPUT type=hidden id=text2 name=hidNm>
<table width="100%">
<tr>
	<td align="left">
	<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}" id=button1 name=btnSerch>
	<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px"
		onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id=button1 name=btnReset>
	</td>
	<td align="right">
	<INPUT type=button value=閉じる name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
		onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</BODY>
</HTML>

<script language="JavaScript">
//検索内容のチェック
function ChkSearch()
{	
	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	if (parent.fraHed.document.frmSearch.txtFrom.value != ""){
		<% csChkMenuCd "parent.fraHed.document.frmSearch.txtFrom","メニューコード検索(From)" %>
	}
	//全角から半角へ変更(txtTo)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>	
	if (parent.fraHed.document.frmSearch.txtTo.value != ""){
		<% csChkMenuCd "parent.fraHed.document.frmSearch.txtTo","メニューコード検索(To)" %>
	}

	//大小比較チェック
	<% csStrcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	
	
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	return true;
}

-->
</script>