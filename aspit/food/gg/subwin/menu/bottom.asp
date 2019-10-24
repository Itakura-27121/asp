<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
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
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>

<BODY bgcolor="papayawhip">
<form name="fraClear" target="fraBody" 
	action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
					&cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					&cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
					&cgstrProc=<%=Request.QueryString("cgstrProc")%>">
</form>
<form name="frmBottom">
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
<%	call csFuncChkSyokuzaiCd %>

//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	if (parent.fraHed.document.frmSearch.txtFrom.value != ""){
		<% csChkMenuCd "parent.fraHed.document.frmSearch.txtFrom","コード検索(From)" %>
	}
	//全角から半角へ変更(txtTo)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>	
	if (parent.fraHed.document.frmSearch.txtTo.value != ""){
		<% csChkMenuCd "parent.fraHed.document.frmSearch.txtTo","コード検索(To)" %>
	}

	//大小比較チェック
	<% csStrcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	//if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtFrom,'コード',true)==false){return false};
	//if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtTo,'コード',true)==false){return false};
	return true;
}

-->
</script>