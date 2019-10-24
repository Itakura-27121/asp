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
'*  ファイル名　　: bottom.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= SUBWIN_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "parent.fraHead.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "parent.fraHead.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.fraHead.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "parent.fraHead.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraHead.document.frmSearch.txtFrom","parent.fraHead.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHead.document.frmSearch.txtKana" %>
	return true;
}

-->
</script>
</head>

<body>
	<form name="fraClear" method="post" target="fraBody"
	 action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	</form>
	<form name="frmBottom">
		<input type=hidden id=text1 name=hidCd>
		<input type=hidden id=text2 name=hidNm>
		<table width="100%">
		<tr>
			<td align="left">
				<input type="button" value="検索" style="height:25px; width:70px;"
				 onclick="if(ChkSearch()){parent.fraHead.document.frmSearch.submit();}" id=button1 name=btnSerch>
				<input type="button" value="クリア" style="height:25px; width:70px;"
				 onclick="document.fraClear.submit();parent.fraHead.document.frmSearch.reset();" id=button1 name=btnReset>
			</td>
			<td align="right">
				<input type=button value=閉じる name=btnClose style="height:25px; width:70px;"
				 onclick="parent.close()">
			</td>
		</tr>
		</table>
	</form>
</body>
</html>
