<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : hed.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ヘッダー（検索部）を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/24 Ver 8.12.24 新規作成 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">

<script Language="JavaScript">
<!--

-->
</script>
</head>

<%
	'メイン
	Call asMain

Sub asMain()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'HTML文作成
%>
<body bgcolor="papayawhip">
<form action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" align="center">
			店舗選択
		</td>
	</tr>
	</table>
	<table class="tblTitle" width="290px" height="20px" align="center">
	<tr>
		<td class="tdHead" nowrap width="65px">
			表示件数
		</td>
		<td class="tdData" nowrap>
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="width:45px;">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件
		</td>
	</tr>
	<tr>
		<td class="tdHead" nowrap width="65px">
			コード
		</td>
		<td class="tdData" nowrap>
			<input type="text" name="txtFrom" maxlength="8" style="height:22px; width:63px; text-align:right;">
			～
			<input type="text" name="txtTo" maxlength="8" style="height:22px; width:63px; text-align:right;">
		</td>
	</tr>
	<tr>
		<td class="tdHead" nowrap width="65px">
			名称
		</td>
		<td class="tdData" nowrap>
			＊<input type="text" name="txtKana" style="height:22px; width:135px;">＊
		</td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>
