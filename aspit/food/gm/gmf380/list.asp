<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 配送基本店舗マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

history.forward();
//表示件数セット
function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}
-->
</script>
</head>

<%
	call csSetCookie
	
	Dim aglngGyoshaCd			'引継企業コード
	Dim aglngKigyoCd			'企業コード
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintHyoujiKensu		'表示件数
	
	'メイン
	call Main

Sub Main()
	Dim apintIndx

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納 
	aglngGyoshaCd	= Session("wk_ComCD")	'業者コード
	agstrUserId	= Session("LogonID")			'ユーザーID
	aglngKigyoCd	= Request("hidKigyoCd")	'企業コード
	agintHyoujiKensu = Request("selKensu")

%>
	<body onload="frmSearch.selKensu.focus();parent.fraCommand.KensakuKaishi();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table align=center width="100%" height="100%">
	<tr>
	<td>
		<table WIDTH="140px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<%	'検索結果表示件数%>
			<tr>
				<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selKensu" style="WIDTH:45px" onchange="asSetCookie(frmSearch.selKensu.value);">
			<%	
					for apintIndx=5 to 25 step 5
						if apintIndx=cint(agintHyoujiKensu) then
			%>
							<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
			<%
						else
			%>
							<option value="<%=apintIndx%>"><%=apintIndx%></option>
			<%
						end if
					next
			%>
					</select>
					<font color=black>件</font>
				</td>
			</tr>

		</table>
	</td>

	</tr>
	</table>	

	<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">
	<input type="hidden" name="hidUserId" value=<%=agstrUserId%>>
	<input type="hidden" name="hidKigyoCd"  value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg"    value="0">

	</form>
	</body>
	</html>
<%
end sub
%>





