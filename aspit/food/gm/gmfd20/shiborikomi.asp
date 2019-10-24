<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : shiborikomi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 絞込条件指定画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--//
function asSetCookie(apintValue){
	csSetCookie("DefaultShiborikomiKensu", apintValue);
}
function asGetCookie() {
	var apintValue;

	apintValue = csGetCookie("DefaultShiborikomiKensu");
	if(apintValue == "") {
		apintValue = 15;
	}
	frmShiborikomi.selShiborikomiKensu.value = apintValue;
}
function asReset() {
	frmShiborikomi.reset();
	asGetCookie();
}
//-->
</script>

<%
	Dim agstrDaibunruiTbl()
	Dim agintDaibunruiCnt
	Dim agintDaibunruiResult
	Dim agstrTyubunruiTbl()
	Dim agintTyubunruiCnt
	Dim agintTyubunruiResult

	Call csSetCookie()
	Call asMain()
%>

<%
Sub asMain()
	Dim apIdx
	Dim agintKensu

	Call csGetCookie()

	If Not cfSessionChk Then Exit Sub
	If Not afCreateBunruiList Then Exit Sub

''	agintKensu = Request("selShiborikomiKensu")
%>

<!--HTML本文開始-->
<body onload="asGetCookie();csChgSecondListValue(frmShiborikomi.selTyubunrui,0,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);">
	<form action="#" method=POST name=frmShiborikomi>
		<table width="260px" align="center" border="1" cellspacing="1" cellpadding="1"
			bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %>
			bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr bgcolor=<% = MASTER_TABLE_TITLE %> height="20px">
				<td align="center" colspan="3">
					<font color="white">絞込検索条件</font></td></tr>
			<tr height="20px">
				<td width="70px" bgcolor="<%= MASTER_TABLE_TITLE %>" align="left">
					<font color="white">絞込件数</font></td>
				<td nowrap width="80px" bgcolor="<%= MASTER_TABLE_FIELD %>">
					<select name="selShiborikomiKensu" style="width:40px; text-align:right"> <!-- onchange="asSetCookie(this.value);"> -->
<%				For apIdx = 5 To 25 Step 5 %>
<%					If CInt(Request("selShiborikomiKensu")) = CInt(apIdx) Then %>
						<option value="<%=apIdx%>" checked><%=apIdx%></option>
<%					Else %>
						<option value="<%=apIdx%>"><%=apIdx%></option>
<%					End If %>
<%				Next %>
					</select>件
				</td>
				<td align="center" bgcolor="<%= MASTER_TABLE_FIELD %>">
					<input type="button" name="btnReset" value="入力リセット" onclick="asReset();">
				</td></tr>
			<tr height="20px">
				<td width="70px" bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
					<font color="white">大分類</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					<select name="selDaibunrui" style="width:100%"
						onchange="csChgSecondListValue(frmShiborikomi.selTyubunrui,this.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);">
<%				Call csMakeList(agstrDaibunruiTbl, 0, 1, 0, true, agintDaibunruiCnt) %>
					</select>
				</td>
			</tr>
			<tr height="20px">
				<td width="70px" bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
					<font color="white">中分類</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					<select name="selTyubunrui" style="width:100%">
<%				Call csMakeList(agstrTyubunruiTbl, 0, 1, 0, true, agintTyubunruiCnt) %>
					</select>
				</td>
			</tr>
			<tr height="20px">
				<td width="70px" bgcolor=<% = MASTER_TABLE_TITLE %> align="left" nowrap>
					<font color="white">食材コード</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					<input type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 80px" maxlength="13" style="text-align:right">
					～
					<input type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 80px" maxlength="13" style="text-align:right">
				</td></tr>
			<tr height="20px">
				<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
					<font color="white">食材名称</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					＊<input type="text" name="txtKana" maxlength="30" style="HEIGHT: 20px; WIDTH: 160px">＊</td></tr>
			<tr height="20px">
				<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
					<font color="white">選択</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					<INPUT type="hidden" name="hidSentaku" value="0">
					<INPUT type="radio" name="radSentaku" value="0" checked onclick="frmShiborikomi.hidSentaku.value=this.value">全て
					<INPUT type="radio" name="radSentaku" value="1" onclick="frmShiborikomi.hidSentaku.value=this.value">選択分
					<INPUT type="radio" name="radSentaku" value="2" onclick="frmShiborikomi.hidSentaku.value=this.value">未選択分
				</td></tr>
			<tr height="20px">
				<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
					<font color="white">ソート順</font></td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">
					<input type="hidden" name="hidSort" value="0">
					<input type="radio" name="rdoSort" value="0" checked onclick="frmShiborikomi.hidSort.value=this.value;">食材コード
					<input type="radio" name="rdoSort" value="1" onclick="frmShiborikomi.hidSort.value=this.value;">優先順位
				</td></tr>
		</table>
	</form>
</body>
</html>
<%
End Sub
%>

<%
Function afCreateBunruiList()
'************************************************************************
'*  関数名　　: afCreateBunruiList
'*  機能概要　: 大分類、中分類のリストボックスを作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afCreateBunruiList = False

	xSql = "select 大分類CD, 大分類名称 from M_大分類 "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCd")
	xSql = xSql & " order by 大分類CD "

	agintDaibunruiResult = cfMkArraySearchData(xSql, agintDaibunruiCnt, agstrDaibunruiTbl, true)
	Select Case agintDaibunruiResult
		Case SQL_NG, SQL_DATA_NONE
			Exit Function
	End Select

	xSql = "select 大分類CD, 中分類CD, 中分類名称 from M_中分類 "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCd")
	xSql = xSql & " order by 大分類CD, 中分類CD "

	agintTyubunruiResult = cfMkArraySearchData(xSql, agintTyubunruiCnt, agstrTyubunruiTbl, true)
	Select Case agintTyubunruiResult
		Case SQL_NG
			Exit Function
	End Select

	' 大分類と中分類で親子関係を作成
	cgstrSecondValueNm = "valTyubunrui"
	cgstrSecondTextNm  = "txtTyubunrui"
	cgstrSecondCountNm = "cntTyubunrui"
	Call csMoveArray(agstrDaibunruiTbl, cgintFirst)
	Call csMoveArray(agstrTyubunruiTbl, cgintSecond)
	Call csMakeSecondArray(agintTyubunruiResult, agintDaibunruiCnt, 0, 0, 1, 2)
	Call csChgSecondListValue

	afCreateBunruiList = True
	Exit Function
End Function
%>
