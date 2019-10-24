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
'*	ファイル名	: kensaku.asp
'*	機能概要	: 検索画面を表示
'*	備考		:
'*	更新履歴	: 2001/01/23 Ver 001 版数を001とする  by山本
'*				: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim apstrLblNouhinbiDate	'納品日ラベル
	Dim xIdx
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		apstrLblNouhinbiDate = "納品日"
	End If
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script language="javascript">
<!--

history.forward(); 

function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.hidNen","document.frmSearch.hidTuki","document.frmSearch.hidHi","HattyuYoubi" %>
	return true;
}

-->
</script>
</head>
<body onload="afGetYoubi();document.frmSearch.hidHyoujiKensu.focus();">
<center>
<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai">
	<table width="380px" border="1" style="margin-top:22px;" cellspacing="1" bordercolor="#808080" bordercolordark="#C0C0C0" bordercolorlight="#8DBC8F">
	<tr>
		<td nowrap width="60px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td nowrap width="240px" bgcolor="<% = REFER_TABLE_FIELD %>">
			<select name="hidHyoujiKensu" size="1" style="width:45px;">	   
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>
			<font color="black">件</font>
		</td>
		<td nowrap width="80px" rowspan="3"  bgcolor="Cornsilk">
			<input TYPE="button" VALUE="入力リセット" style="width:100%;" onclick="reset();afGetYoubi();Day.innerHTML='受注日'">
		</td>
	</tr>
	<tr>
		<td nowrap width="60px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
			<font color="white">日付指定</font>
		</td>
		<td nowrap width="240px" bgcolor="<% = REFER_TABLE_FIELD %>">
			<label for="rdoShitei_0">
				<input type="radio" value="0" name="rdoShitei" id="rdoShitei_0" onclick="Day.innerHTML='受注日'" checked>受注日指定
			</label>
			<label for="rdoShitei_1">
				<input type="radio" value="1" name="rdoShitei" id="rdoShitei_1" onclick="Day.innerHTML='<% = apstrLblNouhinbiDate %>'"><% = apstrLblNouhinbiDate %>指定
			</label>
		</td>
	</tr>		
	<tr>
		<!--発注日-->
		<td nowrap width="62px" align="left" bgcolor="#669966">
			<font color="white"><label id="Day">受注日</label></font>
		</td>
		<td nowrap width="240px" bgcolor=<% = REFER_TABLE_FIELD %>>
			<select size="1" name="hidNen" style="height:22px; width:55px;" onchange="afGetYoubi();">
				<%For xIdx = CLng(DatePart("yyyy", DateAdd("yyyy", -1, Now))) To  CLng(DatePart("yyyy", DateAdd("yyyy", 1, Now)))%>
				<option value="<%= xIdx%>" <%If xIdx = CLng(DatePart("yyyy", Now)) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>年
			<select size="1" name="hidTuki" style="height:22px; width:40px;" onchange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
				<option value="<%=xIdx%>" <%If xIdx = CInt(DatePart("m", Now)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="hidHi" style="height:22px; width:40px" onchange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
				<option value="<%=xIdx%>" <%If xIdx = CInt(DatePart("d", Now)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日
			<font id="HattyuYoubi"></font>
	    </td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase"   value="1">
	<input type="hidden" name="hidSession" value="<%=session.SessionID%>">
</form>
</center>
</body>
</html>
<%
Function afGetLblNouhinbiDate()
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
On Error Resume Next

	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	If Right(Trim(SESSION("PROCID")),1) = "9" Then
		xSql = xSql & " WHERE 企業区分=3"
	Else
		xSql = xSql & " WHERE 企業区分=2"
	End If
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function
%>