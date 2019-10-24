<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : iframe_ginkoushiten.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 銀行支店画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<%
	Dim aplngGinkoCd			' 銀行CD
	Dim aplngShitenCd			' 銀行支店CD
	Dim apstrGinkouShitenTbl()	' 支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngGinkouShitenResult

	Call asMain()

Sub asMain()

	aplngGinkoCd = Request("hidGinkoCd")
	If aplngGinkoCd = "" Then aplngGinkoCd = 0
	aplngShitenCd = Request("hidShitenCd")
	If aplngShitenCd = "" Then aplngShitenCd = 0

	If cfConnectDatabase() = False Then
		Exit Sub
	End If

	'集計対象店舗/営業所抽出
	If afGetGinkou() = False Then
		Call asDisplayErr(99)
		Call cfCloseDatabase
		Exit Sub
	End If

	Call asCreateHTML()
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetGinkou()
'************************************************************************
'*  関数名　　: Function afGetGinkou()
'*  版数　　　: 001
'*  機能概要　: 検索条件の銀行、銀行支店情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetGinkou = False
	
	xSql = ""
	xSql = xSql & " SELECT 銀行支店CD,支店名"
	xSql = xSql & " FROM M_銀行支店 WHERE 銀行CD = " & aplngGinkoCd
	xSql = xSql & " ORDER BY 銀行支店CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, false)
	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouShitenTbl(1, 0)
			apstrGinkouShitenTbl(0, 0) = 0
			apstrGinkouShitenTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogTxt(err.number, "afGetGinkou(iframe_ginkoushiten.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd50")
			Exit Function
	End Select

	afGetGinkou = True

End Function
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名　　: Sub asCreateHTML()
'*  版数　　　: 001
'*  機能概要　: 画面を表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xIdx
%>
<script language="JavaScript">
<!--//
function asSetValue() {
	parent.document.frmMeisai.hidShitenCd.value = document.frmGinkoShiten.selShiten.value;
}
//-->
</script>

<body topmargin="0" bottommargin="0" leftmargin="0" rightmargin="0" bgcolor="<%=MASTER_TABLE_FIELD%>" onload="asSetValue();">
<form name="frmGinkoShiten">
	<table border="0" cellspacing="0" cellpadding="0" align="left" width="100%" height="100%">
	<tr><td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" align="left" valign="middle">
		<select name="selShiten" style="width:290px" onchange="asSetValue();">
		<%For xIdx = 0 To UBound(apstrGinkouShitenTbl, 2) %>
			<%If CStr(apstrGinkouShitenTbl(0, xIdx)) = CStr(aplngShitenCd) Then %>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>" selected><%=apstrGinkouShitenTbl(1, xIdx)%></option>
			<%Else%>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>"><%=apstrGinkouShitenTbl(1, xIdx)%></option>
			<%End If%>
		<%Next%>
		</select></td></tr>
	</table>
	<input type="hidden" name="hidDispMode" value="<%=Request("hidDispMode")%>">
	<input type="hidden" name="hidShitenCd" value="<%=Request("hidShitenCd")%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asDisplayErr()
'************************************************************************
'*  関数名　　: Sub asDisplayErr()
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ時画面を表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ｴﾗｰ時は何も表示しない
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
%>
<body>
</body>
</html>
<% 
End sub
%>