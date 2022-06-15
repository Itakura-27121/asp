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
'*  ファイル名  : iframe_ginkoshiten.asp
'*  機能概要    : 支払銀行支店を表示
'*  備考        :
'*  更新履歴    : Rev 22.6.15  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= GD_TABLE_FIELD %>">
</head>

<%
	Dim aglngKigyoCd			' 企業CD/仕入先CD
	Dim aglngTenpoCd			' 店舗CD/営業所CD
	Dim aglngGinkoCd			' 銀行CD
	Dim aglngShitenCd			' 銀行支店CD
	Dim apstrGinkouShitenTbl()	' 支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngGinkouShitenResult

	Call asMain()

Sub asMain()
	aglngGinkoCd = Request("hidGinkoCd")
	If aglngGinkoCd = "" Then aglngGinkoCd = 0
	aglngShitenCd = Request("hidShitenCd")
	If aglngShitenCd = "" Then aglngShitenCd = 0

	if not(cfConnectDatabase) then
		Exit Sub
	End If

	'集計対象店舗/営業所抽出
	If afGetGinkou = False Then
		Call asDisplayMsg(99)
	End If

	Call asCreateHTML()
	call cfCloseDatabase
End Sub
%>

<%
Function afGetGinkou()
'************************************************************************
'*  関数名　　: function afGetGinkou() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の銀行、銀行支店情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
	Dim xSql
	afGetGinkou = False
	
	xSql = "select 銀行支店CD, 支店名 from M_銀行支店 where 銀行CD = " & aglngGinkoCd
	xSql = xSql & " order by 銀行支店CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, false)
	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouShitenTbl(1, 0)
			apstrGinkouShitenTbl(0, 0) = 0
			apstrGinkouShitenTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouShitenResult, Err.Description & "：" & xSql, "Error", "gdf080")
			Exit Function
	End Select

	afGetGinkou = True
	Exit Function
End Function
%>

<%
Sub asCreateHTML()
	Dim xIdx
	Dim xDisabled

	If aglngGinkoCd = 0 Then
			xDisabled = " disabled "
	Else
			xDisabled = " "
	End If
%>
<script language="JavaScript">
<!--//
function asSetValue(apValue) {
<%	If CStr(Request("hidDispMode")) = "0" Then %>
	parent.document.frmKakunin.hidShitenCd.value = apValue;
<%	Else %>
	parent.document.frmPopKakunin.hidShitenCd.value = apValue;
<%	End If %>
}
//-->
</script>
<html>
	<body bgcolor="<%=GD_TABLE_FIELD%>" onload="asSetValue(<%=aglngShitenCd%>);">
		<table border="0" cellspacing="0" cellpadding="0" align="left" style="position:absolute;top:4px;left:2px;">
			<form name="frmGinkoShiten">
			<td><select name="selShiten" style="width:290px" onchange="asSetValue(this.value);" <%=xDisabled%>>
<%	For xIdx = 0 To UBound(apstrGinkouShitenTbl, 2) %>
<%		If CStr(apstrGinkouShitenTbl(0, xIdx)) = CStr(aglngShitenCd) Then %>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>" selected><%=apstrGinkouShitenTbl(1, xIdx)%></option>
<%		Else %>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>"><%=apstrGinkouShitenTbl(1, xIdx)%></option>
<%		End If %>
<%	Next %>
			</select></td>
			<input type="hidden" name="hidDispMode" value="<%=Request("hidDispMode")%>">
			<input type="hidden" name="hidShitenCd" value="<%=Request("hidShitenCd")%>">
			</form>
		</table>
	</body>
</html>
<%
End Sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は登録済みです"
	Case 8
		apstrMsg = "銀行マスタが登録されていません"
	Case 9
		apstrMsg = "銀行支店マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

