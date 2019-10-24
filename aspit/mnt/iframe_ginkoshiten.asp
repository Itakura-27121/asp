<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : iframe_ginkoshiten.asp
'*  版数          : 001
'*  機能概要      : 銀行支店ｾﾚｸﾄﾎﾞｯｸｽの作成
'*  備考          :
'*  更新履歴　　  : 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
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
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
	Dim xSql
	afGetGinkou = False
	
	xSql = "select 銀行支店CD, 支店名 from M_銀行支店 where 銀行CD = " & aglngGinkoCd
	xSql = xSql & " order by 銀行支店CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, false)
	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
			If aglngShitenCd = 0 Then
				aglngShitenCd = apstrGinkouShitenTbl(0,0)
			End If
		Case SQL_DATA_NONE
			Redim apstrGinkouShitenTbl(1, 0)
			apstrGinkouShitenTbl(0, 0) = 0
			apstrGinkouShitenTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouShitenResult, Err.Description & "：" & xSql, "Error", "gdf010")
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

	If CStr(Request("hidJidouKbn")) = "1" Then
		xDisabled = " "
	Else
		xDisabled = " disabled "
	End If
%>
<script language="JavaScript">
<!--//
function asSetValue(apValue) {
	parent.document.frmPopMeisai.hidShitenCd.value = apValue;
}
//-->
</script>
<html>
<body bgcolor="<%=GD_TABLE_FIELD%>" onload="asSetValue(<%=aglngShitenCd%>);">
	<table border="0" cellspacing="0" cellpadding="0" align="left" style="position:absolute;top:1px;left:0px;height:22px;width:220px">
		<form name="frmGinkoShiten">
		<tr>
			<td>
			<select name="selShiten" style="height:22px;width:220px" onchange="asSetValue(this.value);" <%=xDisabled%>>
		<%For xIdx = 0 To UBound(apstrGinkouShitenTbl, 2)%>
			<%If CStr(apstrGinkouShitenTbl(0, xIdx)) = CStr(aglngShitenCd) Then%>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>" selected><%=apstrGinkouShitenTbl(1, xIdx)%></option>
			<%Else%>
				<option value="<%=apstrGinkouShitenTbl(0, xIdx)%>"><%=apstrGinkouShitenTbl(1, xIdx)%></option>
			<%End If%>
		<%Next%>
			</select>
			</td>
			<input type="hidden" name="hidShitenCd" value="<%=Request("hidShitenCd")%>">
		</tr>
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
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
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

