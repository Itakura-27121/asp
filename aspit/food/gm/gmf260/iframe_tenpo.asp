<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= Master_StyleSheet %>">
</head>

<%
	Dim aplngComType			'利用区分
	Dim aplngKigyoCd			'企業CD/仕入先CD
	Dim aplngTenpoCd			'店舗CD/営業所CD
	Dim apSelKigyoCd			'選択企業CD
	Dim apstrDateG_F			'基点日
	Dim apstrDataTbl()			'取得データ配列
	Dim aplngDataCnt			'取得データ件数
	Dim aplngDefaultCd			'初期設定

	Call asMain()

Sub asMain()
	
	aplngComType = Session("wk_ComType")
	
	aplngKigyoCd = Session("wk_ComCD")
	
	apSelKigyoCd = Request("selKigyoCd")
	If apSelKigyoCd = "" Then
		apSelKigyoCd = "0"
	End If
	
	apstrDateG_F = Request("hifDateG_F")
	If aplngDefaultCd = "" Then
		aplngDefaultCd = "0"
	End If
	
	aplngDefaultCd = Request("hidTenpoCd")
	If aplngDefaultCd = "" Then
		aplngDefaultCd = "0"
	End If

	If not(cfConnectDatabase) then
		Exit Sub
	End If

	'集計対象店舗/営業所抽出
	If afGetIFrameData = False Then
		Exit sub
	End If

	Call asCreateHTML()
	Call cfCloseDatabase
End Sub
%>

<%
Function afGetIFrameData()
'************************************************************************
'*  関数名　　: function afGetIFrameData() 
'*  機能概要　: インラインフレーム表示用情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: Rev 11.6.28 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetIFrameData = False
	
	xSql = Empty
 	If CStr(aplngComType)=CStr(CON_SIIRE) Then
		'仕入先ログイン時
		xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称"		
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD"
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & aplngKigyoCd
		xSql = xSql & " AND M_企業仕入先.企業CD = " & apSelKigyoCd
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
		xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateG_F & "'"
		xSql = xSql & " ORDER BY M_店舗.店舗CD"
 	Else
		'企業ログイン時
		xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD as CD,M_店舗.店舗名称"
		xSql = xSql & " FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
		xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateG_F & "'"
		xSql = xSql & " ORDER BY M_店舗.店舗CD"
	End If
	
	xResult = cfMkArraySearchData(xSql, aplngDataCnt, apstrDataTbl, false)
	Select Case xResult
	Case SQL_SUCCESS
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Redim apstrDataTbl(2, 0)
		apstrDataTbl(0, 0) = "0"
		apstrDataTbl(1, 0) = "0"
		apstrDataTbl(2, 0) = ""
	Case Else
		Call csOutputLogtxt(xResult, Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetIFrameData = True
	
	Exit Function
End Function
%>

<%
Sub asCreateHTML()

	Dim xIdx

%>
<script language="JavaScript">
<!--//
function asSetValue(apValue) {
	parent.document.frmKensaku.selTenpoCd.value = apValue;
	parent.asReloadHacchubunrui(0,apValue);
	parent.asReloadShiire(0,apValue);
}
//-->
</script>
<html>
	<body onload="asSetValue('<%=apstrDataTbl(1, 0)%>');" style="margin:0px; padding:0px;">
	<form name="frmDbr">
		<table border="0" cellspacing="0" cellpadding="0" align="left" height="100%" width="100%" bgcolor="<%=GG_TABLE_FIELD%>"
		 style="margin:0px; padding:0px;">
		<tr>
			<td>
				<select name="selTenpo" style="width:100%" onchange="asSetValue(this.value);">
				<%	If aplngDataCnt = 0 Then Response.Write "<option value='0'></option>" %>
				<%	For xIdx = 0 To aplngDataCnt - 1 %>
				<%		If CStr(apstrDataTbl(0, xIdx)) = CStr(aplngDefaultCd) Then %>
					<option value="<%=apstrDataTbl(1, xIdx)%>" selected><%=apstrDataTbl(2, xIdx)%></option>
				<%		Else %>
					<option value="<%=apstrDataTbl(1, xIdx)%>"><%=apstrDataTbl(2, xIdx)%></option>
				<%		End If %>
				<%	Next %>
				</select>
			</td>
			<input type="hidden" name="selTenpoCd" value="<%=Request("hidTenpoCd")%>">
		</tr>
		</table>
	</form>
	</body>
</html>
<%
End Sub
%>

<%
Sub asDisplayMsg(vErrorMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vErrorMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.28 新規作成 by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--//

	parent.iframeGotoError(<%=vErrorMsgCd%>);
//-->
</script>
<%
End sub
%>
