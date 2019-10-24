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
	Dim aplngGyotaiTenpoFlg		'業態/店舗FLG
	Dim apintTenpoKbn			'店舗区分
	Dim aplngKigyoCd			'企業CD/仕入先CD
	Dim aplngTenpoCd			'店舗CD/営業所CD
	Dim apSelKigyoCd			'選択企業CD
	Dim apstrDataTbl()			'取得データ配列
	Dim aplngDataCnt			'取得データ件数
	Dim aplngDefaultCd			'初期設定

	Call asMain()

Sub asMain()
	
	aplngComType =Session("wk_ComType")
	
	aplngKigyoCd = Session("wk_ComCD")
	
	'店舗CD
	aplngTenpoCd = Request("selTenpoCd")
	If aplngTenpoCd = "" Then
		aplngTenpoCd = Session("wk_BrcCD")
	End If
	
	'仕入先CD
	aplngDefaultCd = Request("hidShiire")
	If aplngDefaultCd = "" Then
		aplngDefaultCd = "0"
	End If

	'業態/店舗ﾌﾗｸﾞ　(1:業態 / 0:店舗)
	aplngGyotaiTenpoFlg = Request("hidGyotaiTenpoFlg")
	If aplngGyotaiTenpoFlg <> "0" Then
		aplngGyotaiTenpoFlg = "1"
	End If

	'店舗区分　(0:店舗 / 1:本部)
	apintTenpoKbn = Request("hidTenpoKbn")
	If apintTenpoKbn = "" Then
		apintTenpoKbn = "0"
	End If

	'DB接続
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
'*  更新履歴　:             業態/店舗ﾗｼﾞｵﾎﾞﾀﾝ・店舗CDも考慮する by 神田
'************************************************************************
Dim xSql
Dim xResult
	
	afGetIFrameData = False
	
	xSql = Empty
	If Cstr(aplngGyotaiTenpoFlg) <> "0" And Cstr(apintTenpoKbn) = "1" Then
	'本部ﾛｸﾞｲﾝ かつ 業態が選択されている場合、全ての仕入先を取得
		xSql = xSql & " SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xSql = xSql & "   FROM M_企業仕入先"
		xSql = xSql & "  WHERE M_企業仕入先.企業CD = " & aplngKigyoCd
		xSql = xSql & "  ORDER BY M_企業仕入先.仕入先CD"
	Else
	'店舗が選択されている場合、選択した店舗-仕入先を取得
		xSql = xSql & " SELECT CONVERT(varchar,M_店舗仕入先選択.仕入先CD), VM_企業仕入先.仕入先略称, M_店舗仕入先選択.優先順位" 
		xSql = xSql & "   FROM M_店舗仕入先選択"
		xSql = xSql & "  INNER JOIN VM_企業仕入先"
		xSql = xSql & "     ON M_店舗仕入先選択.仕入先CD = VM_企業仕入先.仕入先CD"
		xSql = xSql & "    AND M_店舗仕入先選択.企業CD = VM_企業仕入先.企業CD"
		xSql = xSql & "  WHERE M_店舗仕入先選択.企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd
		xSql = xSql & "  UNION"
		xSql = xSql & " SELECT 'h' + convert(varchar,WK_配送.店舗CD),'(配送)'+WK_配送.店舗名称 ,99999"
		xSql = xSql & "   FROM ("
		xSql = xSql & "         SELECT *"
		xSql = xSql & "           FROM M_店舗"
		xSql = xSql & "          WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "            AND 店舗CD = " & aplngTenpoCd & ") M_店舗"
		xSql = xSql & "   LEFT JOIN ("
		xSql = xSql & "              SELECT *"
		xSql = xSql & "                FROM M_店舗"
		xSql = xSql & "               WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "                 AND 店舗区分 = 2) WK_配送"
		xSql = xSql & "     ON M_店舗.企業CD = WK_配送.企業CD"
		xSql = xSql & "  INNER JOIN M_配送店舗設定"
		xSql = xSql & "    ON M_配送店舗設定.企業CD = WK_配送.企業CD"
		xSql = xSql & "   AND M_配送店舗設定.配送部門CD = WK_配送.店舗CD"
		xSql = xSql & "   AND M_配送店舗設定.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " WHERE M_店舗.店舗区分 <> WK_配送.店舗区分"
		xSql = xSql & " ORDER BY 3,1"
	End If

	xResult = cfMkArraySearchData(xSql, aplngDataCnt, apstrDataTbl, false)
	Select Case xResult
	Case SQL_SUCCESS
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Redim apstrDataTbl(2, 0)
		apstrDataTbl(0, 0) = "0"
		apstrDataTbl(1, 0) = ""
		If Cstr(aplngGyotaiTenpoFlg) <> "0" And Cstr(apintTenpoKbn) = "1" Then
			'本部で業態選択時
			Call asDisplayMsg(3)
			Exit Function
		End If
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
	parent.document.frmKensaku.selShiire.value = apValue;
}
//-->
</script>
<html>
	<body onload="asSetValue('<%=aplngDefaultCd%>');" style="margin:0px; padding:0px;">
	<form name="frmDbr">
		<table border="0" cellspacing="0" cellpadding="0" align="left" height="100%" width="100%" bgcolor="<%=GG_TABLE_FIELD%>"
		 style="margin:0px; padding:0px;">
		<tr>
			<td>
				<select name="selShiiresaki" style="width:100%" onchange="asSetValue(this.value);" >
					<option value='0' selected>選択なし</option>
				<%	For xIdx = 0 To aplngDataCnt - 1 %>
				<%		If CStr(apstrDataTbl(0, xIdx)) = CStr(aplngDefaultCd) Then %>
					<option value="<%=apstrDataTbl(0, xIdx)%>" selected><%=apstrDataTbl(1, xIdx)%></option>
				<%		Else %>
					<option value="<%=apstrDataTbl(0, xIdx)%>"><%=apstrDataTbl(1, xIdx)%></option>
				<%		End If %>
				<%	Next %>
				</select>

				<%'ﾀﾞﾐｰ用仕入先ｾﾚｸﾄﾎﾞｯｸｽ%>
				<select name="selDummyShiiresaki" style="width:0px"
				 onfocus="document.frmDbr.selShiiresaki.value = this.value;
				          document.frmDbr.selShiiresaki.focus();
				          asSetValue(document.frmDbr.selShiiresaki.value);" >
					<option value='0' selected>選択なし</option>
				<%	For xIdx = 0 To aplngDataCnt - 1 %>
					<option value="<%=apstrDataTbl(0, xIdx)%>"><%=apstrDataTbl(1, xIdx)%></option>
				<%	Next %>
				</select>
			</td>
			<input type="hidden" name="selShiire" value="<%=Request("selShiire")%>">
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
