<!-- Rev 13.9.26 jyoken_A3_04_HozonHouhou.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_HozonHouhou

'保存方法情報保持配列
' 列0 : ID
' 列1 : 名称
Dim apintHozonHouhouCnt
Dim aparrHozonHouhouTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_HozonHouhou()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_HozonHouhou = False
	'初期値をセット
	xstrInitJyoken_HozonHouhou = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_HozonHouhou = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, 0)
	End If
	'保存方法情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [コード]"
	xSql = xSql & ",[名称]"
	xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
	xSql = xSql & " WHERE [システム識別] = ?"
	xSql = xSql & " AND [項目番号] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [表示順]"
	xSql = xSql & ",[コード]"
	Call xParameterList.AddVarchar("F", 1)			'システム識別:Varchar(1)
	Call xParameterList.AddNumeric(28, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHozonHouhouCnt, aparrHozonHouhouTbl, "afInitialize_Jyoken_HozonHouhou(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_HozonHouhou = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_HozonHouhou()
	Dim xIdx
%>
<select name="selHozonHouhou" id="selHozonHouhou" style="width:100px;">
	<option value="" selected></option>
	<%
	If apintHozonHouhouCnt > 0 Then
		For xIdx = 0 To UBound(aparrHozonHouhouTbl, 2)
		%>
		<option value="<%= aparrHozonHouhouTbl(0, xIdx)%>"><%= aparrHozonHouhouTbl(1, xIdx)%></option>
		<%
		Next
	End If
	%>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_HozonHouhou()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_HozonHouhou() {
	$("#selHozonHouhou").val("<%= xstrInitJyoken_HozonHouhou%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_HozonHouhou() {
	$("#hidHozonHouhou").val( $("#selHozonHouhou").val() );
	apInputJyokenCount += (($("#hidHozonHouhou").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_HozonHouhou()
%>
, hidHozonHouhou : $("#hidHozonHouhou").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_HozonHouhou()
%>
<input type="hidden" id="hidHozonHouhou" name="hidHozonHouhou" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_HozonHouhou()
	Dim xIdx
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xSql = ""
		xSql = xSql & "SELECT 名称"
		xSql = xSql & "  FROM MNT_DFSマスタコードリスト"
		xSql = xSql & " WHERE システム識別 = 'F'"
		xSql = xSql & "   AND 項目番号 = 28"
		xSql = xSql & "   AND コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, xIdx) & "'"
		'SQL実行
		Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_HozonHouhou(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("保存方法", xTempTbl(0, 0))
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_HozonHouhouに差し替え)
Function afCreateSQL_Where_HozonHouhou(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_HozonHouhou = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.保存時温度帯区分 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, 0) & "'"
	End If
	
	afCreateSQL_Where_HozonHouhou = xSql
End Function

Sub asCreateSQL_Where_HozonHouhou(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.保存時温度帯区分 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HOZONHOUHOU, vintWorkIndex), 1)	'保存時温度帯区分:Varchar(1)
	End If
	
End Sub
%>
