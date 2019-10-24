<!-- Rev 13.9.26 jyoken_A2_14_YosanKanri.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_YosanKanri

'予算管理情報保持配列
' 列0 : 予算管理コード
' 列1 : 予算管理名
Dim apintYosanKanriCnt
Dim aparrYosanKanriTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_YosanKanri()
Dim xSql
Dim xParameterList
	
	afInitialize_Jyoken_YosanKanri = False
	'初期値をセット
	xstrInitJyoken_YosanKanri  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_YosanKanri = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, 0)
	End If
	'予算管理情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT 予算管理コード"
	xSql = xSql & "     , 予算管理名"
	xSql = xSql & "  FROM UM_K予算管理マスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       予算管理コード"
	Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintYosanKanriCnt, aparrYosanKanriTbl, "afInitialize_Jyoken_YosanKanri(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_YosanKanri = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_YosanKanri()
	Dim xIdx
%>
<select size="4" name="selYosanKanri" id="selYosanKanri" class="MultipleSelectBox" style="margin: 2px 0px;" onchange="afOnClickSelYosanKanri(this.value);" multiple>
	<%
	If apintYosanKanriCnt > 0 Then
		For xIdx = 0 To UBound(aparrYosanKanriTbl, 2)
	%>
	<option value="<%= aparrYosanKanriTbl(0, xIdx)%>"><%= aparrYosanKanriTbl(1, xIdx)%></option>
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
Sub asCreateHtml_JyokenJavascript_YosanKanri()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_YosanKanri() {
	<%
	If apintJyoken_WorkJyokenCnt = 0 Then
		If xstrInitJyoken_YosanKanri <> "" Then
			Dim xArrayYosanKanri
			xArrayYosanKanri = Split(xstrInitJyoken_YosanKanri, ",")
			For xIdx = UBound(xArrayYosanKanri) To 0 Step -1
	%>
	$("#selYosanKanri option[value=\"<%= xArrayYosanKanri(xIdx)%>\"]").attr("selected", true);
	<%
			Next
		End If
	End If
	%>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_YosanKanri() {
	if ($("#selYosanKanri").length != 0) {
		$("#hidYosanKanri").val( $("#selYosanKanri").val() );
		apInputJyokenCount += (($("#hidYosanKanri").val()=="") ? 0 : 1);
	}
}
// クリックで選択、未選択を切替(現在コメントアウト)
var apArraySelectedYosanKanri = new Array()
function afOnClickSelYosanKanri(xValue) {
	/*
	if (xValue == "") {
		// リセット押下時
		apArraySelectedYosanKanri.length = 0;
	} else {
		// 要素クリック時
		for (var val in $("#selYosanKanri").val()) {
			var i = $.inArray($("#selYosanKanri").val()[val], apArraySelectedYosanKanri);
			if (i == -1) {
				// 未選択なので選択値配列に追加
				apArraySelectedYosanKanri.push($("#selYosanKanri").val()[val]);
			} else {
				// 選択済みなので選択解除
				apArraySelectedYosanKanri.splice(i, 1);
			}
		}
		// セレクトボックスの選択状態を変更
		$("#selYosanKanri").val(apArraySelectedYosanKanri);
	}
	*/
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_YosanKanri()
%>
, hidYosanKanri : $("#hidYosanKanri").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_YosanKanri()
%>
<input type="hidden" id="hidYosanKanri" name="hidYosanKanri" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_YosanKanri()
	Dim xIdx
	Dim xIdx2
	Dim xarrTemp
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_YosanKanri(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, xIdx) <> "" Then
			xParameterList.Clear
			xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, xIdx)), " ", ""), ",")
			xSql = ""
			xSql = xSql & "SELECT UM_K予算管理マスタ.予算管理名"
			xSql = xSql & "  FROM UM_K予算管理マスタ WITH(NOLOCK)"
			xSql = xSql & " WHERE 仕入先CD = ?"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
			xSql = xSql & "   AND 予算管理コード IN ("
			For xIdx2 = 0 To UBound(xarrTemp)
				If xIdx2 <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddVarchar(xarrTemp(xIdx2), 2)		'予算管理コード:Varchar(2)
			Next
			xSql = xSql & ")"
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_YosanKanri(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_DATA_NONE
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
					xStr = ""
					For xIdx2 = 0 To UBound(xTempTbl, 2)
						If xIdx2 <> 0 Then
							xStr = xStr & ", "
						End If
						xStr = xStr & xTempTbl(0, xIdx2)
					Next
				Call asCreateHtml_JyokenDisplay_Common("予算管理", xStr)
			End Select
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_YosanKanriに差し替え)
Function afCreateSQL_Where_YosanKanri(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_YosanKanri = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND EXISTS"
		xSql = xSql & "(SELECT * FROM UM_K予算マスタ"
		xSql = xSql & " INNER JOIN UM_K統計マスタ"
		xSql = xSql & " ON UM_K統計マスタ.仕入先CD = UM_K予算マスタ.仕入先CD"
		xSql = xSql & " AND UM_K統計マスタ.予算コード = UM_K予算マスタ.予算コード"
		xSql = xSql & " WHERE UM_K統計マスタ.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & " AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & " AND UM_K予算マスタ.予算管理コード IN (" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, xWorkIndex) & ")"
		xSql = xSql & ")"
	End If
	
	afCreateSQL_Where_YosanKanri = xSql
End Function

Sub asCreateSQL_Where_YosanKanri(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xarrTemp
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, vintWorkIndex) <> "" Then
		xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_KANRI, vintWorkIndex)), " ", ""), ",")
		xSql = ""
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K予算マスタ"
		xSql = xSql & "  INNER"
		xSql = xSql & "   JOIN UM_K統計マスタ"
		xSql = xSql & "     ON UM_K統計マスタ.仕入先CD = UM_K予算マスタ.仕入先CD"
		xSql = xSql & "    AND UM_K統計マスタ.予算コード = UM_K予算マスタ.予算コード"
		xSql = xSql & "  WHERE UM_K統計マスタ.仕入先CD = ?"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
		xSql = xSql & "    AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & "    AND UM_K予算マスタ.予算管理コード IN ("
		For xIdx = 0 To UBound(xarrTemp)
			If xIdx <> 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call rSqlControlInfo.AddCommonVarchar(xarrTemp(xIdx), 2)		'予算管理コード:Varchar(2)
		Next
		xSql = xSql & ")"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
End Sub
%>
