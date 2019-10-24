<!-- Rev 13.9.26 jyoken_A2_13_YosanGroup.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_YosanGroup

'予算グループ情報保持配列
' 列0 : 予算グループコード
' 列1 : 予算グループ名
Dim apintYosanGroupCnt
Dim aparrYosanGroupTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_YosanGroup(xIndex)
Dim xSql
Dim xParameterList
	
	afInitialize_Jyoken_YosanGroup = False
	'初期値をセット
	xstrInitJyoken_YosanGroup  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_YosanGroup = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, 0)
	Else
		If xIndex = 1 Then
			If Request("flgYosanSelect")="1" Then
				xstrInitJyoken_YosanGroup  = "0,1,2,3"
			End If
		End If
	End If
	'予算グループ情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT 予算グループコード"
	xSql = xSql & "     , 予算グループ名"
	xSql = xSql & "  FROM UM_K予算グループマスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       予算グループコード"
	Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintYosanGroupCnt, aparrYosanGroupTbl, "afInitialize_Jyoken_YosanGroup(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_YosanGroup = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_YosanGroup()
	Dim xIdx
%>
<select size="4" name="selYosanGroup" id="selYosanGroup" class="MultipleSelectBox" onchange="afOnClickSelYosanGroup(this.value);" multiple>
	<%
	If apintYosanGroupCnt > 0 Then
		For xIdx = 0 To UBound(aparrYosanGroupTbl, 2)
	%>
	<option value="<%= aparrYosanGroupTbl(0, xIdx)%>"><%= aparrYosanGroupTbl(1, xIdx)%></option>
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
Sub asCreateHtml_JyokenJavascript_YosanGroup()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_YosanGroup() {
	<%
	If xstrInitJyoken_YosanGroup <> "" Then
		Dim xArrayYosanGroup
		xArrayYosanGroup = Split(xstrInitJyoken_YosanGroup, ",")
		For xIdx = UBound(xArrayYosanGroup) To 0 Step -1
	%>
	$("#selYosanGroup option[value=\"<%= xArrayYosanGroup(xIdx)%>\"]").attr("selected", true);
	<%
		Next
	End If
	%>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_YosanGroup() {
	if ($("#selYosanGroup").length != 0) {
		$("#hidYosanGroup").val( $("#selYosanGroup").val() );
		apInputJyokenCount += (($("#hidYosanGroup").val()=="") ? 0 : 1);
	}
}
// クリックで選択、未選択を切替(現在コメントアウト)
var apArraySelectedYosanGroup = new Array()
function afOnClickSelYosanGroup(xValue) {
	/*
	if (xValue == "") {
		// リセット押下時
		apArraySelectedYosanGroup.length = 0;
	} else {
		// 要素クリック時
		for (var val in $("#selYosanGroup").val()) {
			var i = $.inArray($("#selYosanGroup").val()[val], apArraySelectedYosanGroup);
			if (i == -1) {
				// 未選択なので選択値配列に追加
				apArraySelectedYosanGroup.push($("#selYosanGroup").val()[val]);
			} else {
				// 選択済みなので選択解除
				apArraySelectedYosanGroup.splice(i, 1);
			}
		}
		// セレクトボックスの選択状態を変更
		$("#selYosanGroup").val(apArraySelectedYosanGroup);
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
Sub asCreateHtml_AjaxPost_YosanGroup()
%>
, hidYosanGroup : $("#hidYosanGroup").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_YosanGroup()
%>
<input type="hidden" id="hidYosanGroup" name="hidYosanGroup" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_YosanGroup()
	Dim xIdx
	Dim xIdx2
	Dim xarrTemp
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_YosanGroup(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xIdx) <> "" Then
			xParameterList.Clear
			xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xIdx)), " ", ""), ",")
			xSql = ""
			xSql = xSql & "SELECT UM_K予算グループマスタ.予算グループ名"
			xSql = xSql & "  FROM UM_K予算グループマスタ WITH(NOLOCK)"
			xSql = xSql & " WHERE 仕入先CD = ?"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
			xSql = xSql & "   AND 予算グループコード IN ("
			For xIdx2 = 0 To UBound(xarrTemp)
				If xIdx2 <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddVarchar(xarrTemp(xIdx2), 2)		'予算グループコード:Varchar(2)
			Next
			xSql = xSql & ")"
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_YosanGroup(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
				Call asCreateHtml_JyokenDisplay_Common("予算グループ", xStr)
			End Select
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_YosanGroupに差し替え)
Function afCreateSQL_Where_YosanGroup(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_YosanGroup = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM UM_K予算マスタ"
		xSql = xSql & " INNER JOIN UM_K統計マスタ"
		xSql = xSql & " ON UM_K統計マスタ.仕入先CD = UM_K予算マスタ.仕入先CD"
		xSql = xSql & " AND UM_K統計マスタ.予算コード = UM_K予算マスタ.予算コード"
		xSql = xSql & " WHERE UM_K統計マスタ.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & " AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & " AND UM_K予算マスタ.予算グループコード IN (" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xWorkIndex) & ")"
		xSql = xSql & ")"
	End If
	
	afCreateSQL_Where_YosanGroup = xSql
End Function

Sub asCreateSQL_Where_YosanGroup(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xarrTemp
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, vintWorkIndex) <> "" Then
		xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, vintWorkIndex)), " ", ""), ",")
		xSql = ""
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K予算マスタ WITH(NOLOCK)"
		xSql = xSql & "  INNER"
		xSql = xSql & "   JOIN UM_K統計マスタ WITH(NOLOCK)"
		xSql = xSql & "     ON UM_K統計マスタ.仕入先CD = UM_K予算マスタ.仕入先CD"
		xSql = xSql & "    AND UM_K統計マスタ.予算コード = UM_K予算マスタ.予算コード"
		xSql = xSql & "  WHERE UM_K統計マスタ.仕入先CD = ?"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
		xSql = xSql & "    AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & "    AND UM_K予算マスタ.予算グループコード IN ("
		For xIdx = 0 To UBound(xarrTemp)
			If xIdx <> 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call rSqlControlInfo.AddCommonVarchar(xarrTemp(xIdx), 2)		'予算グループコード:Varchar(2)
		Next
		xSql = xSql & ")"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
