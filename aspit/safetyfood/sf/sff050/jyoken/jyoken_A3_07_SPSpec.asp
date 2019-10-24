<!-- Rev 16.11.16 jyoken_SPSpec.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_SPSpecCnt
Dim xarrInitJyoken_SPSpecTbl()
Dim xintInitJyoken_SPSpecKubun

'SPスペック情報保持配列
' 列0 : SPスペックCD
' 列1 : SPスペック名称
Dim apintSPSpecCnt
Dim aparrSPSpecTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_SPSpec()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_SPSpec = False
	'初期値をセット
	xintInitJyoken_SPSpecCnt = 0
	xintInitJyoken_SPSpecKubun = P_CON_SEARCH_KUBUN_TEXT_AND
	'初期条件が存在する場合セット
	Set xParameterList = New ParameterList
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_SPSpecKubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SPSPEC_KUBUN, 0))
		'リストを取得
		Dim xIdx
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [SPスペックコード]"
		xSql = xSql & " FROM [WM_DFS検索条件_SPスペック] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [検索ID] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)									'SESSIONID:Varchar(20)
		Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)							'作成日時:Varchar(19)
		Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, 0), 3, 0)		'検索ID:Numeric(3, 0)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintInitJyoken_SPSpecCnt, xarrInitJyoken_SPSpecTbl, _
					"afInitialize_Jyoken_SPSpec(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Exit Function
		End Select
	End If
	'SPスペック情報取得
	xParameterList.Clear
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [SPスペックCD]"
	xSql = xSql & ",[SPスペック名称]"
	xSql = xSql & " FROM [UM_KSPスペック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [表示順],[SPスペックCD]"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintSPSpecCnt, aparrSPSpecTbl, "afInitialize_Jyoken_SPSpec(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_SPSpec = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_SPSpec()
	Dim xIdx
%>
<select size="4" name="selSPSpec" id="selSPSpec" class="MultipleSelectBox" onchange="afOnClickSelSPSpec(this.value);" multiple>
	<%
	If apintSPSpecCnt > 0 Then
		For xIdx = 0 To UBound(aparrSPSpecTbl, 2)
	%>
	<option value="<%= aparrSPSpecTbl(0, xIdx)%>"><%= aparrSPSpecTbl(1, xIdx)%></option>
	<%
		Next
	End If
	%>
</select>
<input type="radio" name="rdoSPSpecKubun" id="rdoSPSpecKubun_<%= P_CON_SEARCH_KUBUN_TEXT_AND%>" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>" checked><label for="rdoSPSpecKubun_<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">AND</label>
<input type="radio" name="rdoSPSpecKubun" id="rdoSPSpecKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"  value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"         ><label for="rdoSPSpecKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">OR</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_SPSpec()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_SPSpec() {
	$("#rdoSPSpecKubun_<%= xintInitJyoken_SPSpecKubun%>").attr("checked", true);
	<%
	If xintInitJyoken_SPSpecCnt > 0 Then
		For xIdx = 0 To UBound(xarrInitJyoken_SPSpecTbl, 2)
	%>
	$('#selSPSpec option[value="<%= xarrInitJyoken_SPSpecTbl(0, xIdx)%>"]').attr("selected", true);
	<%
		Next
	End If
	%>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_SPSpec() {
	if ($("#selSPSpec").length != 0) {
		$("#hidSPSpec").val( $("#selSPSpec").val() );
		$("#hidSPSpecKubun").val( $("input[name=rdoSPSpecKubun]:checked").val() );
		apInputJyokenCount += (($("#hidSPSpec").val()=="") ? 0 : 1);
	}
}
// クリックで選択、未選択を切替
var apArraySelectedSP = new Array()
function afOnClickSelSPSpec(xValue) {
	// ユーザ要望によりコメントアウト
	/*
	if (xValue == "") {
		// リセット押下時
		apArraySelectedSP.length = 0;
	} else {
		// 要素クリック時
		for (var val in $("#selSPSpec").val()) {
			var i = $.inArray($("#selSPSpec").val()[val], apArraySelectedSP);
			if (i == -1) {
				// 未選択なので選択値配列に追加
				apArraySelectedSP.push($("#selSPSpec").val()[val]);
			} else {
				// 選択済みなので選択解除
				apArraySelectedSP.splice(i, 1);
			}
		}
		// セレクトボックスの選択状態を変更
		$("#selSPSpec").val(apArraySelectedSP);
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
Sub asCreateHtml_AjaxPost_SPSpec()
%>
, hidSPSpec : $("#hidSPSpec").val()
, hidSPSpecKubun : $("#hidSPSpecKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_SPSpec()
%>
<input type="hidden" id="hidSPSpec"      name="hidSPSpec"      value="">
<input type="hidden" id="hidSPSpecKubun" name="hidSPSpecKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_SPSpec()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_SPSpec(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xParameterList.Clear
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [SPスペック名称]"
		xSql = xSql & " FROM [UM_KSPスペック] WITH(NOLOCK)"
		xSql = xSql & " WHERE [仕入先CD] = ?"
		xSql = xSql & " AND EXISTS"
		xSql = xSql & "(SELECT *"
		xSql = xSql & " FROM [WM_DFS検索条件_SPスペック] WITH(NOLOCK)"
		xSql = xSql & " WHERE [WM_DFS検索条件_SPスペック].[SPスペックコード] = [UM_KSPスペック].[SPスペックCD]"
		xSql = xSql & " AND [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [検索ID] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)								'仕入先CD:Numeric(8, 0)
		Call xParameterList.AddVarchar(Session.SessionID, 20)									'SESSIONID:Varchar(20)
		Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)							'作成日時:Varchar(19)
		Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx), 3, 0)	'検索ID:Numeric(3, 0)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_SPSpec(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
				For xJdx = 0 To UBound(xTempTbl, 2)
					If xJdx <> 0 Then
						xStr = xStr & ", "
					End If
					xStr = xStr & xTempTbl(0, xJdx)
				Next
				Call asCreateHtml_JyokenDisplay_Common("ＳＰスペック", xStr)
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_SPSpecに差し替え)
Function afCreateSQL_Where_SPSpec(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xIdx
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xSPSpecCsv
	
	afCreateSQL_Where_SPSpec = ""
	
	'選択したSPスペックの一覧を取得
	xSql = ""
	xSql = xSql & "SELECT SPスペックコード"
	xSql = xSql & "  FROM WM_DFS検索条件_SPスペック"
	xSql = xSql & " WHERE WM_DFS検索条件_SPスペック.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索条件_SPスペック.作成日時  = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索条件_SPスペック.検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xWorkIndex)
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCreateSQL_Where_SPSpec(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			xSPSpecCsv = ""
			For xIdx = 0 To UBound(xTempTbl, 2)
				If xIdx <> 0 Then
					xSPSpecCsv = xSPSpecCsv & ","
				End If
				xSPSpecCsv = xSPSpecCsv & "'" & xTempTbl(0, xIdx) & "'"
			Next
	End Select
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SPSPEC_KUBUN, 0))
		Case P_CON_SEARCH_KUBUN_TEXT_OR
			xSql = xSql & " AND TBL_検索対象.JIコード IN (SELECT JIコード"
			xSql = xSql & "                                 FROM UM_K商品マスタSPスペック属性部"
			xSql = xSql & "                                WHERE 仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "                                  AND SPスペックコード IN (" & xSPSpecCsv & ")"
			xSql = xSql & "                              )"
		Case P_CON_SEARCH_KUBUN_TEXT_AND
			xSql = xSql & " AND TBL_検索対象.JIコード IN (SELECT JIコード"
			xSql = xSql & "                                 FROM UM_K商品マスタSPスペック属性部"
			xSql = xSql & "                                WHERE 仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "                                  AND SPスペックコード IN (" & xSPSpecCsv & ")"
			xSql = xSql & "                                GROUP BY JIコード"
			xSql = xSql & "                               HAVING COUNT(*) = " & xTempCnt
			xSql = xSql & "                              )"
	End Select
	
	afCreateSQL_Where_SPSpec = xSql
End Function

Sub asCreateSQL_Where_SPSpec(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	xSql = ""
	
	'選択したSPスペックの一覧を取得
	Set xParameterList = New ParameterList
	xSql = xSql & "SELECT SPスペックコード"
	xSql = xSql & "  FROM WM_DFS検索条件_SPスペック WITH(NOLOCK)"
	xSql = xSql & " WHERE WM_DFS検索条件_SPスペック.SESSIONID = ?"
	xSql = xSql & "   AND WM_DFS検索条件_SPスペック.作成日時  = ?"
	xSql = xSql & "   AND WM_DFS検索条件_SPスペック.検索ID    = ?"
	Call xParameterList.AddVarchar(vstrSessionId, 20)												'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(vstrWorkDateTime, 19)											'作成日時:Varchar(19)
	Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, vintWorkIndex), 3, 0)	'検索ID:Numeric(3, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateSQL_Where_SPSpec(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCreateSQL_Where_SPSpec(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Set xParameterList = Nothing
			Exit Sub
		Case SQL_DATA_NONE
			Set xParameterList = Nothing
			Exit Sub
		Case SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SPSPEC_KUBUN, 0))
		Case P_CON_SEARCH_KUBUN_TEXT_OR
			xSql = xSql & " AND TBL_検索対象.JIコード IN "
			xSql = xSql & "(SELECT JIコード"
			xSql = xSql & " FROM UM_K商品マスタSPスペック属性部 WITH(NOLOCK)"
			xSql = xSql & " WHERE 仕入先CD = ?"
			Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
			xSql = xSql & " AND SPスペックコード IN "
			xSql = xSql & "("
			For xIdx = 0 To UBound(xTempTbl, 2)
				If xIdx <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call rSqlControlInfo.AddCommonVarchar(xTempTbl(0, xIdx), 5)		'SPスペックコード:Varchar(5)
			Next
			xSql = xSql & ")"
			xSql = xSql & ")"
			Call rSqlControlInfo.AddCommonSql(xSql)
		Case P_CON_SEARCH_KUBUN_TEXT_AND
			xSql = xSql & " AND TBL_検索対象.JIコード IN "
			xSql = xSql & "(SELECT JIコード"
			xSql = xSql & " FROM UM_K商品マスタSPスペック属性部 WITH(NOLOCK)"
			xSql = xSql & " WHERE 仕入先CD = ?"
			Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
			xSql = xSql & " AND SPスペックコード IN "
			xSql = xSql & "("
			For xIdx = 0 To UBound(xTempTbl, 2)
				If xIdx <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call rSqlControlInfo.AddCommonVarchar(xTempTbl(0, xIdx), 5)		'SPスペックコード:Varchar(5)
			Next
			xSql = xSql & ")"
			xSql = xSql & " GROUP BY JIコード"
			xSql = xSql & " HAVING COUNT(*) = " & xTempCnt
			xSql = xSql & ")"
			Call rSqlControlInfo.AddCommonSql(xSql)
	End Select
	
End Sub
%>
