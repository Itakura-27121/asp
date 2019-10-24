<!-- Rev 13.9.26 jyoken_A3_05_Irisu.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Irisu_From
Dim xstrInitJyoken_Irisu_To
Dim xintInitJyoken_Irisu_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Irisu()
	afInitialize_Jyoken_Irisu = False
	'初期値をセット
	xstrInitJyoken_Irisu_From  = ""
	xstrInitJyoken_Irisu_To    = ""
	xintInitJyoken_Irisu_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_Irisu_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_KUBUN, 0))
		xstrInitJyoken_Irisu_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, 0)
		xstrInitJyoken_Irisu_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_Irisu = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Irisu()
%>
<input type="text"  name="txtIrisuFrom"  id="txtIrisuFrom" maxlength="4" class="txtNum13">&nbsp;～&nbsp;
<input type="text"  name="txtIrisuTo"    id="txtIrisuTo"   maxlength="4" class="txtNum13">
<input type="radio" name="rdoIrisuKubun" id="rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
<input type="radio" name="rdoIrisuKubun" id="rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>" >範囲指定</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Irisu()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Irisu() {
	$("#txtIrisuFrom").val("<%= xstrInitJyoken_Irisu_From%>");
	$("#txtIrisuTo").val("<%= xstrInitJyoken_Irisu_To%>");
	$("#rdoIrisuKubun_<%= xintInitJyoken_Irisu_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoIrisuKubun]").click(function(){
		
		switch ($(this).attr("id")) {
			case "rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
				$("#txtIrisuTo").attr("disabled", "true");
				$("#txtIrisuTo").addClass("txtDisabled");
				break;
			case "rdoIrisuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtIrisuTo").removeAttr("disabled");
				$("#txtIrisuTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Irisu() {
	$("#hidIrisuKubun").val( $("input[name=rdoIrisuKubun]:checked").val() );
	switch (parseInt($("#hidIrisuKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%> :
			if (csFuncIsNumeric2($("#txtIrisuFrom")[0], 4, 0) == false) { return false; }
			$("#hidIrisuFrom").val( $("#txtIrisuFrom").val() );
			apInputJyokenCount += (($("#hidIrisuFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
			if (csFuncIsNumeric2($("#txtIrisuFrom")[0], 4, 0) == false) { return false; }
			if (csFuncIsNumeric2($("#txtIrisuTo")[0], 4, 0) == false) { return false; }
			if (csFuncNumcompare($("#txtIrisuFrom")[0], $("#txtIrisuTo")[0]) == false) { return false; }
			$("#hidIrisuFrom").val( $("#txtIrisuFrom").val() );
			$("#hidIrisuTo"   ).val( $("#txtIrisuTo").val() );
			apInputJyokenCount += ((($("#hidIrisuFrom").val()=="") && ($("#hidIrisuTo").val()=="")) ? 0 : 1);
			break;
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Irisu()
%>
, hidIrisuFrom : $("#hidIrisuFrom").val()
, hidIrisuTo : $("#hidIrisuTo").val()
, hidIrisuKubun : $("#hidIrisuKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Irisu()
%>
<input type="hidden" id="hidIrisuFrom"  name="hidIrisuFrom"  value="">
<input type="hidden" id="hidIrisuTo"    name="hidIrisuTo"    value="">
<input type="hidden" id="hidIrisuKubun" name="hidIrisuKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Irisu()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xIdx)
					Call asCreateHtml_JyokenDisplay_Common("入数", xStr)
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, xIdx)
					Call asCreateHtml_JyokenDisplay_Common("入数", xStr)
				End If
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Irisuに差し替え)
Function afCreateSQL_Where_Irisu(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Irisu = ""
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.入数 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xWorkIndex) & "'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.入数 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, xWorkIndex) & "'"
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.入数 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, xWorkIndex) & "'"
			End If
	End Select
	afCreateSQL_Where_Irisu = xSql
End Function

Sub asCreateSQL_Where_Irisu(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.入数 = ?")
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, vintWorkIndex), 4, 0)	'入数:Numeric(4, 0)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.入数 >= ?")
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_FROM, vintWorkIndex), 4, 0)	'入数:Numeric(4, 0)
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.入数 <= ?")
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_IRISU_TO, vintWorkIndex), 4, 0)	'入数:Numeric(4, 0)
			End If
	End Select
	
End Sub
%>
