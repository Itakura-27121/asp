<!-- Rev 13.9.26 jyoken_A3_02_Youryo.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Youryo_From
Dim xstrInitJyoken_Youryo_To
Dim xintInitJyoken_Youryo_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Youryo()
	afInitialize_Jyoken_Youryo = False
	'初期値をセット
	xstrInitJyoken_Youryo_From  = ""
	xstrInitJyoken_Youryo_To    = ""
	xintInitJyoken_Youryo_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_Youryo_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_KUBUN, 0))
		xstrInitJyoken_Youryo_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, 0)
		xstrInitJyoken_Youryo_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_Youryo = True
End Function
%>



<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Youryo()
%>
<input type="text"  name="txtYouryoFrom"  id="txtYouryoFrom" maxlength="12" class="txtNum13">&nbsp;～&nbsp;
<input type="text"  name="txtYouryoTo"    id="txtYouryoTo"   maxlength="12" class="txtNum13">
<input type="radio" name="rdoYouryoKubun" id="rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
<input type="radio" name="rdoYouryoKubun" id="rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>" >範囲指定</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Youryo()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Youryo() {
	$("#txtYouryoFrom").val("<%= xstrInitJyoken_Youryo_From%>");
	$("#txtYouryoTo").val("<%= xstrInitJyoken_Youryo_To%>");
	$("#rdoYouryoKubun_<%= xintInitJyoken_Youryo_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoYouryoKubun]").click(function(){
		
		switch ($(this).attr("id")) {
			case "rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
				$("#txtYouryoTo").attr("disabled", "true");
				$("#txtYouryoTo").addClass("txtDisabled");
				break;
			case "rdoYouryoKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtYouryoTo").removeAttr("disabled");
				$("#txtYouryoTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Youryo() {
	$("#hidYouryoKubun").val( $("input[name=rdoYouryoKubun]:checked").val() );
	switch (parseInt($("#hidYouryoKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%> :
			if (csFuncIsNumeric2($("#txtYouryoFrom")[0], 8, 3) == false) { return false; }
			$("#hidYouryoFrom").val( $("#txtYouryoFrom").val() );
			apInputJyokenCount += (($("#hidYouryoFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
			if (csFuncIsNumeric2($("#txtYouryoFrom")[0], 8, 3) == false) { return false; }
			if (csFuncIsNumeric2($("#txtYouryoTo")[0], 8, 3) == false) { return false; }
			if (csFuncNumcompare($("#txtYouryoFrom")[0], $("#txtYouryoTo")[0]) == false) { return false; }
			$("#hidYouryoFrom").val( $("#txtYouryoFrom").val() );
			$("#hidYouryoTo"   ).val( $("#txtYouryoTo").val() );
			apInputJyokenCount += ((($("#hidYouryoFrom").val()=="") && ($("#hidYouryoTo").val()=="")) ? 0 : 1);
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
Sub asCreateHtml_AjaxPost_Youryo()
%>
, hidYouryoFrom : $("#hidYouryoFrom").val()
, hidYouryoTo : $("#hidYouryoTo").val()
, hidYouryoKubun : $("#hidYouryoKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Youryo()
%>
<input type="hidden" id="hidYouryoFrom"  name="hidYouryoFrom"  value="">
<input type="hidden" id="hidYouryoTo"    name="hidYouryoTo"    value="">
<input type="hidden" id="hidYouryoKubun" name="hidYouryoKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Youryo()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xIdx)
					Call asCreateHtml_JyokenDisplay_Common("容量", xStr)
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, xIdx)
					Call asCreateHtml_JyokenDisplay_Common("容量", xStr)
				End If
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Youryoに差し替え)
Function afCreateSQL_Where_Youryo(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Youryo = ""
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.内容量 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xWorkIndex) & "'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.内容量 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, xWorkIndex) & "'"
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象.内容量 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, xWorkIndex) & "'"
			End If
	End Select
	
	afCreateSQL_Where_Youryo = xSql
End Function

Sub asCreateSQL_Where_Youryo(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.内容量 = ?")
				Call rSqlControlInfo.AddCommonMoney(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, vintWorkIndex))	'内容量:Money
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.内容量 >= ?")
				Call rSqlControlInfo.AddCommonMoney(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_FROM, vintWorkIndex))	'内容量:Money
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.内容量 <= ?")
				Call rSqlControlInfo.AddCommonMoney(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOURYO_TO, vintWorkIndex))	'内容量:Money
			End If
	End Select
	
End Sub
%>
