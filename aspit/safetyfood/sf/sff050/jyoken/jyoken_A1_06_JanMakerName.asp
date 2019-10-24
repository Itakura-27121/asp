<!-- Rev 13.9.26 jyoken_A1_06_JanMakerName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_JanMakerName
Dim xintInitJyoken_JanMakerNameKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_JanMakerName()
	afInitialize_Jyoken_JanMakerName = False
	'初期値をセット
	xstrInitJyoken_JanMakerName    = ""
	xintInitJyoken_JanMakerNameKbn = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_JanMakerName    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, 0)
		xintInitJyoken_JanMakerNameKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_JanMakerName = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_JanMakerName()
%>
<input type="text" name="txtJanMakerName" id="txtJanMakerName" value="" style="width:200px;">
<input type="checkbox" name="chkJanMakerNameKbn" id="chkJanMakerNameKbn" value="0"><label for="chkJanMakerNameKbn">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_JanMakerName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_JanMakerName() {
	$("#txtJanMakerName").val("<%= xstrInitJyoken_JanMakerName%>");
	$("#chkJanMakerNameKbn").attr("checked", <%If xintInitJyoken_JanMakerNameKbn = 0 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_JanMakerName() {
	$("#hidJanMakerName").val( $("#txtJanMakerName").val() );
	if (csFuncChkLength($("#txtJanMakerName")[0], 50) == false) { return false; }
	apInputJyokenCount += (($("#hidJanMakerName").val()=="") ? 0 : 1);
	// 区分
	$("#hidJanMakerNameKbn").val( "1" );
	if ($("#chkJanMakerNameKbn").attr("checked") == true) {
		$("#hidJanMakerNameKbn").val( $("#chkJanMakerNameKbn").val() );
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_JanMakerName()
%>
, hidJanMakerName : afAjaxSearch_EscapeSJIS($("#hidJanMakerName").val())
, hidJanMakerNameKbn : $("#hidJanMakerNameKbn").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_JanMakerName()
%>
<input type="hidden" id="hidJanMakerName"    name="hidJanMakerName"    value="">
<input type="hidden" id="hidJanMakerNameKbn" name="hidJanMakerNameKbn" value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_JanMakerName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, xIdx)
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME_KUBUN, xIdx) = "0" Then
				xStr = xStr & " (含まない)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("JANﾒｰｶｰ名", xStr)
		End If 
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_JanMakerNameに差し替え)
Function afCreateSQL_Where_JanMakerName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_JanMakerName = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, xWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME_KUBUN, xWorkIndex) = "0" Then
			xSql = xSql & " AND NOT EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT 'X'"
		xSql = xSql & "   FROM MNT_DFSメーカー"
		xSql = xSql & "  WHERE MNT_DFSメーカー.ﾒｰｶｰ名_検索用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, xWorkIndex) & "%'"
		xSql = xSql & "    AND TBL_検索対象.JANメーカーコード = MNT_DFSメーカー.JANメーカーコード"
		xSql = xSql & ") "
	End If
	
	afCreateSQL_Where_JanMakerName = xSql
End Function

Sub asCreateSQL_Where_JanMakerName(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, vintWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME_KUBUN, vintWorkIndex) = "0" Then
			xSql = xSql & " AND NOT EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM MNT_DFSメーカー WITH(NOLOCK)"
		xSql = xSql & "  WHERE MNT_DFSメーカー.ﾒｰｶｰ名_検索用 Like ?"
		xSql = xSql & "    AND MNT_DFSメーカー.JANメーカーコード = TBL_検索対象.JANメーカーコード"
		xSql = xSql & ") "
		Call rSqlControlInfo.AddCommonSql(xSql)
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKNAME, vintWorkIndex) & "%", 102)	'ﾒｰｶｰ名_検索用:Varchar(100)
	End If
	
End Sub
%>
