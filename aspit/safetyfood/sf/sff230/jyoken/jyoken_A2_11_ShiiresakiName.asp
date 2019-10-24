<!-- Rev12.11.6 jyoken_A2_11_ShiiresakiName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShiiresakiName
Dim xintInitJyoken_ShiiresakiKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShiiresakiName()
	afInitialize_Jyoken_ShiiresakiName = False
	'初期値をセット
	xstrInitJyoken_ShiiresakiName = ""
	xintInitJyoken_ShiiresakiKbn  = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShiiresakiName = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, 0)
		xintInitJyoken_ShiiresakiKbn  = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKI_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_ShiiresakiName = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShiiresakiName()
%>
<input type="text" name="txtShiiresakiName" id="txtShiiresakiName" maxlength="50" style="width:200px;">
<input type="checkbox" name="chkShiiresakiKbn" id="chkShiiresakiKbn" value="0"><label for="chkShiiresakiKbn">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShiiresakiName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShiiresakiName() {
	$("#txtShiiresakiName").val("<%= xstrInitJyoken_ShiiresakiName%>");
	$("#chkShiiresakiKbn").attr("checked", <%If xintInitJyoken_ShiiresakiKbn = 0 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShiiresakiName() {
	if ($("#txtShiiresakiName").length != 0) {		
		if (cfValidateZenkakuLength_ById("txtShiiresakiName", 50) == false) { return false; }
		$("#hidShiiresakiName").val( $("#txtShiiresakiName").val() );
		apInputJyokenCount += (($("#hidShiiresakiName").val()=="") ? 0 : 1);
		// 区分
		$("#hidShiiresakiKbn").val( "1" );
		if ($("#chkShiiresakiKbn").attr("checked") == true) {
			$("#hidShiiresakiKbn").val( $("#chkShiiresakiKbn").val() );
		}
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShiiresakiName()
%>
, hidShiiresakiName : afAjaxSearch_EscapeSJIS($("#hidShiiresakiName").val())
, hidShiiresakiKbn : $("#hidShiiresakiKbn").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShiiresakiName()
%>
<input type="hidden" id="hidShiiresakiName" name="hidShiiresakiName" value="">
<input type="hidden" id="hidShiiresakiKbn"  name="hidShiiresakiKbn"  value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShiiresakiName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xIdx)
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKI_KUBUN, xIdx) = "0" Then
				xStr = xStr & "(含まない)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("仕入先名", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_ShiiresakiName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShiiresakiName = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKI_KUBUN, xWorkIndex) = "0" Then
			xSql = xSql & " AND NOT "
		Else
			xSql = xSql & " AND "
		End If
		xSql = xSql & " TBL_検索対象_M.仕入先表示名称 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xWorkIndex) & "%'"
	End If
	
	afCreateSQL_Where_ShiiresakiName = xSql
End Function
%>
