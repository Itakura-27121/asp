<!-- Rev 13.9.26 jyoken_C2_02_Genzairyo.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Genzairyo
Dim xintInitJyoken_GenzairyoKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Genzairyo()
	afInitialize_Jyoken_Genzairyo = False
	'初期値をセット
	xstrInitJyoken_Genzairyo    = ""
	xintInitJyoken_GenzairyoKbn = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_Genzairyo    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, 0)
		xintInitJyoken_GenzairyoKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_Genzairyo = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Genzairyo()
%>
<input type="text"     name="txtGenzairyo" id="txtGenzairyo" maxlength="100" style="width:300px;">
<input type="checkbox" name="chkGenzairyo" id="chkGenzairyo" value="1"><label for="chkGenzairyo">商品名を含む</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Genzairyo()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Genzairyo() {
	$("#txtGenzairyo").val("<%= xstrInitJyoken_Genzairyo%>");
	$("#chkGenzairyo").attr("checked", <%If xintInitJyoken_GenzairyoKbn = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Genzairyo() {
	if (csFuncChkLength($("#txtGenzairyo")[0], 100) == false) { return false; }
	$("#hidGenzairyo").val( $("#txtGenzairyo").val() );
	$("#hidGenzairyoFlag").val( "0" );
	if ($("#chkGenzairyo").attr("checked") == true) {
		$("#hidGenzairyoFlag").val( $("#chkGenzairyo").val() );
	}
	apInputJyokenCount += (($("#hidGenzairyo").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Genzairyo()
%>
, hidGenzairyo : afAjaxSearch_EscapeSJIS($("#hidGenzairyo").val())
, hidGenzairyoFlag : $("#hidGenzairyoFlag").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Genzairyo()
%>
<input type="hidden" id="hidGenzairyo"     name="hidGenzairyo"     value="">
<input type="hidden" id="hidGenzairyoFlag" name="hidGenzairyoFlag" value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Genzairyo()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xIdx) <> "") Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xIdx)
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO_FLAG, xIdx) = "1" Then
				xStr = xStr & " (商品名を含む)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("原材料", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Genzairyoに差し替え)
Function afCreateSQL_Where_Genzairyo(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Genzairyo = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO_FLAG, xWorkIndex) = "1" Then
			xSql = xSql & " AND (   TBL_検索対象.原材料 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xWorkIndex) & "%'"
			xSql = xSql & "      OR TBL_検索対象.商品名称_検索用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xWorkIndex) & "%'"
			xSql = xSql & "     )"
		Else
			xSql = xSql & " AND TBL_検索対象.原材料 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, xWorkIndex) & "%'"
		End If
	End If
	
	afCreateSQL_Where_Genzairyo = xSql
End Function

Sub asCreateSQL_Where_Genzairyo(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, vintWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO_FLAG, vintWorkIndex) = "1" Then
			xSql = xSql & " AND (   TBL_検索対象.原材料 Like ?"
			xSql = xSql & "      OR TBL_検索対象.商品名称_検索用 Like ?"
			xSql = xSql & "     )"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, vintWorkIndex) & "%", 3002)	'原材料:Varchar(3000)
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, vintWorkIndex) & "%", 302)	'商品名称_検索用:Varchar(300)
		Else
			xSql = xSql & " AND TBL_検索対象.原材料 Like ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYO, vintWorkIndex) & "%", 3002)	'原材料:Varchar(3000)
		End If
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
