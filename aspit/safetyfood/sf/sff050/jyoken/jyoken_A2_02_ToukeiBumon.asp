<!-- Rev 16.2.5 jyoken_A2_02_ToukeiBumon.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ToukeiBumon
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ToukeiBumon()
	afInitialize_Jyoken_ToukeiBumon = False
	'初期値をセット
	xstrInitJyoken_ToukeiBumon = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ToukeiBumon = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ToukeiBumon = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ToukeiBumon()
%>
<select name="selToukeiBumon" id="selToukeiBumon" style="width:100px;">
	<option value="" selected></option>
	<option value="0">容器</option>
	<option value="1">非食品</option>
	<option value="2">加食</option>
	<option value="3">酒類</option>
	<option value="4">麦酒</option>
	<option value="5">チルド</option>
	<option value="6">冷食</option>
	<option value="7">菓子</option>
	<option value="8">冷菓</option>
    <option value="9">ビアテイスト</option>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ToukeiBumon()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ToukeiBumon() {
	$("#selToukeiBumon").val("<%= xstrInitJyoken_ToukeiBumon%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ToukeiBumon() {
	$("#hidToukeiBumon").val( $("#selToukeiBumon").val() );
	apInputJyokenCount += (($("#hidToukeiBumon").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ToukeiBumon()
%>
, hidToukeiBumon : $("#hidToukeiBumon").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ToukeiBumon()
%>
<input type="hidden" id="hidToukeiBumon" name="hidToukeiBumon" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ToukeiBumon()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case Trim(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, xIdx))
			Case "0" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "容器")
			Case "1" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "非食品")
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "加食")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "酒類")
			Case "4" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "麦酒")
			Case "5" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "チルド")
			Case "6" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "冷食")
			Case "7" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "菓子")
			Case "8" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "冷菓")
            Case "9" : Call asCreateHtml_JyokenDisplay_Common("統計部門", "ビアテイスト")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ToukeiBumonに差し替え)
Function afCreateSQL_Where_ToukeiBumon(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ToukeiBumon = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND EXISTS (SELECT 'X'"
		xSql = xSql & "               FROM UM_K統計マスタ"
		xSql = xSql & "              WHERE UM_K統計マスタ.仕入先CD = " & Session("wk_ComCD")
		xSql = xSql & "                AND UM_K統計マスタ.統計部門 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, xWorkIndex) & "'"
		xSql = xSql & "                AND TBL_検索対象.統計コード = UM_K統計マスタ.統計コード"
		xSql = xSql & "            ) "
	End If
	
	afCreateSQL_Where_ToukeiBumon = xSql
End Function

Sub asCreateSQL_Where_ToukeiBumon(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, vintWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K統計マスタ"
		xSql = xSql & "  WHERE UM_K統計マスタ.仕入先CD = ?"
		xSql = xSql & "    AND UM_K統計マスタ.統計部門 = ?"
		xSql = xSql & "    AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & ") "
		Call rSqlControlInfo.AddCommonSql(xSql)
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)												'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEIBUMON, vintWorkIndex), 1)	'統計部門:Varchar(1)
	End If
	
End Sub
%>
