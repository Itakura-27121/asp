<!-- Rev 13.9.26 jyoken_A4_04_ShiireTanka.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShiireTanka_From
Dim xstrInitJyoken_ShiireTanka_To
Dim xintInitJyoken_ShiireTanka_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShiireTanka()
	afInitialize_Jyoken_ShiireTanka = False
	'初期値をセット
	xstrInitJyoken_ShiireTanka_From  = ""
	xstrInitJyoken_ShiireTanka_To    = ""
	xintInitJyoken_ShiireTanka_Kubun = P_CON_SEARCH_KUBUN_CODE_RANGE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_ShiireTanka_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_KUBUN, 0))
		xstrInitJyoken_ShiireTanka_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, 0)
		xstrInitJyoken_ShiireTanka_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ShiireTanka = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShiireTanka()
%>
<input type="text"  name="txtShiireTankaFrom"  id="txtShiireTankaFrom" maxlength="10" class="txtNum13">&nbsp;～&nbsp;
<input type="text"  name="txtShiireTankaTo"    id="txtShiireTankaTo"   maxlength="10" class="txtNum13">
<input type="radio" name="rdoShiireTankaKubun" id="rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"        ><label for="rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
<input type="radio" name="rdoShiireTankaKubun" id="rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  checked><label for="rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>" >範囲指定</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShiireTanka()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShiireTanka() {
	$("#txtShiireTankaFrom").val("<%= xstrInitJyoken_ShiireTanka_From%>");
	$("#txtShiireTankaTo").val("<%= xstrInitJyoken_ShiireTanka_To%>");
	$("#rdoShiireTankaKubun_<%= xintInitJyoken_ShiireTanka_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoShiireTankaKubun]").click(function(){
		
		switch ($(this).attr("id")) {
			case "rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
				$("#txtShiireTankaTo").attr("disabled", "true");
				$("#txtShiireTankaTo").addClass("txtDisabled");
				break;
			case "rdoShiireTankaKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtShiireTankaTo").removeAttr("disabled");
				$("#txtShiireTankaTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShiireTanka() {
	if ($("#txtShiireTankaFrom").length != 0) {
		$("#hidShiireTankaKubun").val( $("input[name=rdoShiireTankaKubun]:checked").val() );
		switch (parseInt($("#hidShiireTankaKubun").val())) {
			case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%> :
				if (csFuncIsNumeric2($("#txtShiireTankaFrom")[0], 7, 2) == false) { return false; }
				$("#hidShiireTankaFrom").val( $("#txtShiireTankaFrom").val() );
				apInputJyokenCount += (($("#hidShiireTankaFrom").val()=="") ? 0 : 1);
				break;
			case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
				if (csFuncIsNumeric2($("#txtShiireTankaFrom")[0], 7, 2) == false) { return false; }
				if (csFuncIsNumeric2($("#txtShiireTankaTo")[0], 7, 2) == false) { return false; }
				if (csFuncNumcompare($("#txtShiireTankaFrom")[0], $("#txtShiireTankaTo")[0]) == false) { return false; }
				$("#hidShiireTankaFrom").val( $("#txtShiireTankaFrom").val() );
				$("#hidShiireTankaTo"   ).val( $("#txtShiireTankaTo").val() );
				apInputJyokenCount += ((($("#hidShiireTankaFrom").val()=="") && ($("#hidShiireTankaTo").val()=="")) ? 0 : 1);
				break;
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
Sub asCreateHtml_AjaxPost_ShiireTanka()
%>
, hidShiireTankaFrom : $("#hidShiireTankaFrom").val()
, hidShiireTankaTo : $("#hidShiireTankaTo").val()
, hidShiireTankaKubun : $("#hidShiireTankaKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShiireTanka()
%>
<input type="hidden" id="hidShiireTankaFrom"  name="hidShiireTankaFrom"  value="">
<input type="hidden" id="hidShiireTankaTo"    name="hidShiireTankaTo"    value="">
<input type="hidden" id="hidShiireTankaKubun" name="hidShiireTankaKubun" value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShiireTanka()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xIdx)
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("仕入単価", xStr)
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShiireTankaに差し替え)
Function afCreateSQL_Where_ShiireTanka(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShiireTanka = ""
	
	'検索対象が"自会計"以外の場合は検索条件としない ←2012/11/01 コメントアウト
	'If Trim(CStr(Request("hidSearchTarget"))) <> "1" Then Exit Function
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS (SELECT 'X'"
				xSql = xSql & "               FROM UM_K商品マスタ仕入先別属性部"
				xSql = xSql & "              WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = " & Session("wk_ComCd")
				xSql = xSql & "                AND (   (    UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) & "'"
				xSql = xSql & "                        )"
				xSql = xSql & "                     OR (    UM_K商品マスタ仕入先別属性部.新_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) & "'"
				xSql = xSql & "                        )"
				xSql = xSql & "                    )"
				xSql = xSql & "                AND UM_K商品マスタ仕入先別属性部.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
				xSql = xSql & "                AND TBL_検索対象.JIコード = UM_K商品マスタ仕入先別属性部.JIコード"
				xSql = xSql & "            )"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS (SELECT 'X'"
				xSql = xSql & "               FROM UM_K商品マスタ仕入先別属性部"
				xSql = xSql & "              WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = " & Session("wk_ComCd")
				xSql = xSql & "                AND (   (    UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) <> "" Then
					xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) & "'"
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xWorkIndex) <> "" Then
					xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xWorkIndex) & "'"
				End If
				xSql = xSql & "                        )"
				xSql = xSql & "                     OR (    UM_K商品マスタ仕入先別属性部.新_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) <> "" Then
					xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, xWorkIndex) & "'"
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xWorkIndex) <> "" Then
					xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, xWorkIndex) & "'"
				End If
				xSql = xSql & "                        )"
				xSql = xSql & "                    )"
				xSql = xSql & "                AND UM_K商品マスタ仕入先別属性部.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
				xSql = xSql & "                AND TBL_検索対象.JIコード = UM_K商品マスタ仕入先別属性部.JIコード"
				xSql = xSql & "            )"
			End If
	End Select
	
	afCreateSQL_Where_ShiireTanka = xSql
End Function

Sub asCreateSQL_Where_ShiireTanka(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
 				xSql = xSql & "  WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = ?"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
				xSql = xSql & "    AND"
				xSql = xSql & " ("
				xSql = xSql & "   (    UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'旧_適用開始日:Varchar(8)
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 = ?"
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex), 9, 2)			'旧_バラ仕入単価:Numeric(9, 2)
				xSql = xSql & "   )"
				xSql = xSql & " OR "
				xSql = xSql & "   (    UM_K商品マスタ仕入先別属性部.新_適用開始日  <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 = ?"
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex), 9, 2)			'新_バラ仕入単価:Numeric(9, 2)
				xSql = xSql & "   )"
				xSql = xSql & " )"
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象.JIコード"
				xSql = xSql & ")"
				Call rSqlControlInfo.AddCommonSql(xSql)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, vintWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
				xSql = xSql & "  WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = ?"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
				xSql = xSql & " AND"
				xSql = xSql & " ("
				xSql = xSql & "   (     UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'旧_適用開始日:Varchar(8)
				xSql = xSql & "     AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex) <> "" Then
					xSql = xSql & " AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 >= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex), 9, 2)		'旧_バラ仕入単価:Numeric(9, 2)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, vintWorkIndex) <> "" Then
					xSql = xSql & " AND UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 <= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, vintWorkIndex), 9, 2)			'旧_バラ仕入単価:Numeric(9, 2)
				End If
				xSql = xSql & "   )"
				xSql = xSql & " OR "
				xSql = xSql & "   (     UM_K商品マスタ仕入先別属性部.新_適用開始日  <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex) <> "" Then
					xSql = xSql & " AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 >= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_FROM, vintWorkIndex), 9, 2)		'新_バラ仕入単価:Numeric(9, 2)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, vintWorkIndex) <> "" Then
					xSql = xSql & " AND UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 <= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRETANKA_TO, vintWorkIndex), 9, 2)			'新_バラ仕入単価:Numeric(9, 2)
				End If
				xSql = xSql & "   )"
				xSql = xSql & " )"
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
				xSql = xSql & "    AND TBL_検索対象.JIコード = UM_K商品マスタ仕入先別属性部.JIコード"
				xSql = xSql & ")"
				Call rSqlControlInfo.AddCommonSql(xSql)
			End If
	End Select
	
End Sub
%>
