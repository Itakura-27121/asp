<!-- Rev 20.7.31 jyoken_A3_11_KibouKouriKakaku.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A3_11_KibouKouriKakaku.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KibouKouriKakaku_From
Dim xstrInitJyoken_KibouKouriKakaku_To
Dim xintInitJyoken_KibouKouriKakaku_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KibouKouriKakaku()
	afInitialize_Jyoken_KibouKouriKakaku = False
	'初期値をセット
	xstrInitJyoken_KibouKouriKakaku_From  = ""
	xstrInitJyoken_KibouKouriKakaku_To    = ""
	xintInitJyoken_KibouKouriKakaku_Kubun = P_CON_SEARCH_KUBUN_CODE_RANGE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_KibouKouriKakaku_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_KUBUN, 0))
		xstrInitJyoken_KibouKouriKakaku_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, 0)
		xstrInitJyoken_KibouKouriKakaku_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_KibouKouriKakaku = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KibouKouriKakaku()
%>
<input type="text"  name="txtKibouKouriKakakuFrom"  id="txtKibouKouriKakakuFrom" maxlength="10" class="txtNum13">&nbsp;～&nbsp;
<input type="text"  name="txtKibouKouriKakakuTo"    id="txtKibouKouriKakakuTo"   maxlength="10" class="txtNum13">
<input type="radio" name="rdoKibouKouriKakakuKubun" id="rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"        ><label for="rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
<input type="radio" name="rdoKibouKouriKakakuKubun" id="rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  checked><label for="rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>" >範囲指定</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KibouKouriKakaku()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KibouKouriKakaku() {
	$("#txtKibouKouriKakakuFrom").val("<%= xstrInitJyoken_KibouKouriKakaku_From%>");
	$("#txtKibouKouriKakakuTo").val("<%= xstrInitJyoken_KibouKouriKakaku_To%>");
	$("#rdoKibouKouriKakakuKubun_<%= xintInitJyoken_KibouKouriKakaku_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoKibouKouriKakakuKubun]").click(function(){
		
		switch ($(this).attr("id")) {
			case "rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
				$("#txtKibouKouriKakakuTo").attr("disabled", "true");
				$("#txtKibouKouriKakakuTo").addClass("txtDisabled");
				break;
			case "rdoKibouKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtKibouKouriKakakuTo").removeAttr("disabled");
				$("#txtKibouKouriKakakuTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KibouKouriKakaku() {
	if ($("#txtKibouKouriKakakuFrom").length != 0) {
		$("#hidKibouKouriKakakuKubun").val( $("input[name=rdoKibouKouriKakakuKubun]:checked").val() );
		switch (parseInt($("#hidKibouKouriKakakuKubun").val())) {
			case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%> :
				if (csFuncIsNumeric2($("#txtKibouKouriKakakuFrom")[0], 7, 2) == false) { return false; }
				$("#hidKibouKouriKakakuFrom").val( $("#txtKibouKouriKakakuFrom").val() );
				apInputJyokenCount += (($("#hidKibouKouriKakakuFrom").val()=="") ? 0 : 1);
				break;
			case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
				if (csFuncIsNumeric2($("#txtKibouKouriKakakuFrom")[0], 7, 2) == false) { return false; }
				if (csFuncIsNumeric2($("#txtKibouKouriKakakuTo")[0], 7, 2) == false) { return false; }
				if (csFuncNumcompare($("#txtKibouKouriKakakuFrom")[0], $("#txtKibouKouriKakakuTo")[0]) == false) { return false; }
				$("#hidKibouKouriKakakuFrom").val( $("#txtKibouKouriKakakuFrom").val() );
				$("#hidKibouKouriKakakuTo"   ).val( $("#txtKibouKouriKakakuTo").val() );
				apInputJyokenCount += ((($("#hidKibouKouriKakakuFrom").val()=="") && ($("#hidKibouKouriKakakuTo").val()=="")) ? 0 : 1);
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
Sub asCreateHtml_AjaxPost_KibouKouriKakaku()
%>
, hidKibouKouriKakakuFrom : $("#hidKibouKouriKakakuFrom").val()
, hidKibouKouriKakakuTo : $("#hidKibouKouriKakakuTo").val()
, hidKibouKouriKakakuKubun : $("#hidKibouKouriKakakuKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KibouKouriKakaku()
%>
<input type="hidden" id="hidKibouKouriKakakuFrom"  name="hidKibouKouriKakakuFrom"  value="">
<input type="hidden" id="hidKibouKouriKakakuTo"    name="hidKibouKouriKakakuTo"    value="">
<input type="hidden" id="hidKibouKouriKakakuKubun" name="hidKibouKouriKakakuKubun" value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KibouKouriKakaku()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xIdx)
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("希望小売価格", xStr)
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KibouKouriKakakuに差し替え)
Function afCreateSQL_Where_KibouKouriKakaku(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_KibouKouriKakaku = ""
	
	'検索対象が"自会計"以外の場合は検索条件としない ←2012/11/01 コメントアウト
	'If Trim(CStr(Request("hidSearchTarget"))) <> "1" Then Exit Function
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "     (SELECT 'X'"
				xSql = xSql & "        FROM UM_K商品マスタ基本属性部"
				xSql = xSql & "       WHERE UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
				xSql = xSql & "         AND UM_K商品マスタ基本属性部.グループコード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, xWorkIndex) & "'"
				xSql = xSql & "         AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象.JIコード"
				xSql = xSql & "         AND (   (    UM_K商品マスタ基本属性部.新メーカー希望小売価格適用開始日 <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                  AND UM_K商品マスタ基本属性部.新メーカー希望小売バラ価格 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) & "'"
				xSql = xSql & "                 )"
				xSql = xSql & "              OR (    UM_K商品マスタ基本属性部.新メーカー希望小売価格適用開始日 > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				xSql = xSql & "                  AND UM_K商品マスタ基本属性部.旧メーカー希望小売バラ価格 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) & "'"
				xSql = xSql & "                 )"
				xSql = xSql & "             )"
				xSql = xSql & "     )"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "     (SELECT 'X'"
				xSql = xSql & "        FROM UM_K商品マスタ基本属性部"
				xSql = xSql & "       WHERE UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
				xSql = xSql & "         AND UM_K商品マスタ基本属性部.グループコード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, xWorkIndex) & "'"
				xSql = xSql & "         AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象.JIコード"
				xSql = xSql & "         AND (   (    UM_K商品マスタ基本属性部.新メーカー希望小売価格適用開始日 <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) <> "" Then
					xSql = xSql & "              AND UM_K商品マスタ基本属性部.新メーカー希望小売バラ価格 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) & "'"
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xWorkIndex) <> "" Then
					xSql = xSql & "              AND UM_K商品マスタ基本属性部.新メーカー希望小売バラ価格 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xWorkIndex) & "'"
				End If
				xSql = xSql & "                 )"
				xSql = xSql & "              OR (    UM_K商品マスタ基本属性部.新メーカー希望小売価格適用開始日 > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) <> "" Then
					xSql = xSql & "              AND UM_K商品マスタ基本属性部.旧メーカー希望小売バラ価格 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, xWorkIndex) & "'"
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xWorkIndex) <> "" Then
					xSql = xSql & "              AND UM_K商品マスタ基本属性部.旧メーカー希望小売バラ価格 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, xWorkIndex) & "'"
				End If
				xSql = xSql & "                 )"
				xSql = xSql & "             )"
				xSql = xSql & "     )"
			End If
	End Select
	
	afCreateSQL_Where_KibouKouriKakaku = xSql
End Function

Sub asCreateSQL_Where_KibouKouriKakaku(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex) <> "") Then
				xSql = xSql & " AND ("
				xSql = xSql & "     ( TBL_検索対象.新メーカー希望小売価格適用開始日 <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新メーカー希望小売価格適用開始日:Varchar(8)
				xSql = xSql & "   AND TBL_検索対象.新メーカー希望小売価格 = ?"
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex), 9, 2)		'新メーカー希望小売価格:Numeric(9, 2)
				xSql = xSql & "     )"
				xSql = xSql & "  OR ( TBL_検索対象.新メーカー希望小売価格適用開始日 > ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新メーカー希望小売価格適用開始日:Varchar(8)
				xSql = xSql & "   AND TBL_検索対象.旧メーカー希望小売価格 = ?"
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex), 9, 2)		'旧メーカー希望小売価格:Numeric(9, 2)
				xSql = xSql & "     )"
				xSql = xSql & ")"
				Call rSqlControlInfo.AddCommonSql(xSql)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, vintWorkIndex) <> "") Then
				xSql = xSql & " AND ("
				xSql = xSql & "     ( TBL_検索対象.新メーカー希望小売価格適用開始日 <= ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新メーカー希望小売価格適用開始日:Varchar(8)
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND TBL_検索対象.新メーカー希望小売価格 >= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex), 9, 2)	'新メーカー希望小売価格:Numeric(9, 2)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND TBL_検索対象.新メーカー希望小売価格 <= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, vintWorkIndex), 9, 2)		'新メーカー希望小売価格:Numeric(9, 2)
				End If
				xSql = xSql & "     )"
				xSql = xSql & "  OR ( TBL_検索対象.新メーカー希望小売価格適用開始日 > ?"
				Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新メーカー希望小売価格適用開始日:Varchar(8)
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND TBL_検索対象.旧メーカー希望小売価格 >= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM, vintWorkIndex), 9, 2)	'旧メーカー希望小売価格:Numeric(9, 2)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND TBL_検索対象.旧メーカー希望小売価格 <= ?"
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO, vintWorkIndex), 9, 2)		'旧メーカー希望小売価格:Numeric(9, 2)
				End If
				xSql = xSql & "     )"
				xSql = xSql & ")"
				Call rSqlControlInfo.AddCommonSql(xSql)
			End If
	End Select
	
End Sub
%>
