<!-- Rev 20.7.31 jyoken_A4_06_KouriKakaku.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A4_06_KouriKakaku.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KouriKakaku_From
Dim xstrInitJyoken_KouriKakaku_To
Dim xintInitJyoken_KouriKakaku_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KouriKakaku()
	afInitialize_Jyoken_KouriKakaku = False
	'初期値をセット
	xstrInitJyoken_KouriKakaku_From  = ""
	xstrInitJyoken_KouriKakaku_To    = ""
	xintInitJyoken_KouriKakaku_Kubun = P_CON_SEARCH_KUBUN_CODE_RANGE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_KouriKakaku_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_KUBUN, 0))
		xstrInitJyoken_KouriKakaku_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, 0)
		xstrInitJyoken_KouriKakaku_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_KouriKakaku = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KouriKakaku()
%>
<input type="text"  name="txtKouriKakakuFrom"  id="txtKouriKakakuFrom" maxlength="10" class="txtNum13">&nbsp;～&nbsp;
<input type="text"  name="txtKouriKakakuTo"    id="txtKouriKakakuTo"   maxlength="10" class="txtNum13">
<input type="radio" name="rdoKouriKakakuKubun" id="rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"        ><label for="rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">値指定</label>
<input type="radio" name="rdoKouriKakakuKubun" id="rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  checked><label for="rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>" >範囲指定</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KouriKakaku()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KouriKakaku() {
	$("#txtKouriKakakuFrom").val("<%= xstrInitJyoken_KouriKakaku_From%>");
	$("#txtKouriKakakuTo").val("<%= xstrInitJyoken_KouriKakaku_To%>");
	$("#rdoKouriKakakuKubun_<%= xintInitJyoken_KouriKakaku_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoKouriKakakuKubun]").click(function(){
		
		switch ($(this).attr("id")) {
			case "rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
				$("#txtKouriKakakuTo").attr("disabled", "true");
				$("#txtKouriKakakuTo").addClass("txtDisabled");
				break;
			case "rdoKouriKakakuKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtKouriKakakuTo").removeAttr("disabled");
				$("#txtKouriKakakuTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KouriKakaku() {
	if ($("#txtKouriKakakuFrom").length != 0) {
		$("#hidKouriKakakuKubun").val( $("input[name=rdoKouriKakakuKubun]:checked").val() );
		switch (parseInt($("#hidKouriKakakuKubun").val())) {
			case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%> :
				if (csFuncIsNumeric2($("#txtKouriKakakuFrom")[0], 7, 2) == false) { return false; }
				$("#hidKouriKakakuFrom").val( $("#txtKouriKakakuFrom").val() );
				apInputJyokenCount += (($("#hidKouriKakakuFrom").val()=="") ? 0 : 1);
				break;
			case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
				if (csFuncIsNumeric2($("#txtKouriKakakuFrom")[0], 7, 2) == false) { return false; }
				if (csFuncIsNumeric2($("#txtKouriKakakuTo")[0], 7, 2) == false) { return false; }
				if (csFuncNumcompare($("#txtKouriKakakuFrom")[0], $("#txtKouriKakakuTo")[0]) == false) { return false; }
				$("#hidKouriKakakuFrom").val( $("#txtKouriKakakuFrom").val() );
				$("#hidKouriKakakuTo"   ).val( $("#txtKouriKakakuTo").val() );
				apInputJyokenCount += ((($("#hidKouriKakakuFrom").val()=="") && ($("#hidKouriKakakuTo").val()=="")) ? 0 : 1);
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
Sub asCreateHtml_AjaxPost_KouriKakaku()
%>
, hidKouriKakakuFrom : $("#hidKouriKakakuFrom").val()
, hidKouriKakakuTo : $("#hidKouriKakakuTo").val()
, hidKouriKakakuKubun : $("#hidKouriKakakuKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KouriKakaku()
%>
<input type="hidden" id="hidKouriKakakuFrom"  name="hidKouriKakakuFrom"  value="">
<input type="hidden" id="hidKouriKakakuTo"    name="hidKouriKakakuTo"    value="">
<input type="hidden" id="hidKouriKakakuKubun" name="hidKouriKakakuKubun" value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KouriKakaku()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, xIdx)
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("小売単価", xStr)
	Next
End Sub
%>


<%
Sub asCreateSQL_Where_KouriKakaku(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""

	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, vintWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				If SESSION("PROCID") = P_CON_PGID Then
					xSql = xSql & " FROM M_DFS商品情報_検索 TBL_検索対象_SUB WITH(NOLOCK)"
				Else
					xSql = xSql & " FROM M_DFS_U商品情報_検索 TBL_検索対象_SUB WITH(NOLOCK)"
				End If
				
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        UM_K商品マスタ基本属性部 WITH(NOLOCK)"
				xSql = xSql & "     ON UM_K商品マスタ基本属性部.仕入先CD = ?"
				xSql = xSql & "    AND UM_K商品マスタ基本属性部.グループコード = ?"
				xSql = xSql & "    AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象_SUB.JIコード"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)											'仕入先CD:Numeric(8, 0)
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex), 3)	'グループコード:Varchar(3)
				
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
				xSql = xSql & "     ON UM_K商品マスタ仕入先別属性部.仕入先CD = ? "
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象_SUB.JIコード"
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)												'仕入先CD:Numeric(8, 0)
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)	'会計単位:Varchar(2)
				
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        M_DFS商品情報_酒類_調理_価格 WITH(NOLOCK)"
				xSql = xSql & "     ON M_DFS商品情報_酒類_調理_価格.JIコード = TBL_検索対象_SUB.JIコード"
				
				If SESSION("PROCID") = P_CON_PGID Then
					xSql = xSql & "  WHERE "
				Else
					xSql = xSql & "  WHERE TBL_検索対象_SUB.グループコード = ?"
					Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex), 3)	'グループコード:Varchar(3)
					xSql = xSql & "    AND "
				End If
				xSql = xSql & "        (" & afCreateSQL_KouriKakaku(vintWorkIndex, rSqlControlInfo) & " = ? )"
				Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, vintWorkIndex), 9, 2)		'バラ小売単価:Numeric(9, 2)
				xSql = xSql & "    AND TBL_検索対象.JIコード = TBL_検索対象_SUB.JIコード"
				
				xSql = xSql & ")"
				
				Call rSqlControlInfo.AddCommonSql(xSql)
			
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, vintWorkIndex) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, vintWorkIndex) <> "") Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				If SESSION("PROCID") = P_CON_PGID Then
					xSql = xSql & " FROM M_DFS商品情報_検索 TBL_検索対象_SUB WITH(NOLOCK)"
				Else
					xSql = xSql & " FROM M_DFS_U商品情報_検索 TBL_検索対象_SUB WITH(NOLOCK)"
				End If
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        UM_K商品マスタ基本属性部 WITH(NOLOCK)"
				xSql = xSql & "     ON UM_K商品マスタ基本属性部.仕入先CD = ?"
				xSql = xSql & "    AND UM_K商品マスタ基本属性部.グループコード = ?"
				xSql = xSql & "    AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象_SUB.JIコード"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)											'仕入先CD:Numeric(8, 0)
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex), 3)	'グループコード:Varchar(3)
				
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
				xSql = xSql & "     ON UM_K商品マスタ仕入先別属性部.仕入先CD = ? "
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象_SUB.JIコード"
				xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
				Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)												'仕入先CD:Numeric(8, 0)
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)	'会計単位:Varchar(2)
				
				xSql = xSql & "   LEFT JOIN"
				xSql = xSql & "        M_DFS商品情報_酒類_調理_価格 WITH(NOLOCK)"
				xSql = xSql & "     ON M_DFS商品情報_酒類_調理_価格.JIコード = TBL_検索対象_SUB.JIコード"
				
				xSql = xSql & " WHERE TBL_検索対象.JIコード = TBL_検索対象_SUB.JIコード "
				If SESSION("PROCID") <> P_CON_PGID Then
					xSql = xSql & "   AND TBL_検索対象_SUB.グループコード = ?"
					Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex), 3)	'グループコード:Varchar(3)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND " & afCreateSQL_KouriKakaku(vintWorkIndex, rSqlControlInfo) & " >= ? "
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_FROM, vintWorkIndex), 9, 2)		'旧_バラ小売単価:Numeric(9, 2)
				End If
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, vintWorkIndex) <> "" Then
					xSql = xSql & "   AND " & afCreateSQL_KouriKakaku(vintWorkIndex, rSqlControlInfo) & " <= ? "
					Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KOURITANKA_TO, vintWorkIndex), 9, 2)		'旧_バラ小売単価:Numeric(9, 2)
				End If
				
				xSql = xSql & ")"
				
				Call rSqlControlInfo.AddCommonSql(xSql)
				
			End If
	End Select
	
End Sub
%>
<%
Function afCreateSQL_KouriKakaku(ByVal vintWorkIndex, ByRef rSqlControlInfo) 
    Dim xSql

    xSql = xSql & " CASE WHEN NOT [UM_K商品マスタ基本属性部].[JIコード] IS NULL "
	xSql = xSql & " THEN CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日], '') <= ?) AND ISNULL([UM_K商品マスタ仕入先別属性部].[新_バラ小売単価], 0) <> 0 "
    Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
	xSql = xSql & "	     THEN CONVERT(varchar, CONVERT(numeric, [UM_K商品マスタ仕入先別属性部].[新_バラ小売単価])) "
	xSql = xSql & "	     ELSE CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日], '') > ?) AND ISNULL([UM_K商品マスタ仕入先別属性部].[旧_バラ小売単価], 0) <> 0 "
    Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
	xSql = xSql & "	          THEN CONVERT(varchar, CONVERT(numeric, [UM_K商品マスタ仕入先別属性部].[旧_バラ小売単価])) "
	xSql = xSql & "	          ELSE CASE WHEN (ISNULL([UM_K商品マスタ基本属性部].[新メーカー希望小売価格適用開始日], '') <= ?) "
    Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
	xSql = xSql & "                THEN CASE WHEN [UM_K商品マスタ基本属性部].[新オープン価格フラグ] = '1' "
	xSql = xSql & "                THEN NULL "   '抽出対象としない
    xSql = xSql & "                     ELSE CONVERT(varchar, CONVERT(numeric, [UM_K商品マスタ基本属性部].[新メーカー希望小売バラ価格])) "
	xSql = xSql & "                     END "
	xSql = xSql & "                ELSE CASE WHEN [UM_K商品マスタ基本属性部].[旧オープン価格フラグ] = '1' "
	xSql = xSql & "                     THEN NULL "  '抽出対象としない
    xSql = xSql & "                     ELSE CONVERT(varchar, CONVERT(numeric, [UM_K商品マスタ基本属性部].[旧メーカー希望小売バラ価格])) "
	xSql = xSql & "                     END "
	xSql = xSql & "             END "
	xSql = xSql & "           END "
	xSql = xSql & "      END "
	xSql = xSql & " ELSE CASE WHEN [M_DFS商品情報_酒類_調理_価格].[JIコード] IS NULL "
	xSql = xSql & "      THEN NULL "    '抽出対象としない
	xSql = xSql & "      ELSE CASE WHEN [M_DFS商品情報_酒類_調理_価格].[オープン価格サイン] = '1' "
	xSql = xSql & "           THEN NULL "   '抽出対象としない
	xSql = xSql & "           ELSE CASE WHEN (ISNULL([M_DFS商品情報_酒類_調理_価格].[新価格適用日], '') <= ?) "
    Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
	xSql = xSql & "                THEN CONVERT(varchar, CONVERT(numeric, [M_DFS商品情報_酒類_調理_価格].[メーカー希望小売価格])) "
	xSql = xSql & "                ELSE CONVERT(varchar, CONVERT(numeric, [M_DFS商品情報_酒類_調理_価格].[旧小売価格])) "
	xSql = xSql & "                END "
	xSql = xSql & "           END "
	xSql = xSql & "      END "
	xSql = xSql & " END "

    afCreateSQL_KouriKakaku = xSql
End Function
%>