<!-- Rev12.11.6 jyoken_A1_05_RyohantenCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RyohantenCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RyohantenCode()
	afInitialize_Jyoken_RyohantenCode = False
	'初期値をセット
	xstrInitJyoken_RyohantenCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RyohantenCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_CODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_RyohantenCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RyohantenCode()
%>
<input type="text" name="txtRyohantenCode" id="txtRyohantenCode" value="" maxlength="4" class="txtNum13">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RyohantenCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RyohantenCode() {
	$("#txtRyohantenCode").val("<%= xstrInitJyoken_RyohantenCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RyohantenCode() {
	if (cfValidateHankakuLength_ById("txtRyohantenCode", 4)       == false) { return false; }
	if (cfValidateIsSyokuzaiCd_ById("txtRyohantenCode", "", true) == false) { return false; }
	$("#hidRyohantenCode").val( $("#txtRyohantenCode").val() );
	apInputJyokenCount += (($("#hidRyohantenCode").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RyohantenCode()
%>
, hidRyohantenCode : $("#hidRyohantenCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RyohantenCode()
%>
<input type="hidden" id="hidRyohantenCode" name="hidRyohantenCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RyohantenCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("量販店ｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_CODE, xIdx))
	Next
End Sub
%>

<%
'SQLの条件文を作成する
Function afCreateSQL_Where_RyohantenCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_RyohantenCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_CODE, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND ( (     TBL_検索対象_H.見積先 = 2 "
		xSql = xSql & "         AND TBL_検索対象_H.得意先コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_CODE, xWorkIndex) & "'"
		xSql = xSql & "       ) "
		xSql = xSql & "       OR "
		xSql = xSql & "       (     TBL_検索対象_H.見積先 = 1 "
		xSql = xSql & "         AND EXISTS "
		xSql = xSql & "             ( SELECT 'X' "
		xSql = xSql & "                 FROM UM_K得意先マスタ "
		xSql = xSql & "                 LEFT JOIN UM_K量販店マスタ"
		xSql = xSql & "                   ON UM_K得意先マスタ.仕入先CD = UM_K量販店マスタ.仕入先CD "
		xSql = xSql & "                  AND UM_K得意先マスタ.会計単位 = UM_K量販店マスタ.会計単位 "
		xSql = xSql & "                  AND CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','') THEN UM_K得意先マスタ.[新 量販店コード（指定企業コード）]"
		xSql = xSql & "                           WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','')"
		xSql = xSql & "                                AND"
		xSql = xSql & "                                REPLACE(TBL_検索対象_H.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 量販店コード（指定企業コード）]"
		xSql = xSql & "                      END"
		xSql = xSql & "                      = UM_K量販店マスタ.量販店コード"
		xSql = xSql & "                WHERE TBL_検索対象_H.仕入先CD = UM_K得意先マスタ.仕入先CD "
		xSql = xSql & "                  AND TBL_検索対象_H.会計単位 = UM_K得意先マスタ.会計単位 "
		xSql = xSql & "                  AND TBL_検索対象_H.得意先コード = UM_K得意先マスタ.得意先コード "
		xSql = xSql & "                  AND UM_K量販店マスタ.量販店コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_CODE, xWorkIndex) & "'"
		xSql = xSql & "             ) "
		xSql = xSql & "       ) "
		xSql = xSql & "     ) "
	End If
	
	afCreateSQL_Where_RyohantenCode = xSql
End Function
%>
