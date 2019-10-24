<!-- Rev12.11.6 jyoken_A1_06_RyohantenName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RyohantenName
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RyohantenName()
	afInitialize_Jyoken_RyohantenName = False
	'初期値をセット
	xstrInitJyoken_RyohantenName     = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RyohantenName = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, 0)
	End If
	'正常終了
	afInitialize_Jyoken_RyohantenName = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RyohantenName()
%>
<input type="text" name="txtRyohantenName" id="txtRyohantenName" value="" style="width:200px;" maxlength="30">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RyohantenName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RyohantenName() {
	$("#txtRyohantenName").val("<%= xstrInitJyoken_RyohantenName%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RyohantenName() {
	$("#hidRyohantenName").val( $("#txtRyohantenName").val() );
	if (cfValidateZenkakuLength_ById("txtRyohantenName", 30) == false) { return false; }
	apInputJyokenCount += (($("#hidRyohantenName").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RyohantenName()
%>
, hidRyohantenName : afAjaxSearch_EscapeSJIS($("#hidRyohantenName").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RyohantenName()
%>
<input type="hidden" id="hidRyohantenName" name="hidRyohantenName" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RyohantenName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xIdx)
			Call asCreateHtml_JyokenDisplay_Common("量販店名", xStr)
		End If 
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_RyohantenName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_RyohantenName = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND ( (     TBL_検索対象_H.見積先 = 2 "
		xSql = xSql & "         AND EXISTS "
		xSql = xSql & "             ( SELECT 'X' "
		xSql = xSql & "                 FROM UM_K量販店マスタ "
		xSql = xSql & "                WHERE TBL_検索対象_H.仕入先CD = UM_K量販店マスタ.仕入先CD "
		xSql = xSql & "                  AND TBL_検索対象_H.会計単位 = UM_K量販店マスタ.会計単位 "
		xSql = xSql & "                  AND TBL_検索対象_H.得意先コード = UM_K量販店マスタ.量販店コード "
		xSql = xSql & "                  AND (    UM_K量販店マスタ.量販店名称漢字 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                        OR UM_K量販店マスタ.量販店名称伝票用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                        OR UM_K量販店マスタ.量販店名称カナ Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                      ) "
		xSql = xSql & "             ) "
		xSql = xSql & "       ) "
		xSql = xSql & "       OR "
		xSql = xSql & "       (     TBL_検索対象_H.見積先 = 1 "
		xSql = xSql & "         AND EXISTS "
		xSql = xSql & "             ( SELECT 'X' "
		xSql = xSql & "                 FROM UM_K得意先マスタ "
		xSql = xSql & "                INNER JOIN UM_K量販店マスタ"
		xSql = xSql & "                   ON UM_K得意先マスタ.仕入先CD = UM_K量販店マスタ.仕入先CD "
		xSql = xSql & "                  AND UM_K得意先マスタ.会計単位 = UM_K量販店マスタ.会計単位 "
		xSql = xSql & "                  AND CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','') THEN UM_K得意先マスタ.[新 量販店コード（指定企業コード）]"
		xSql = xSql & "                           WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','')"
		xSql = xSql & "                                AND"
		xSql = xSql & "                                REPLACE(TBL_検索対象_H.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 量販店コード（指定企業コード）]"
		xSql = xSql & "                      END"
		xSql = xSql & "                      = UM_K量販店マスタ.量販店コード"
		xSql = xSql & "                  AND (    UM_K量販店マスタ.量販店名称漢字 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                        OR UM_K量販店マスタ.量販店名称伝票用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                        OR UM_K量販店マスタ.量販店名称カナ Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RYOHANTEN_NAME, xWorkIndex) & "%'"
		xSql = xSql & "                      ) "
		xSql = xSql & "                WHERE TBL_検索対象_H.仕入先CD = UM_K得意先マスタ.仕入先CD "
		xSql = xSql & "                  AND TBL_検索対象_H.会計単位 = UM_K得意先マスタ.会計単位 "
		xSql = xSql & "                  AND TBL_検索対象_H.得意先コード = UM_K得意先マスタ.得意先コード "
		xSql = xSql & "             ) "
		xSql = xSql & "       ) "
		xSql = xSql & "     ) "
	End If
	
	afCreateSQL_Where_RyohantenName = xSql
End Function
%>
