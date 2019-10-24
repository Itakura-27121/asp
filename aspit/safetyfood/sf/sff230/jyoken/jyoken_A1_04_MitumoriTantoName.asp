<!-- Rev12.11.6 jyoken_A1_04_MitumoriTantoName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MitumoriTantoName
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MitumoriTantoName()
	afInitialize_Jyoken_MitumoriTantoName = False
	'初期値をセット
	xstrInitJyoken_MitumoriTantoName     = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_MitumoriTantoName = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, 0)
	End If
	'正常終了
	afInitialize_Jyoken_MitumoriTantoName = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MitumoriTantoName()
%>
<input type="text" name="txtMitumoriTantoName" id="txtMitumoriTantoName" value="" style="width:200px;" maxlength="20">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MitumoriTantoName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MitumoriTantoName() {
	$("#txtMitumoriTantoName").val("<%= xstrInitJyoken_MitumoriTantoName%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MitumoriTantoName() {
	if ($("#chkIncMitumoriTantoChk").attr("checked")==false){
		$("#hidMitumoriTantoName").val( $("#txtMitumoriTantoName").val() );
		if (cfValidateZenkakuLength_ById("txtMitumoriTantoName", 20) == false) { return false; }
		apInputJyokenCount += (($("#hidMitumoriTantoName").val()=="") ? 0 : 1);
	}else{
		$("#hidMitumoriTantoName").val("");
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_MitumoriTantoName()
%>
, hidMitumoriTantoName : afAjaxSearch_EscapeSJIS($("#hidMitumoriTantoName").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MitumoriTantoName()
%>
<input type="hidden" id="hidMitumoriTantoName" name="hidMitumoriTantoName" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MitumoriTantoName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, xIdx)
			Call asCreateHtml_JyokenDisplay_Common("見積書担当者名", xStr)
		End If 
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MitumoriTantoName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MitumoriTantoName = ""

	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, xWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT 'X'"
		xSql = xSql & "   FROM UM_Kユーザーマスタ"
		xSql = xSql & "  WHERE TBL_検索対象_H.仕入先CD = UM_Kユーザーマスタ.仕入先CD"
		xSql = xSql & "    AND TBL_検索対象_H.見積ユーザID = UM_Kユーザーマスタ.ユーザーID"
		xSql = xSql & "    AND (    UM_Kユーザーマスタ.[社員氏名漢字（姓）] + UM_Kユーザーマスタ.[社員氏名漢字（名）] Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, xWorkIndex) & "%'"
		xSql = xSql & "          OR UM_Kユーザーマスタ.[社員氏名半角カナ（姓）] + UM_Kユーザーマスタ.[社員氏名半角カナ（名）] Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_NAME, xWorkIndex) & "%'"
		xSql = xSql & "        ) "
		xSql = xSql & ") "
	End If
	
	afCreateSQL_Where_MitumoriTantoName = xSql
End Function
%>
