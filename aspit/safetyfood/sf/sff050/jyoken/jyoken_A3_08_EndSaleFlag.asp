<!-- Rev 13.9.26 jyoken_A3_08_EndSaleFlag.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_EndSaleFlag
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_EndSaleFlag(xIndex)
	afInitialize_Jyoken_EndSaleFlag = False
	'初期値をセット
	If xIndex = 1 Then
		xintInitJyoken_EndSaleFlag = 0
	Else
		xintInitJyoken_EndSaleFlag = 1
	End If
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_EndSaleFlag = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ENDSALE_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_EndSaleFlag = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_EndSaleFlag()
%>
<input type="checkbox" name="chkEndSaleFlag" id="chkEndSaleFlag" value="1">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_EndSaleFlag()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_EndSaleFlag() {
	$("#chkEndSaleFlag").attr("checked", <%If xintInitJyoken_EndSaleFlag = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_EndSaleFlag() {
	$("#hidEndSaleFlag").val( "0" );
	if ($("#chkEndSaleFlag").attr("checked") == true) {
		$("#hidEndSaleFlag").val( $("#chkEndSaleFlag").val() );
	} else {
		apInputJyokenCount += 1;
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_EndSaleFlag()
%>
, hidEndSaleFlag : $("#hidEndSaleFlag").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_EndSaleFlag()
%>
<input type="hidden" id="hidEndSaleFlag" name="hidEndSaleFlag" value="1">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_EndSaleFlag()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ENDSALE_FLAG, xIdx) = "0" Then
			Call asCreateHtml_JyokenDisplay_Common("終売商品を含める", "含まない")
			Exit Sub
		End If
	Next
	
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_EndSaleFlagに差し替え)
Function afCreateSQL_Where_EndSaleFlag(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_EndSaleFlag = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ENDSALE_FLAG, xWorkIndex) = "0" Then
		xSql = xSql & " AND CASE WHEN IsNull(TBL_検索対象.終売日, '') = '' THEN '99999999' ELSE TBL_検索対象.終売日 END > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
	End If
	
	afCreateSQL_Where_EndSaleFlag = xSql
End Function

Sub asCreateSQL_Where_EndSaleFlag(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ENDSALE_FLAG, vintWorkIndex) = "0" Then
		Call rSqlControlInfo.AddCommonSql(" AND CASE WHEN IsNull(TBL_検索対象.終売日, '') = '' THEN '99999999' ELSE TBL_検索対象.終売日 END > ?")
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'終売日:Varchar(8)
	End If
	
End Sub
%>
