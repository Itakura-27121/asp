<!-- Rev 13.9.26 jyoken_A3_09_RenewalShohinFlag.asp -->
<%
Response.Charset = "Shift_JIS"

'リニューアル商品を含める
Dim xintInitJyoken_RenewalShohinFlag
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RenewalShohinFlag(xIndex)
	afInitialize_Jyoken_RenewalShohinFlag = False
	'初期値をセット
	xintInitJyoken_RenewalShohinFlag = 1
	'If xIndex = 1 Then
	'	xintInitJyoken_RenewalShohinFlag = 0
	'Else
	'	xintInitJyoken_RenewalShohinFlag = 1
	'End If
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_RenewalShohinFlag = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RENEWAL_SHOHIN_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_RenewalShohinFlag = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RenewalShohinFlag()
%>
<input type="checkbox" name="chkRenewalShohinFlag" id="chkRenewalShohinFlag" value="1" checked>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RenewalShohinFlag()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RenewalShohinFlag() {
	$("#chkRenewalShohinFlag").attr("checked", <%If xintInitJyoken_RenewalShohinFlag = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RenewalShohinFlag() {
	$("#hidRenewalShohinFlag").val( "0" );
	if ($("#chkRenewalShohinFlag").attr("checked") == true) {
		$("#hidRenewalShohinFlag").val( $("#chkRenewalShohinFlag").val() );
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
Sub asCreateHtml_AjaxPost_RenewalShohinFlag()
%>
, hidRenewalShohinFlag : $("#hidRenewalShohinFlag").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RenewalShohinFlag()
%>
<input type="hidden" id="hidRenewalShohinFlag" name="hidRenewalShohinFlag" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RenewalShohinFlag()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RENEWAL_SHOHIN_FLAG, xIdx) = "0" Then
			Call asCreateHtml_JyokenDisplay_Common("リニューアル商品を含める", "含まない")
			Exit Sub
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_RenewalShohinFlagに差し替え)
Function afCreateSQL_Where_RenewalShohinFlag(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RENEWAL_SHOHIN_FLAG, xWorkIndex) = "0" Then
		xSql = xSql & " AND CASE WHEN IsNull(TBL_検索対象.リニューアル日, '') = '' THEN '99999999' ELSE TBL_検索対象.リニューアル日 END > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
	End If
	
	afCreateSQL_Where_RenewalShohinFlag = xSql
End Function

Sub asCreateSQL_Where_RenewalShohinFlag(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RENEWAL_SHOHIN_FLAG, vintWorkIndex) = "0" Then
		Call rSqlControlInfo.AddCommonSql(" AND CASE WHEN IsNull(TBL_検索対象.リニューアル日, '') = '' THEN '99999999' ELSE TBL_検索対象.リニューアル日 END > ?")
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'リニューアル日:Varchar(8)
	End If
	
End Sub
%>
