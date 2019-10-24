<!-- Rev12.11.6 jyoken_A1_02_MitumoriTantoChk.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_MitumoriTantoChk
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MitumoriTantoChk()
	afInitialize_Jyoken_MitumoriTantoChk = False
	'初期値をセット
	xintInitJyoken_MitumoriTantoChk = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_MitumoriTantoChk = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_MitumoriTantoChk = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MitumoriTantoChk()
%>
<input type="checkbox" name="chkIncMitumoriTantoChk" id="chkIncMitumoriTantoChk" value="1" checked><label for="chkIncMitumoriTantoChk">自分のみ</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MitumoriTantoChk()
%>
<script type="text/javascript">
<!--

$(function(){
	//チェックボックスClick時の処理
	$("#chkIncMitumoriTantoChk").live("click", function(){
		asSetMitumoriTantouDisabled();
	})
})

// 初期表示処理
function asInitDispJyoken_MitumoriTantoChk() {
	$("#chkIncMitumoriTantoChk").attr("checked", <%If xintInitJyoken_MitumoriTantoChk = 1 Then%>true<%Else%>false<%End If%>);
	asSetMitumoriTantouDisabled();
}
// disabled制御処理
function asSetMitumoriTantouDisabled(){
	$('#txtMitumoriTantoCode').attr("disabled","");
	$('#txtMitumoriTantoCode').removeClass("txtDisabled");
	$('#txtMitumoriTantoName').attr("disabled","");
	$('#txtMitumoriTantoName').removeClass("txtDisabled");
	if ($("#chkIncMitumoriTantoChk").attr("checked")==true){
		$('#txtMitumoriTantoCode').attr("disabled","disabled");
		$('#txtMitumoriTantoCode').addClass("txtDisabled");
		$('#txtMitumoriTantoName').attr("disabled","disabled");
		$('#txtMitumoriTantoName').addClass("txtDisabled");
	}
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MitumoriTantoChk() {
	$("#hidIncMitumoriTantoChk").val( "0" );
	if ($("#chkIncMitumoriTantoChk").attr("checked") == true) {
		$("#hidIncMitumoriTantoChk").val( $("#chkIncMitumoriTantoChk").val() );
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
Sub asCreateHtml_AjaxPost_MitumoriTantoChk()
%>
, hidIncMitumoriTantoChk : $("#hidIncMitumoriTantoChk").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MitumoriTantoChk()
%>
<input type="hidden" id="hidIncMitumoriTantoChk" name="hidIncMitumoriTantoChk" value="1">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MitumoriTantoChk()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_KUBUN, xIdx) = "1" Then
			Call asCreateHtml_JyokenDisplay_Common("見積担当者", "自分のみ")
			Exit Sub
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MitumoriTantoChk(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MitumoriTantoChk = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_KUBUN, xWorkIndex) = "1" Then
		xSql = " AND TBL_検索対象_H.見積ユーザID = '" & SESSION("SSOLogonID") & "'"
	End If
	
	afCreateSQL_Where_MitumoriTantoChk = xSql
End Function
%>
