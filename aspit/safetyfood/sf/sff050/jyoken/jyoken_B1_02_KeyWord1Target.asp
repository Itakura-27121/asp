<!-- Rev 13.9.26 jyoken_B1_02_KeyWord1Target.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KeyWord1Target
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KeyWord1Target()
	afInitialize_Jyoken_KeyWord1Target = False
	'初期値をセット
	xstrInitJyoken_KeyWord1Target = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_KeyWord1Target = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, 0)
	End If
	'正常終了
	afInitialize_Jyoken_KeyWord1Target = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KeyWord1Target()
%>
<input type="checkbox" name="chkKeyWord1Target" id="chkKeyWord1Target_1" value="1"><label for="chkKeyWord1Target_1">商品コメント</label>
<input type="checkbox" name="chkKeyWord1Target" id="chkKeyWord1Target_2" value="2"><label for="chkKeyWord1Target_2">POPコメント</label>
<span <%if Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT or SESSION("PROCID") <> P_CON_PGID_SSO then%> style="display:none;"<%end if%>>
<input type="checkbox" name="chkKeyWord1Target" id="chkKeyWord1Target_3" value="3"><label for="chkKeyWord1Target_3">MDコメント</label>
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KeyWord1Target()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KeyWord1Target() {
	$("#chkKeyWord1Target_1").attr("checked", <%If InStr(xstrInitJyoken_KeyWord1Target, "1") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkKeyWord1Target_2").attr("checked", <%If InStr(xstrInitJyoken_KeyWord1Target, "2") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkKeyWord1Target_3").attr("checked", <%If InStr(xstrInitJyoken_KeyWord1Target, "3") <> 0 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KeyWord1Target() {
	var xTempArray = new Array();
	$("input[name=chkKeyWord1Target]:checked").each(function(){
		xTempArray.push($(this).val());
	});
	$("#hidKeyWord1Target").val( xTempArray.join(",") );
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_KeyWord1Target()
%>
, hidKeyWord1Target : $("#hidKeyWord1Target").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KeyWord1Target()
%>
<input type="hidden" id="hidKeyWord1Target" name="hidKeyWord1Target" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KeyWord1Target()
	
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KeyWord1Targetに差し替え)
Function afCreateSQL_Where_KeyWord1Target(xSessionId, xWorkDateTime, xWorkIndex)
	afCreateSQL_Where_KeyWord1Target = ""
End Function

Sub asCreateSQL_Where_KeyWord1Target(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
End Sub
%>
