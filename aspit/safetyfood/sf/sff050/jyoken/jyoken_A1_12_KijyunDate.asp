<!-- Rev 13.9.26 jyoken_A1_12_KijyunDate.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KijyunDate_Y
Dim xstrInitJyoken_KijyunDate_M
Dim xstrInitJyoken_KijyunDate_D
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KijyunDate()
	afInitialize_Jyoken_KijyunDate = False
	'初期値をセット
	xstrInitJyoken_KijyunDate_Y = CStr(Year(Now))
	xstrInitJyoken_KijyunDate_M = Right("0" & CStr(Month(Now)), 2)
	xstrInitJyoken_KijyunDate_D = Right("0" & CStr(Day(Now)), 2)
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_KijyunDate_Y = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, 0), "/")(0)
		xstrInitJyoken_KijyunDate_M = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, 0), "/")(1)
		xstrInitJyoken_KijyunDate_D = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, 0), "/")(2)
	End If
	'正常終了
	afInitialize_Jyoken_KijyunDate = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KijyunDate()
	Dim xIdx
%>
<input type="text" name="txtKijyunYear" id="txtKijyunYear" class="txtNum4" maxlength="4" value="<%= xstrInitJyoken_KijyunDate_Y%>" onchange="cfGetYoubi_Kijyun();">年
<select name="selKijyunMonth" id="selKijyunMonth" onchange="cfGetYoubi_Kijyun();">
	<%For xIdx = 1 To 12%>
	<option value="<%=Right("0" & xIdx, 2)%>" <%= cfCompareToSelected(Right("0" & xIdx, 2), xstrInitJyoken_KijyunDate_M)%>><%=xIdx%></option>
	<%Next%>
</select>月
<select name="selKijyunDay" id="selKijyunDay" onchange="cfGetYoubi_Kijyun();">
	<%For xIdx = 1 To 31%>
	<option value="<%=Right("0" & xIdx, 2)%>" <%= cfCompareToSelected(Right("0" & xIdx, 2), xstrInitJyoken_KijyunDate_D)%>><%=xIdx%></option>
	<%Next%>
</select>日
<font id="idKijyunYoubi"></font>&nbsp;
<img id="idCalenderKijyun" src="<%= G_CON_IMG_CALENDER%>" class="img_button imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('txtKijyunYear', 'selKijyunMonth', 'selKijyunDay', '基準日', '', cfGetYoubi_Kijyun, '0', '9999', $(this).position().top-100, 400);<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>$('#divCalender').css('top', ($(this).position().top-100)+'px');<%End If%>">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KijyunDate()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KijyunDate() {
	$("#txtKijyunYear").val("<%= xstrInitJyoken_KijyunDate_Y%>");
	$("#selKijyunMonth").val("<%= xstrInitJyoken_KijyunDate_M%>");
	$("#selKijyunDay").val("<%= xstrInitJyoken_KijyunDate_D%>");
}
// 曜日表示処理
function cfGetYoubi_Kijyun() {
	<% csGetDayname "$('#txtKijyunYear')[0]", "$('#selKijyunMonth')[0]", "$('#selKijyunDay')[0]", "idKijyunYoubi" %>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KijyunDate() {
	$("#hidKijyunDate").val( "" );
	if (csFuncIsBlank($("#txtKijyunYear")[0], "基準日") == false) { return false; }
	if (csFuncChkDate($("#txtKijyunYear")[0], $("#selKijyunMonth")[0], $("#selKijyunDay")[0]) == false) { return false; }
	$("#hidKijyunDate").val( $("#txtKijyunYear").val() + "/" + $("#selKijyunMonth").val() + "/" + $("#selKijyunDay").val() );
	//apInputJyokenCount += (($("#hidKijyunDate").val()=="") ? 0 : 1); ←基準日は検索条件にカウントしない
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_KijyunDate()
%>
, hidKijyunDate : $("#hidKijyunDate").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KijyunDate()
	Dim xhidValue
	xhidValue = Trim(CStr(Request("hidKijyunDate")))
	If xhidValue = "" Then
		xhidValue = xstrInitJyoken_KijyunDate_Y & "/" & xstrInitJyoken_KijyunDate_M & "/" & xstrInitJyoken_KijyunDate_D
	End If
%>
<input type="hidden" id="hidKijyunDate" name="hidKijyunDate" value="<%= xhidValue%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KijyunDate()

End Sub
%>

<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KijyunDateに差し替え)
Function afCreateSQL_Where_KijyunDate(xSessionId, xWorkDateTime, xWorkIndex)
	afCreateSQL_Where_KijyunDate = ""
End Function

Sub asCreateSQL_Where_KijyunDate(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
End Sub
%>
