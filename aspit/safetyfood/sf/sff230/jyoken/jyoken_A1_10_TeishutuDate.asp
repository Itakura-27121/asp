<!-- Rev12.11.6 jyoken_A1_10_TeishutuDate.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_TeishutuDate_From_Y
Dim xstrInitJyoken_TeishutuDate_From_M
Dim xstrInitJyoken_TeishutuDate_From_D
Dim xstrInitJyoken_TeishutuDate_To_Y
Dim xstrInitJyoken_TeishutuDate_To_M
Dim xstrInitJyoken_TeishutuDate_To_D
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_TeishutuDate()
	afInitialize_Jyoken_TeishutuDate = False
	'初期値をセット
	xstrInitJyoken_TeishutuDate_From_Y = ""
	xstrInitJyoken_TeishutuDate_From_M = ""
	xstrInitJyoken_TeishutuDate_From_D = ""
	xstrInitJyoken_TeishutuDate_To_Y = ""
	xstrInitJyoken_TeishutuDate_To_M = ""
	xstrInitJyoken_TeishutuDate_To_D = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, 0) <> "" Then
			xstrInitJyoken_TeishutuDate_From_Y = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, 0), "/")(0)
			xstrInitJyoken_TeishutuDate_From_M = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, 0), "/")(1)
			xstrInitJyoken_TeishutuDate_From_D = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, 0), "/")(2)
		End If
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, 0) <> "" Then
			xstrInitJyoken_TeishutuDate_To_Y = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, 0), "/")(0)
			xstrInitJyoken_TeishutuDate_To_M = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, 0), "/")(1)
			xstrInitJyoken_TeishutuDate_To_D = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, 0), "/")(2)
		End If
	End If
	'正常終了
	afInitialize_Jyoken_TeishutuDate = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_TeishutuDate()
	Dim xIdx
%>
<input type="text" name="txtTeishutuFromYear" id="txtTeishutuFromYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_TeishutuFrom();">年
<select name="selTeishutuFromMonth" id="selTeishutuFromMonth" onchange="cfGetYoubi_TeishutuFrom();">
	<option value="" selected></option>
	<%For xIdx = 1 To 12%>
	<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	<%Next%>
</select>月
<select name="selTeishutuFromDay" id="selTeishutuFromDay" onchange="cfGetYoubi_TeishutuFrom();">
	<option value="" selected></option>
	<%For xIdx = 1 To 31%>
	<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	<%Next%>
</select>日
<font id="idTeishutuFromYoubi"></font>&nbsp;
<img id="idCalenderTeishutuFrom" src="<%= G_CON_IMG_CALENDER%>" class="img_button imgCalender" alt="カレンダーを表示します"
 onclick="asjSetCalender('idCalenderTeishutuFrom', 'txtTeishutuFromYear', 'selTeishutuFromMonth', 'selTeishutuFromDay', '提出日From', cfGetYoubi_TeishutuFrom);">
　～　
<input type="text" name="txtTeishutuToYear" id="txtTeishutuToYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_TeishutuTo();">年
<select name="selTeishutuToMonth" id="selTeishutuToMonth" onchange="cfGetYoubi_TeishutuTo();">
	<option value="" selected></option>
	<%For xIdx = 1 To 12%>
	<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	<%Next%>
</select>月
<select name="selTeishutuToDay" id="selTeishutuToDay" onchange="cfGetYoubi_TeishutuTo();">
	<option value="" selected></option>
	<%For xIdx = 1 To 31%>
	<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	<%Next%>
</select>日
<font id="idTeishutuToYoubi"></font>&nbsp;
<img id="idCalenderTeishutuTo" src="<%= G_CON_IMG_CALENDER%>" class="img_button imgCalender" alt="カレンダーを表示します"
 onclick="asjSetCalender('idCalenderTeishutuTo', 'txtTeishutuToYear', 'selTeishutuToMonth', 'selTeishutuToDay', '提出日To', cfGetYoubi_TeishutuTo);" />

<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_TeishutuDate()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_TeishutuDate() {
	$("#txtTeishutuFromYear").val("<%= xstrInitJyoken_TeishutuDate_From_Y%>");
	$("#selTeishutuFromMonth").val("<%= xstrInitJyoken_TeishutuDate_From_M%>");
	$("#selTeishutuFromDay").val("<%= xstrInitJyoken_TeishutuDate_From_D%>");
	$("#txtTeishutuToYear").val("<%= xstrInitJyoken_TeishutuDate_To_Y%>");
	$("#selTeishutuToMonth").val("<%= xstrInitJyoken_TeishutuDate_To_M%>");
	$("#selTeishutuToDay").val("<%= xstrInitJyoken_TeishutuDate_To_D%>");
}
// 曜日表示処理
function cfGetYoubi_TeishutuFrom() {
	cfSetWeekdayName_ById("txtTeishutuFromYear", "selTeishutuFromMonth", "selTeishutuFromDay", "idTeishutuFromYoubi");
}
function cfGetYoubi_TeishutuTo() {
	cfSetWeekdayName_ById("txtTeishutuToYear", "selTeishutuToMonth", "selTeishutuToDay", "idTeishutuToYoubi");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_TeishutuDate() {
	$("#hidTeishutuDateFrom").val( "" );
	if (($("#txtTeishutuFromYear").val() != "") || ($("#selTeishutuFromMonth").val() != "") || ($("#selTeishutuFromDay").val() != "")) {
		if (cfValidateIsDate_ById("txtTeishutuFromYear", "selTeishutuFromMonth", "selTeishutuFromDay") == false) { return false; }
		$("#hidTeishutuDateFrom").val( $("#txtTeishutuFromYear").val() + "/" + $("#selTeishutuFromMonth").val() + "/" + $("#selTeishutuFromDay").val() );
	}
	$("#hidTeishutuDateTo").val( "" );
	if (($("#txtTeishutuToYear").val() != "") || ($("#selTeishutuToMonth").val() != "") || ($("#selTeishutuToDay").val() != "")) {
		if (cfValidateIsDate_ById("txtTeishutuToYear", "selTeishutuToMonth", "selTeishutuToDay") == false) { return false; }
		$("#hidTeishutuDateTo").val( $("#txtTeishutuToYear").val() + "/" + $("#selTeishutuToMonth").val() + "/" + $("#selTeishutuToDay").val() );
	}
	// From, To共に入力が有る場合、範囲チェック
	if (($("#hidTeishutuDateFrom").val() != "") && ($("#hidTeishutuDateTo").val() != "")) {
		if (cfValidateDateCompare_ById("txtTeishutuFromYear", "selTeishutuFromMonth", "selTeishutuFromDay", "txtTeishutuToYear", "selTeishutuToMonth", "selTeishutuToDay") == false) { return false; }
	}
	// 入力存在チェック
	apInputJyokenCount += ((($("#hidTeishutuDateFrom").val()=="") && (($("#hidTeishutuDateTo").val()==""))) ? 0 : 1);
}

//function asjSetCalender(vIdName, vName, vIsSecond) {
function asjSetCalender(vIdCal, vYear, vMonth, vDate, vName, vFunc) {
	var xTop;
	var xLeft;

	<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		xTop = $("#" + vIdCal).position().top - 100;
		xLeft = 400;
		csSetCalender(vYear, vMonth, vDate, vName, "", vFunc, "0", "9999", xTop, xLeft);
	<%	Else %>
		xTop = $("#" + vIdCal).position().top - 100;
		xLeft = 400;
		csSetCalender(vYear, vMonth, vDate, vName, "", vFunc, "0", "9999", 0, 0);
		if ( xTop + $("#divCalender").height() > $(window).height() ){
			xTop = $(window).height() - $("#divCalender").height() - 45;
		}
		//カレンダー位置決定
		$("#divCalender").css("top", xTop);
		$("#divCalender").css("left", xLeft);
		//次の月へ行っても、位置固定
		agTopPosition = xTop;
		agLeftPosition = xLeft;
	<%	End If %>
}

-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_TeishutuDate()
%>
, hidTeishutuDateFrom : $("#hidTeishutuDateFrom").val()
, hidTeishutuDateTo : $("#hidTeishutuDateTo").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_TeishutuDate()
%>
<input type="hidden" id="hidTeishutuDateFrom" name="hidTeishutuDateFrom" value="">
<input type="hidden" id="hidTeishutuDateTo"   name="hidTeishutuDateTo"   value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_TeishutuDate()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, xIdx) <> "") Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, xIdx)
			Call asCreateHtml_JyokenDisplay_Common("提出日", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_TeishutuDate(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_TeishutuDate = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, xWorkIndex) <> "" Then
		xSql = xSql & " AND TBL_検索対象_H.提出日 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_FROM, xWorkIndex) & "'"
	End If
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, xWorkIndex) <> "" Then
		xSql = xSql & " AND TBL_検索対象_H.提出日 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TEISHUTUDATE_TO, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_TeishutuDate = xSql
End Function
%>
