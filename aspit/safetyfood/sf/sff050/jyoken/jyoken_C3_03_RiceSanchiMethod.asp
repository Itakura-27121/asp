<!-- Rev 13.9.26 jyoken_C3_03_RiceSanchiMethod.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RiceSanchiMethod
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RiceSanchiMethod()
	afInitialize_Jyoken_RiceSanchiMethod = False
	'初期値をセット
	xstrInitJyoken_RiceSanchiMethod = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RiceSanchiMethod = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, 0)
	End If
	'正常終了
	afInitialize_Jyoken_RiceSanchiMethod = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RiceSanchiMethod()
%>
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_1" value="0"><label for="chkRiceSanchiMethod_1">商品ﾊﾟｯｹｰｼﾞ</label>&nbsp;
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_2" value="1"><label for="chkRiceSanchiMethod_2">Webｻｲﾄ</label>&nbsp;
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_3" value="2"><label for="chkRiceSanchiMethod_3">お客様相談室</label>&nbsp;
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_4" value="3"><label for="chkRiceSanchiMethod_4">出荷伝票</label>&nbsp;
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_5" value="4"><label for="chkRiceSanchiMethod_5">規格書・仕様書</label>&nbsp;
<input type="checkbox" name="chkRiceSanchiMethod" id="chkRiceSanchiMethod_6" value="9"><label for="chkRiceSanchiMethod_6">その他</label>&nbsp;
<br>
&nbsp;&nbsp;産地情報伝達方法が「Webｻｲﾄ」「お客様相談室」の場合は「米原料産地情報」が未入力の場合があります
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RiceSanchiMethod()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RiceSanchiMethod() {
	$("#chkRiceSanchiMethod_1").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "0") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkRiceSanchiMethod_2").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "1") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkRiceSanchiMethod_3").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "2") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkRiceSanchiMethod_4").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "3") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkRiceSanchiMethod_5").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "4") <> 0 Then%>true<%Else%>false<%End If%>);
	$("#chkRiceSanchiMethod_6").attr("checked", <%If InStr(xstrInitJyoken_RiceSanchiMethod, "9") <> 0 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RiceSanchiMethod() {
	var xTempArray = new Array();
	$("input[name=chkRiceSanchiMethod]:checked").each(function(){
		xTempArray.push($(this).val());
	});
	$("#hidRiceSanchiMethod").val( xTempArray.join(",") );
	apInputJyokenCount += (($("#hidRiceSanchiMethod").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RiceSanchiMethod()
%>
, hidRiceSanchiMethod : $("#hidRiceSanchiMethod").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RiceSanchiMethod()
%>
<input type="hidden" id="hidRiceSanchiMethod" name="hidRiceSanchiMethod" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RiceSanchiMethod()
	Dim xIdx
	Dim xStr
	Dim xCodeArray
	Dim xCode
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, xIdx) <> "" Then
			xCodeArray = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, xIdx), ",")
			xStr = ""
			For Each xCode In xCodeArray
				If xStr <> "" Then
					xStr = xStr & ", "
				End If
				Select Case xCode
					Case "0" : xStr = xStr & "商品ﾊﾟｯｹｰｼﾞ"
					Case "1" : xStr = xStr & "Webｻｲﾄ"
					Case "2" : xStr = xStr & "お客様相談室"
					Case "3" : xStr = xStr & "出荷伝票"
					Case "4" : xStr = xStr & "規格書・仕様書"
					Case "9" : xStr = xStr & "その他"
				End Select
			Next
			Call asCreateHtml_JyokenDisplay_Common("産地情報伝達方法", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_RiceSanchiMethodに差し替え)
Function afCreateSQL_Where_RiceSanchiMethod(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xIdx
	Dim xSql
	Dim xarrTemp
	afCreateSQL_Where_RiceSanchiMethod = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, xWorkIndex) <> "" Then
		xarrTemp = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, xWorkIndex), ",")
		For xIdx = 0 To UBound(xarrTemp)
			If xSql <> "" Then
				xSql = xSql & " OR "
			End If
			xSql = xSql & " TBL_検索対象.産地情報伝達方法 Like '%" & xarrTemp(xIdx) & "%'"
		Next
		xSql = " AND (" & xSql & ")"
	End If
	
	afCreateSQL_Where_RiceSanchiMethod = xSql
End Function

Sub asCreateSQL_Where_RiceSanchiMethod(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xSql
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, vintWorkIndex) <> "" Then
		xarrTemp = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHIMETHOD, vintWorkIndex), ",")
		For xIdx = 0 To UBound(xarrTemp)
			If xSql <> "" Then
				xSql = xSql & " OR "
			End If
			xSql = xSql & " TBL_検索対象.産地情報伝達方法 Like ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 102)	'産地情報伝達方法:Varchar(100)
		Next
		xSql = " AND (" & xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
