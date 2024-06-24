<!-- Rev 24.06.17 jyoken_C1_01_Allergen.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Allergen
Dim xintInitJyoken_AllergenKbn
Dim xintInitJyoken_AllergenContami

'アレルゲン情報保持配列
' 列0 : ID
' 列1 : 名称
Dim apintAllergenCnt
Dim aparrAllergenTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Allergen()
	afInitialize_Jyoken_Allergen = False
	'初期値をセット
	xstrInitJyoken_Allergen        = ""
	xintInitJyoken_AllergenKbn     = 1
	xintInitJyoken_AllergenContami = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_Allergen        = "," & Replace(Trim(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, 0)), " ", "") & ","
		xintInitJyoken_AllergenKbn     = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_KUBUN, 0))
		xintInitJyoken_AllergenContami = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_Allergen = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Allergen()
%>
<input type="radio" name="rdoAllergenKubun" id="rdoAllergenKubun_1" value="1" checked><label for="rdoAllergenKubun_1">含む</label>
<input type="radio" name="rdoAllergenKubun" id="rdoAllergenKubun_2" value="2"        ><label for="rdoAllergenKubun_2">含まない</label>
<input type="radio" name="rdoAllergenKubun" id="rdoAllergenKubun_0" value="0"        ><label for="rdoAllergenKubun_0">未入力</label>
&nbsp;&nbsp;&nbsp;&nbsp;
<input type="checkbox" name="chkAllergenContami" id="chkAllergenContami" value="1"><label for="chkAllergenContami">製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起</label>
<br>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_1"  value="1" ><label for="chkAllergenTarget_1" ><%= afConvertAllergenCodeToName(1)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_2"  value="2" ><label for="chkAllergenTarget_2" ><%= afConvertAllergenCodeToName(2)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_3"  value="3" ><label for="chkAllergenTarget_3" ><%= afConvertAllergenCodeToName(3)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_4"  value="4" ><label for="chkAllergenTarget_4" ><%= afConvertAllergenCodeToName(4)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_5"  value="5" ><label for="chkAllergenTarget_5" ><%= afConvertAllergenCodeToName(5)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_9"  value="9" ><label for="chkAllergenTarget_9" ><%= afConvertAllergenCodeToName(9)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_11" value="11"><label for="chkAllergenTarget_11"><%= afConvertAllergenCodeToName(11)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_6"  value="6" ><label for="chkAllergenTarget_6" ><%= afConvertAllergenCodeToName(6)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_7"  value="7" ><label for="chkAllergenTarget_7" ><%= afConvertAllergenCodeToName(7)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_8"  value="8" ><label for="chkAllergenTarget_8" ><%= afConvertAllergenCodeToName(8)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_10" value="10"><label for="chkAllergenTarget_10"><%= afConvertAllergenCodeToName(10)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_12" value="12"><label for="chkAllergenTarget_12"><%= afConvertAllergenCodeToName(12)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_13" value="13"><label for="chkAllergenTarget_13"><%= afConvertAllergenCodeToName(13)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_14" value="14"><label for="chkAllergenTarget_14"><%= afConvertAllergenCodeToName(14)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_15" value="15"><label for="chkAllergenTarget_15"><%= afConvertAllergenCodeToName(15)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_16" value="16"><label for="chkAllergenTarget_16"><%= afConvertAllergenCodeToName(16)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_17" value="17"><label for="chkAllergenTarget_17"><%= afConvertAllergenCodeToName(17)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_18" value="18"><label for="chkAllergenTarget_18"><%= afConvertAllergenCodeToName(18)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_19" value="19"><label for="chkAllergenTarget_19"><%= afConvertAllergenCodeToName(19)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_20" value="20"><label for="chkAllergenTarget_20"><%= afConvertAllergenCodeToName(20)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_21" value="21"><label for="chkAllergenTarget_21"><%= afConvertAllergenCodeToName(21)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_22" value="22"><label for="chkAllergenTarget_22"><%= afConvertAllergenCodeToName(22)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_23" value="23"><label for="chkAllergenTarget_23"><%= afConvertAllergenCodeToName(23)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_24" value="24"><label for="chkAllergenTarget_24"><%= afConvertAllergenCodeToName(24)%></label></span>
<span class="AllergenCheckLine"><input type="checkbox" name="chkAllergenTarget" id="chkAllergenTarget_25" value="25"><label for="chkAllergenTarget_25"><%= afConvertAllergenCodeToName(25)%></label></span>
<span style="clear:both;"></span>
<%
End Sub
%>

<%
'条件入力用のHTMLを生成する(ヘッダ部)
Sub asCreateHtml_JyokenInput_Allergen_Header()
%>
<br><input type="checkbox" id="chkAllergenChecker" onclick="cfCheckAllergen(this.checked);"><label for="chkAllergenChecker">全選択/全解除</label>
<%
End Sub
%>


<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Allergen()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Allergen() {
	$("#rdoAllergenKubun_<%= xintInitJyoken_AllergenKbn%>").attr("checked", true);
	$("#chkAllergenContami").attr("checked", <%If xintInitJyoken_AllergenContami = 1 Then%>true<%Else%>false<%End If%>);
	<%For xIdx = 1 To 25%>
	$("#chkAllergenTarget_<%= xIdx%>").attr("checked", <%If InStr(xstrInitJyoken_Allergen, "," & CStr(xIdx) & ",") <> 0 Then%>true<%Else%>false<%End If%>);
	<%Next%>
}
// アレルゲンの全選択/解除処理
function cfCheckAllergen(xCheked) {
	if (xCheked == true) {
		$(".AllergenCheckLine input").attr("checked", "checked");
	} else {
		$(".AllergenCheckLine input").removeAttr("checked");
	}
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Allergen() {
	$("#hidAllergenKubun").val( $("input[name=rdoAllergenKubun]:checked").val() );
	$("#hidAllergenContami").val( "0" );
	if ($("#chkAllergenContami").attr("checked") == true) {
		$("#hidAllergenContami").val( $("#chkAllergenContami").val() );
	}
	xTempArray = new Array();
	$("input[name=chkAllergenTarget]:checked").each(function(){
		xTempArray.push($(this).val());
	});
	$("#hidAllergenTarget").val( xTempArray.join(",") );
	apInputJyokenCount += (($("#hidAllergenTarget").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Allergen()
%>
, hidAllergenKubun : $("#hidAllergenKubun").val()
, hidAllergenContami : $("#hidAllergenContami").val()
, hidAllergenTarget : $("#hidAllergenTarget").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Allergen()
%>
<input type="hidden" id="hidAllergenKubun"   name="hidAllergenKubun"   value="1">
<input type="hidden" id="hidAllergenContami" name="hidAllergenContami" value="0">
<input type="hidden" id="hidAllergenTarget"  name="hidAllergenTarget"  value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Allergen()
	Dim xIdx
	Dim xStr
	Dim xCodeArray
	Dim xCode
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, xIdx) <> "" Then
			xCodeArray = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, xIdx), ",")
			xStr = ""
			For Each xCode In xCodeArray
				If xStr <> "" Then
					xStr = xStr & ", "
				End If
				xStr = xStr & afConvertAllergenCodeToName(xCode)
			Next
			Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_KUBUN, xIdx)
				Case "1" : xStr = xStr & " (含む)"
				Case "2" : xStr = xStr & " (含まない)"
				Case "0" : xStr = xStr & " (未入力)"
			End Select
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_FLAG, xIdx) = "1" Then
			xStr = xStr & " (ｺﾝﾀﾐ注意喚起を含む)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("ｱﾚﾙｹﾞﾝ", xStr)
		End If
	Next
	
End Sub
%>

<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Allergenに差し替え)
Function afCreateSQL_Where_Allergen(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xIdx
	Dim xSql
	Dim xarrTemp
	Dim xAllergenName
	afCreateSQL_Where_Allergen = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, xWorkIndex) <> "" Then
		xarrTemp = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, xWorkIndex), ",")
		For xIdx = 0 To UBound(xarrTemp)
			xAllergenName = afConvertAllergenCodeToName(xarrTemp(xIdx))
			xSql = xSql & " AND TBL_検索対象.[アレルギー物質:" & xAllergenName & "] = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_KUBUN, xWorkIndex) & "'"
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_FLAG, xWorkIndex) = "1" Then
				xSql = xSql & " AND TBL_検索対象.製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起 Like '%" & xAllergenName & "%'"
			End If
		Next
	End If
	
	afCreateSQL_Where_Allergen = xSql
End Function

Sub asCreateSQL_Where_Allergen(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xSql
	Dim xarrTemp
	Dim xAllergenName
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, vintWorkIndex) <> "" Then
		xarrTemp = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN, vintWorkIndex), ",")
		For xIdx = 0 To UBound(xarrTemp)
			xAllergenName = afConvertAllergenCodeToName(xarrTemp(xIdx))
			xSql = xSql & " AND TBL_検索対象.[アレルギー物質:" & xAllergenName & "] = ?"
			Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_KUBUN, vintWorkIndex), 1)	'アレルギー物質:XXXXXX:Varchar(1)
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALLERGEN_FLAG, vintWorkIndex) = "1" Then
				xSql = xSql & " AND TBL_検索対象.製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起 Like ?"
				Call rSqlControlInfo.AddCommonVarchar("%" & xAllergenName & "%", 502)	'製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起:Varchar(500)
			End If
		Next
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>


<%
Function afConvertAllergenCodeToName(xCode)
	Dim xAllergenName
	xAllergenName = ""
	Select Case CStr(xCode)
		Case "1"  : xAllergenName = "小麦"
		Case "2"  : xAllergenName = "そば"
		Case "3"  : xAllergenName = "卵"
		Case "4"  : xAllergenName = "乳"
		Case "5"  : xAllergenName = "落花生"
		Case "9"  : xAllergenName = "えび"
		Case "11" : xAllergenName = "かに"
		Case "6"  : xAllergenName = "あわび"
		Case "7"  : xAllergenName = "いか"
		Case "8"  : xAllergenName = "いくら"
		Case "10" : xAllergenName = "オレンジ"
		Case "12"
			If cfEqDeviceType(G_CON_DEVICE_PC) Then
				xAllergenName = "ｷｳｲﾌﾙｰﾂ"
			Else
				xAllergenName = "ｷｳｲﾌﾙｰﾂ"
			End If
		Case "13" : xAllergenName = "牛肉"
		Case "14" : xAllergenName = "くるみ"
		Case "15" : xAllergenName = "さけ"
		Case "16" : xAllergenName = "さば"
		Case "17" : xAllergenName = "大豆"
		Case "18" : xAllergenName = "鶏肉"
		Case "19" : xAllergenName = "豚肉"
		Case "20" : xAllergenName = "まつたけ"
		Case "21" : xAllergenName = "もも"
		Case "22" : xAllergenName = "やまいも"
		Case "23" : xAllergenName = "りんご"
		Case "24" : xAllergenName = "ゼラチン"
		Case "25" : xAllergenName = "バナナ"
	End Select
	afConvertAllergenCodeToName = xAllergenName
End Function
%>
