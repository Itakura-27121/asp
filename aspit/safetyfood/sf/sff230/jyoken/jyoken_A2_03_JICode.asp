<!-- Rev12.11.6 jyoken_A2_03_JICode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_JICode_From
Dim xstrInitJyoken_JICode_To
Dim xstrInitJyoken_JICode_Multi
Dim xintInitJyoken_JICode_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_JICode()
	afInitialize_Jyoken_JICode = False
	
	'初期値をセット
	xstrInitJyoken_JICode_From  = ""
	xstrInitJyoken_JICode_To    = ""
	xstrInitJyoken_JICode_Multi = ""
	xintInitJyoken_JICode_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_JICode_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_KUBUN, 0))
		xstrInitJyoken_JICode_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, 0)
		xstrInitJyoken_JICode_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_TO, 0)
		'複数指定の場合リストを取得
		If xintInitJyoken_JICode_Kubun = P_CON_SEARCH_KUBUN_CODE_MULTI Then
			Dim xIdx
			Dim xSql
			Dim xTempCnt
			Dim xTempTbl()
			xSql = ""
			xSql = xSql & "SELECT JIコード"
			xSql = xSql & "  FROM WM_DFS検索条件_JIコード"
			xSql = xSql & " WHERE SESSIONID       = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時        = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "   AND 検索ID          =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, 0)
			'SQL実行
			Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afInitialize_Jyoken_JICode(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				Case SQL_SUCCESS
					For xIdx = 0 To UBound(xTempTbl, 2)
						If xIdx <> 0 Then
							xstrInitJyoken_JICode_Multi = xstrInitJyoken_JICode_Multi & "\r\n"	'←JavaScript上での初期値のため、"\r\n"で改行
						End If
						xstrInitJyoken_JICode_Multi = xstrInitJyoken_JICode_Multi & xTempTbl(0, xIdx)
					Next
			End Select
		End If
	End If
	
	'正常終了
	afInitialize_Jyoken_JICode = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_JICode()
%>
<span style="width:100px;">
<textarea           name="txtJICodeMulti" id="txtJICodeMulti" rows="5" style="display:none; width:140px; ime-mode:disabled;"></textarea>
<input type="text"  name="txtJICodeFrom"  id="txtJICodeFrom"    value="" maxlength="8" style="width:140px; ime-mode:disabled;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtJICodeTo"    id="txtJICodeTo"      value="" maxlength="8" style="width:140px; ime-mode:disabled;">
<input type="radio"  name="rdoJICodeKubun" id="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" >値指定</label>
<input type="radio"  name="rdoJICodeKubun" id="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"         ><label for="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"  >複数指定</label>
<input type="radio"  name="rdoJICodeKubun" id="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>"       ><label for="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
<input type="radio"  name="rdoJICodeKubun" id="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  >範囲指定</label>
<input type="hidden" name="txtJICodeTemp"  id="txtJICodeTemp">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_JICode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_JICode() {
	$("#txtJICodeFrom").val("<%= xstrInitJyoken_JICode_From%>");
	$("#txtJICodeTo").val("<%= xstrInitJyoken_JICode_To%>");
	$("#txtJICodeMulti").val("<%= xstrInitJyoken_JICode_Multi%>");
	$("#rdoJICodeKubun_<%= xintInitJyoken_JICode_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoJICodeKubun]").click(function(){
		$("#txtJICodeFrom").show();
		$("#txtJICodeMulti").hide();
		$("#txtJICodeTo").attr("disabled", "true");
		$("#txtJICodeTo").addClass("txtDisabled");
		switch ($(this).attr("id")) {
			case "rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>":
				$("#txtJICodeFrom").hide();
				$("#txtJICodeMulti").show();
				break;
			case "rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtJICodeTo").removeAttr("disabled");
				$("#txtJICodeTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_JICode() {
	$("#hidJICodeKubun").val( $("input[name=rdoJICodeKubun]:checked").val() );
	// 区分別に処理を実行
	switch (parseInt($("#hidJICodeKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			// Fromのみ入力チェック
			$("#txtJICodeFrom").val($.trim($("#txtJICodeFrom").val()));
			if (cfValidateHankakuLength_ById("txtJICodeFrom", 8)       == false) { return false; }
			if (cfValidateIsSyokuzaiCd_ById("txtJICodeFrom", "", true) == false) { return false; }
			$("#hidJICodeFrom").val( $("#txtJICodeFrom").val() );
			apInputJyokenCount += (($("#hidJICodeFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			// From、Toを入力チェック
			$("#txtJICodeFrom").val($.trim($("#txtJICodeFrom").val()));
			$("#txtJICodeTo").val($.trim($("#txtJICodeTo").val()));
			if (cfValidateHankakuLength_ById("txtJICodeFrom", 8)       == false) { return false; }
			if (cfValidateIsSyokuzaiCd_ById("txtJICodeFrom", "", true) == false) { return false; }
			if (cfValidateHankakuLength_ById("txtJICodeTo", 8)         == false) { return false; }
			if (cfValidateIsSyokuzaiCd_ById("txtJICodeTo", "", true)   == false) { return false; }
			if (cfValidateNumCompare_ById("txtJICodeFrom", "txtJICodeTo") == false) { return false; }
			$("#hidJICodeFrom" ).val( $("#txtJICodeFrom").val() );
			$("#hidJICodeTo"   ).val( $("#txtJICodeTo").val() );
			apInputJyokenCount += ((($("#hidJICodeFrom").val()=="") && (($("#hidJICodeTo").val()==""))) ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var xTemp = $("#txtJICodeMulti").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			var xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
					$("#txtJICodeTemp").val( $.trim(xTempArray[i]) );
					if (cfValidateHankakuLength_ById("txtJICodeTemp", 8)       == false) { $("#txtJICodeMulti").focus(); return false; }
					if (cfValidateIsSyokuzaiCd_ById("txtJICodeTemp", "", true) == false) { $("#txtJICodeMulti").focus(); return false; }
				} else {
					xTempArray.splice(i, 1);
				}
			}
			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				$("#txtJICodeMulti").focus();
				return false;
			}
			$("#hidJICodeMulti").val( xTempArray.join(",") );
			apInputJyokenCount += (($("#hidJICodeMulti").val()=="") ? 0 : 1);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidJICodeMulti").val()=="") {
				$("#hidJICodeKubun").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#hidJICodeFrom").val("");
			}
			break;
	}
	// チェックＯＫ
	return true;
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_JICode()
%>
, hidJICodeFrom  : $("#hidJICodeFrom" ).val()
, hidJICodeTo    : $("#hidJICodeTo"   ).val()
, hidJICodeMulti : $("#hidJICodeMulti").val()
, hidJICodeKubun : $("#hidJICodeKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_JICode()
%>
<input type="hidden" id="hidJICodeFrom"  name="hidJICodeFrom"  value="">
<input type="hidden" id="hidJICodeTo"    name="hidJICodeTo"    value="">
<input type="hidden" id="hidJICodeMulti" name="hidJICodeMulti" value="">
<input type="hidden" id="hidJICodeKubun" name="hidJICodeKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_JICode()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xIdx)
			Case P_CON_SEARCH_KUBUN_CODE_MULTI
				'ワークテーブルから複数入力値を取得
				xSql = ""
				xSql = xSql & "SELECT JIコード"
				xSql = xSql & "  FROM WM_DFS検索条件_JIコード"
				xSql = xSql & " WHERE SESSIONID       = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時        = '" & agstrDefault_WorkDateTime & "'"
				xSql = xSql & "   AND 検索ID          =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx)
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, True)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_JICODE(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Exit Sub
					Case SQL_DATA_NONE
						Exit Sub
					Case SQL_SUCCESS
						For xJdx = 0 To UBound(xTempTbl, 2)
							If xJdx <> 0 Then
								xStr = xStr & ", "
							End If
							xStr = xStr & xTempTbl(0, xJdx)
						Next
				End Select
			Case P_CON_SEARCH_KUBUN_CODE_FORWARD
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xIdx) <> "" Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xIdx) & "*"
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("ＪＩｺｰﾄﾞ", xStr)
	Next

End Sub
%>



<%
'SQLの条件文を作成する
Function afCreateSQL_Where_JICode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_JICode = ""
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_S.JIコード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) & "'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_MULTI
			xSql = xSql & " AND EXISTS (SELECT 'X'"
			xSql = xSql & "               FROM WM_DFS検索条件_JIコード"
			xSql = xSql & "              WHERE WM_DFS検索条件_JIコード.SESSIONID = '" & xSessionId & "'"
			xSql = xSql & "                AND WM_DFS検索条件_JIコード.作成日時  = '" & xWorkDateTime & "'"
			xSql = xSql & "                AND WM_DFS検索条件_JIコード.検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xWorkIndex)
			xSql = xSql & "                AND TBL_検索対象_S.JIコード = WM_DFS検索条件_JIコード.JIコード"
			xSql = xSql & "            )"
		Case P_CON_SEARCH_KUBUN_CODE_FORWARD
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_S.JIコード Like '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) & "%'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_S.JIコード >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_FROM, xWorkIndex) & "'"
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_TO, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_S.JIコード <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JICODE_TO, xWorkIndex) & "'"
			End If
	End Select
	
	afCreateSQL_Where_JICode = xSql
End Function
%>
