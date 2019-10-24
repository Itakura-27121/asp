<!-- Rev12.11.6 jyoken_A1_01_MitumoriNumber.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MitumoriNumber_From
Dim xstrInitJyoken_MitumoriNumber_To
Dim xstrInitJyoken_MitumoriNumber_Multi
Dim xintInitJyoken_MitumoriNumber_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MitumoriNumber()
	afInitialize_Jyoken_MitumoriNumber = False
	'初期値をセット
	xstrInitJyoken_MitumoriNumber_From  = ""
	xstrInitJyoken_MitumoriNumber_To    = ""
	xstrInitJyoken_MitumoriNumber_Multi = ""
	xintInitJyoken_MitumoriNumber_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_MitumoriNumber_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_KUBUN, 0))
		xstrInitJyoken_MitumoriNumber_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, 0)
		xstrInitJyoken_MitumoriNumber_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_TO, 0)
		'複数指定の場合リストを取得
		If xintInitJyoken_MitumoriNumber_Kubun = P_CON_SEARCH_KUBUN_CODE_MULTI Then
			Dim xIdx
			Dim xSql
			Dim xTempCnt
			Dim xTempTbl()
			xSql = ""
			xSql = xSql & "SELECT 見積書番号"
			xSql = xSql & "  FROM WUR_K_見積検索条件_見積書番号"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "   AND 検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, 0)
			'SQL実行
			Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afInitialize_Jyoken_MitumoriNumber(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				Case SQL_SUCCESS
					For xIdx = 0 To UBound(xTempTbl, 2)
						If xIdx <> 0 Then
							xstrInitJyoken_MitumoriNumber_Multi = xstrInitJyoken_MitumoriNumber_Multi & "\r\n"	'←JavaScript上での初期値のため、"\r\n"で改行
						End If
						xstrInitJyoken_MitumoriNumber_Multi = xstrInitJyoken_MitumoriNumber_Multi & xTempTbl(0, xIdx)
					Next
			End Select
		End If
	End If
	'正常終了
	afInitialize_Jyoken_MitumoriNumber = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MitumoriNumber()
%>
<span style="width:100px;">
<textarea           name="txtMitumoriNumberMulti" id="txtMitumoriNumberMulti" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
<input type="text"  name="txtMitumoriNumberFrom"  id="txtMitumoriNumberFrom"　value="" maxlength="11" style="width:140px; ime-mode:disabled;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtMitumoriNumberTo"    id="txtMitumoriNumberTo"   value="" maxlength="11" style="width:140px; ime-mode:disabled;">
<input type="radio"  name="rdoMitumoriNumberKubun" id="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" >値指定</label>
<input type="radio"  name="rdoMitumoriNumberKubun" id="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"         ><label for="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"  >複数指定</label>
<input type="radio"  name="rdoMitumoriNumberKubun" id="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>"       ><label for="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
<input type="radio"  name="rdoMitumoriNumberKubun" id="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  >範囲指定</label>
<input type="hidden" name="txtMitumoriNumberTemp"  id="txtMitumoriNumberTemp">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MitumoriNumber()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MitumoriNumber() {
	$("#txtMitumoriNumberFrom").val("<%= xstrInitJyoken_MitumoriNumber_From%>");
	$("#txtMitumoriNumberTo").val("<%= xstrInitJyoken_MitumoriNumber_To%>");
	$("#txtMitumoriNumberMulti").val("<%= xstrInitJyoken_MitumoriNumber_Multi%>");
	$("#rdoMitumoriNumberKubun_<%= xintInitJyoken_MitumoriNumber_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoMitumoriNumberKubun]").click(function(){
		$("#txtMitumoriNumberFrom").show();
		$("#txtMitumoriNumberMulti").hide();
		$("#txtMitumoriNumberTo").attr("disabled", "true");
		$("#txtMitumoriNumberTo").addClass("txtDisabled");
		switch ($(this).attr("id")) {
			case "rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>":
				$("#txtMitumoriNumberFrom").hide();
				$("#txtMitumoriNumberMulti").show();
				break;
			case "rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtMitumoriNumberTo").removeAttr("disabled");
				$("#txtMitumoriNumberTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MitumoriNumber() {
	// 項目が存在しない場合はチェックを行わない
	if ($("#txtMitumoriNumberFrom").length == 0) {
		return true;
	}
	
	$("#hidMitumoriNumberKubun").val( $("input[name=rdoMitumoriNumberKubun]:checked").val() );
	// 区分別に処理を実行
	switch (parseInt($("#hidMitumoriNumberKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			// Fromのみ入力チェック
			if (afValidateIsCode($("#txtMitumoriNumberFrom")[0])            == false) { return false; }
			if (cfValidateHankakuLength($("#txtMitumoriNumberFrom")[0], 11) == false) { return false; }
			$("#hidMitumoriNumberFrom").val( $("#txtMitumoriNumberFrom").val() );
			apInputJyokenCount += (($("#hidMitumoriNumberFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%> :
			// From、Toを入力チェック
			if (afValidateIsCode($("#txtMitumoriNumberFrom")[0])            == false) { return false; }
			if (cfValidateHankakuLength($("#txtMitumoriNumberFrom")[0], 11) == false) { return false; }
			if (afValidateIsCode($("#txtMitumoriNumberTo")[0])              == false) { return false; }
			if (cfValidateHankakuLength($("#txtMitumoriNumberTo")[0], 11)   == false) { return false; }
			if (cfValidateNumCompare_ById("txtMitumoriNumberFrom", "txtMitumoriNumberTo") == false) { return false; }
			$("#hidMitumoriNumberFrom").val( $("#txtMitumoriNumberFrom").val() );
			$("#hidMitumoriNumberTo"   ).val( $("#txtMitumoriNumberTo").val() );
			apInputJyokenCount += ((($("#hidMitumoriNumberFrom").val()=="") && ($("#hidMitumoriNumberTo").val()=="")) ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var xTemp = $("#txtMitumoriNumberMulti").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			var xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
					$("#txtMitumoriNumberTemp").val( $.trim(xTempArray[i]) );
					if (afValidateIsCode($("#txtMitumoriNumberTemp")[0])            == false) { $("#txtMitumoriNumberMulti").focus(); return false; }
					if (cfValidateHankakuLength($("#txtMitumoriNumberTemp")[0], 11) == false) { $("#txtMitumoriNumberMulti").focus(); return false; }
				} else {
					xTempArray.splice(i, 1);
				}
			}
			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				return false;
			}
			$("#hidMitumoriNumberMulti").val( xTempArray.join(",") );
			apInputJyokenCount += (($("#hidMitumoriNumberMulti").val()=="") ? 0 : 1);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidMitumoriNumberMulti").val()=="") {
				$("#hidMitumoriNumberKubun").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#hidMitumoriNumberFrom").val("");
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
Sub asCreateHtml_AjaxPost_MitumoriNumber()
%>
, hidMitumoriNumberFrom  : $("#hidMitumoriNumberFrom" ).val()
, hidMitumoriNumberTo    : $("#hidMitumoriNumberTo"   ).val()
, hidMitumoriNumberMulti : $("#hidMitumoriNumberMulti").val()
, hidMitumoriNumberKubun : $("#hidMitumoriNumberKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MitumoriNumber()
%>
<input type="hidden" id="hidMitumoriNumberFrom"  name="hidMitumoriNumberFrom"  value="">
<input type="hidden" id="hidMitumoriNumberTo"    name="hidMitumoriNumberTo"    value="">
<input type="hidden" id="hidMitumoriNumberMulti" name="hidMitumoriNumberMulti" value="">
<input type="hidden" id="hidMitumoriNumberKubun" name="hidMitumoriNumberKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MitumoriNumber()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xIdx)
			Case P_CON_SEARCH_KUBUN_CODE_MULTI
				'ワークテーブルから複数入力値を取得
				xSql = ""
				xSql = xSql & "SELECT 見積書番号"
				xSql = xSql & "  FROM WUR_K_見積検索条件_見積書番号"
				xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
				xSql = xSql & "   AND 検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx)
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, True)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_MitumoriNumber(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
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
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xIdx) <> "" Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xIdx) & "*"
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("見積書番号", xStr)
	Next
	
End Sub
%>



<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MitumoriNumber(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MitumoriNumber = ""
	
	xSql = ""
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_KUBUN, xWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_H.見積書番号 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) & "'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_MULTI
			xSql = xSql & " AND EXISTS (SELECT 'X'"
			xSql = xSql & "               FROM WUR_K_見積検索条件_見積書番号"
			xSql = xSql & "              WHERE WUR_K_見積検索条件_見積書番号.SESSIONID = '" & xSessionId & "'"
			xSql = xSql & "                AND WUR_K_見積検索条件_見積書番号.作成日時  = '" & xWorkDateTime & "'"
			xSql = xSql & "                AND WUR_K_見積検索条件_見積書番号.検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xWorkIndex)
			xSql = xSql & "                AND TBL_検索対象_H.見積書番号 = WUR_K_見積検索条件_見積書番号.見積書番号"
			xSql = xSql & "            )"
		Case P_CON_SEARCH_KUBUN_CODE_FORWARD
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_H.見積書番号 Like '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) & "%'"
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_H.見積書番号 >= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_FROM, xWorkIndex) & "'"
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_TO, xWorkIndex) <> "" Then
				xSql = xSql & " AND TBL_検索対象_H.見積書番号 <= '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORINUM_TO, xWorkIndex) & "'"
			End If
	End Select
	
	afCreateSQL_Where_MitumoriNumber = xSql
End Function
%>
