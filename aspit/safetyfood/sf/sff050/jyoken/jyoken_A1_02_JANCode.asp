<!-- Rev 16.9.26 jyoken_A1_02_JANCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_JANCode_From
Dim xstrInitJyoken_JANCode_To
Dim xstrInitJyoken_JANCode_Multi
Dim xintInitJyoken_JANCode_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_JANCode()
	afInitialize_Jyoken_JANCode = False
	'初期値をセット
	xstrInitJyoken_JANCode_From  = ""
	xstrInitJyoken_JANCode_To    = ""
	xstrInitJyoken_JANCode_Multi = ""
	xintInitJyoken_JANCode_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_JANCode_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_KUBUN, 0))
		xstrInitJyoken_JANCode_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, 0)
		xstrInitJyoken_JANCode_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_TO, 0)
		'複数指定の場合リストを取得
		If xintInitJyoken_JANCode_Kubun = P_CON_SEARCH_KUBUN_CODE_MULTI Then
			Dim xIdx
			Dim xSql
			Dim xParameterList
			Dim xTempCnt
			Dim xTempTbl()
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & "SELECT JANコード"
			xSql = xSql & "  FROM WM_DFS検索条件_JANコード WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID       = ?"
			xSql = xSql & "   AND 作成日時        = ?"
			xSql = xSql & "   AND 検索ID          = ?"
            If CLng(Trim(CStr(Request("hidOrderTarget")))) = P_CON_HYOJIJUN_SHITEI_CODE Then
                xSql = xSql & " ORDER BY 指定順"
            End If
			'SQL実行
			Call xParameterList.AddVarchar(Session.SessionID, 20)								'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)						'作成日時:Varchar(19)
			Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, 0), 3, 0)	'検索ID:Numeric(3, 0)
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Jyoken_JANCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					Set xParameterList = Nothing
					Exit Function
				Case SQL_SUCCESS
					For xIdx = 0 To UBound(xTempTbl, 2)
						If xIdx <> 0 Then
							xstrInitJyoken_JANCode_Multi = xstrInitJyoken_JANCode_Multi & "\r\n"	'←JavaScript上での初期値のため、"\r\n"で改行
						End If
						xstrInitJyoken_JANCode_Multi = xstrInitJyoken_JANCode_Multi & xTempTbl(0, xIdx)
					Next
			End Select
			Set xParameterList = Nothing
		End If
	End If
	'正常終了
	afInitialize_Jyoken_JANCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_JANCode()
%>
<span style="width:100px;">
<textarea           name="txtJANCodeMulti" id="txtJANCodeMulti" rows="5" style="display:none; width:140px; ime-mode:disabled;"></textarea>
<input type="text"  name="txtJANCodeFrom"  id="txtJANCodeFrom"    value="" maxlength="13" style="width:140px; ime-mode:disabled;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtJANCodeTo"    id="txtJANCodeTo"      value="" maxlength="13" style="width:140px; ime-mode:disabled;">
<input type="radio"  name="rdoJANCodeKubun" id="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" >値指定  </label>
<input type="radio"  name="rdoJANCodeKubun" id="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"         ><label for="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"  >複数指定</label>
<input type="radio"  name="rdoJANCodeKubun" id="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>"       ><label for="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
<input type="radio"  name="rdoJANCodeKubun" id="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  >範囲指定</label>
<input type="hidden" name="txtJANCodeTemp"  id="txtJANCodeTemp">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_JANCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_JANCode() {
	$("#txtJANCodeFrom").val("<%= xstrInitJyoken_JANCode_From%>");
	$("#txtJANCodeTo").val("<%= xstrInitJyoken_JANCode_To%>");
	$("#txtJANCodeMulti").val("<%= xstrInitJyoken_JANCode_Multi%>");
	$("#rdoJANCodeKubun_<%= xintInitJyoken_JANCode_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoJANCodeKubun]").click(function(){
		$("#txtJANCodeFrom").show();
		$("#txtJANCodeMulti").hide();
		$("#txtJANCodeTo").attr("disabled", "true");
		$("#txtJANCodeTo").addClass("txtDisabled");
		switch ($(this).attr("id")) {
			case "rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>":
				$("#txtJANCodeFrom").hide();
				$("#txtJANCodeMulti").show();
				break;
			case "rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtJANCodeTo").removeAttr("disabled");
				$("#txtJANCodeTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_JANCode() {
	$("#hidJANCodeKubun").val( $("input[name=rdoJANCodeKubun]:checked").val() );
	// 区分別に処理を実行
	switch (parseInt($("#hidJANCodeKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			// Fromのみ入力チェック
			$("#txtJANCodeFrom").val($.trim($("#txtJANCodeFrom").val()));
			if (csFuncChkLength($("#txtJANCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtJANCodeFrom")[0], "", true) == false) { return false; }
			$("#hidJANCodeFrom").val( $("#txtJANCodeFrom").val() );
			apInputJyokenCount += (($("#hidJANCodeFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			// From、Toを入力チェック
			$("#txtJANCodeFrom").val($.trim($("#txtJANCodeFrom").val()));
			$("#txtJANCodeTo").val($.trim($("#txtJANCodeTo").val()));
			if (csFuncChkLength($("#txtJANCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtJANCodeFrom")[0], "", true) == false) { return false; }
			if (csFuncChkLength($("#txtJANCodeTo")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtJANCodeTo")[0], "", true) == false) { return false; }
			$("#hidJANCodeFrom" ).val( $("#txtJANCodeFrom").val() );
			$("#hidJANCodeTo"   ).val( $("#txtJANCodeTo").val() );
			apInputJyokenCount += ((($("#hidJANCodeFrom").val()=="") && (($("#hidJANCodeTo").val()==""))) ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var xTemp = $("#txtJANCodeMulti").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTemp = xTemp.replace(/ |　/g, "");
			xTemp = xTemp.replace(/,+/g, ",");
			xTemp = xTemp.replace(/^,/g, "");
			xTemp = xTemp.replace(/,$/g, "");
			var xTempArray = xTemp.split(",");
			for (var i=0; i < xTempArray.length; i++) {
			    $("#txtJANCodeTemp").val( $.trim(xTempArray[i]) );
			    if (cfValidateLength($("#txtJANCodeTemp")[0], 13) == false) { $("#txtJANCodeMulti").focus(); return false; }
			    if (cfValidateIsSyokuzaiCd($("#txtJANCodeTemp")[0], "", true) == false) { $("#txtJANCodeMulti").focus(); return false; }
			    xTempArray[i] = $("#txtJANCodeTemp").val();
			}
			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				$("#txtJANCodeMulti").focus();
				return false;
	        }
	        $("#txtJANCodeMulti").val( xTempArray.join("\n") );
			$("#hidJANCodeMulti").val( xTempArray.join(",") );
			apInputJyokenCount += (($("#hidJANCodeMulti").val()=="") ? 0 : 1);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidJANCodeMulti").val()=="") {
				$("#hidJANCodeKubun").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#hidJANCodeFrom").val("");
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
Sub asCreateHtml_AjaxPost_JANCode()
%>
, hidJANCodeFrom  : $("#hidJANCodeFrom" ).val()
, hidJANCodeTo    : $("#hidJANCodeTo"   ).val()
, hidJANCodeMulti : $("#hidJANCodeMulti").val()
, hidJANCodeKubun : $("#hidJANCodeKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_JANCode()
%>
<input type="hidden" id="hidJANCodeFrom"  name="hidJANCodeFrom"  value="">
<input type="hidden" id="hidJANCodeTo"    name="hidJANCodeTo"    value="">
<input type="hidden" id="hidJANCodeMulti" name="hidJANCodeMulti" value="">
<input type="hidden" id="hidJANCodeKubun" name="hidJANCodeKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_JANCode()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, xIdx)
			Case P_CON_SEARCH_KUBUN_CODE_MULTI
				'ワークテーブルから複数入力値を取得
				If Not cfConnectDatabaseSecond Then
					Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_JANCode(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
					Exit Sub
				End If
				Set xParameterList = New ParameterList
				xSql = ""
				xSql = xSql & "SELECT JANコード"
				xSql = xSql & "  FROM WM_DFS検索条件_JANコード WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID       = ?"
				xSql = xSql & "   AND 作成日時        = ?"
				xSql = xSql & "   AND 検索ID          = ?"
				Call xParameterList.AddVarchar(Session.SessionID, 20)								'SESSIONID:Varchar(20)
				Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)						'作成日時:Varchar(19)
				Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx), 3, 0)	'検索ID:Numeric(3, 0)
				'SQL実行
				Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_JANCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
					Case SQL_NG
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_DATA_NONE
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_SUCCESS
						For xJdx = 0 To UBound(xTempTbl, 2)
							If xJdx <> 0 Then
								xStr = xStr & ", "
							End If
							xStr = xStr & xTempTbl(0, xJdx)
						Next
				End Select
				Set xParameterList = Nothing
				Call cfCloseDatabase
			Case P_CON_SEARCH_KUBUN_CODE_FORWARD
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, xIdx) <> "" Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, xIdx) & "*"
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("ＪＡＮｺｰﾄﾞ", xStr)
	Next
	
End Sub

'SQLの条件文を作成する
Sub asCreateSQL_Where_JANCode(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByVal vintShiteiCodeKbn, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.共通商品コード = ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex), 14)	'共通商品コード:Varchar(14)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If vintShiteiCodeKbn = 0 Or vintShiteiCodeKbn = 1 Then
			    xSql = xSql & " AND EXISTS "
			    xSql = xSql & "(SELECT *"
			    xSql = xSql & "   FROM WM_DFS検索条件_JANコード WITH(NOLOCK)"
			    xSql = xSql & "  WHERE WM_DFS検索条件_JANコード.SESSIONID = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_JANコード.作成日時  = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_JANコード.検索ID    = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_JANコード.JANコード = TBL_検索対象.共通商品コード"
			    xSql = xSql & ")"
			    Call rSqlControlInfo.AddCommonSql(xSql)
			    Call rSqlControlInfo.AddCommonVarchar(vstrSessionId, 20)												'SESSIONID:Varchar(20)
			    Call rSqlControlInfo.AddCommonVarchar(vstrWorkDateTime, 19)												'作成日時:Varchar(19)
			    Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, vintWorkIndex), 3, 0)	'検索ID:Numeric(3, 0)
            End If
		Case P_CON_SEARCH_KUBUN_CODE_FORWARD
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.共通商品コード Like ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex) & "%", 15)	'共通商品コード:Varchar(14)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.共通商品コード >= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_FROM, vintWorkIndex), 14)	'共通商品コード:Varchar(14)
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_TO, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.共通商品コード <= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANCODE_TO, vintWorkIndex), 14)	'共通商品コード:Varchar(14)
			End If
	End Select
	
End Sub
%>
