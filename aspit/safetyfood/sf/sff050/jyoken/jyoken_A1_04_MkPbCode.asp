<!-- Rev 16.9.26 jyoken_A1_04_MkPbCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MkPbCode_From
Dim xstrInitJyoken_MkPbCode_To
Dim xstrInitJyoken_MkPbCode_Multi
Dim xintInitJyoken_MkPbCode_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MkPbCode()
	afInitialize_Jyoken_MkPbCode = False
	'初期値をセット
	xstrInitJyoken_MkPbCode_From  = ""
	xstrInitJyoken_MkPbCode_To    = ""
	xstrInitJyoken_MkPbCode_Multi = ""
	xintInitJyoken_MkPbCode_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_MkPbCode_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_KUBUN, 0))
		xstrInitJyoken_MkPbCode_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, 0)
		xstrInitJyoken_MkPbCode_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_TO, 0)
		'複数指定の場合リストを取得
		If xintInitJyoken_MkPbCode_Kubun = P_CON_SEARCH_KUBUN_CODE_MULTI Then
			Dim xIdx
			Dim xSql
			Dim xParameterList
			Dim xTempCnt
			Dim xTempTbl()
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & "SELECT メーカープライベートコード"
			xSql = xSql & "  FROM WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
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
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Jyoken_MkPbCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					Set xParameterList = Nothing
					Exit Function
				Case SQL_SUCCESS
					For xIdx = 0 To UBound(xTempTbl, 2)
						If xIdx <> 0 Then
							xstrInitJyoken_MkPbCode_Multi = xstrInitJyoken_MkPbCode_Multi & "\r\n"	'←JavaScript上での初期値のため、"\r\n"で改行
						End If
						xstrInitJyoken_MkPbCode_Multi = xstrInitJyoken_MkPbCode_Multi & xTempTbl(0, xIdx)
					Next
			End Select
			Set xParameterList = Nothing
		End If
	End If
	'正常終了
	afInitialize_Jyoken_MkPbCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MkPbCode()
%>
<span style="width:100px;">
<textarea           name="txtMkPbCodeMulti" id="txtMkPbCodeMulti" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
<input type="text"  name="txtMkPbCodeFrom"  id="txtMkPbCodeFrom"    value="" maxlength="13" style="width:140px; ime-mode:disabled;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtMkPbCodeTo"    id="txtMkPbCodeTo"      value="" maxlength="13" style="width:140px; ime-mode:disabled;">
<input type="radio"  name="rdoMkPbCodeKubun" id="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" >値指定</label>
<input type="radio"  name="rdoMkPbCodeKubun" id="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"         ><label for="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"  >複数指定</label>
<input type="radio"  name="rdoMkPbCodeKubun" id="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>"       ><label for="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
<input type="radio"  name="rdoMkPbCodeKubun" id="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  >範囲指定</label>
<input type="hidden" name="txtMkPbCodeTemp"  id="txtMkPbCodeTemp">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MkPbCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MkPbCode() {
	$("#txtMkPbCodeFrom").val("<%= xstrInitJyoken_MkPbCode_From%>");
	$("#txtMkPbCodeTo").val("<%= xstrInitJyoken_MkPbCode_To%>");
	$("#txtMkPbCodeMulti").val("<%= xstrInitJyoken_MkPbCode_Multi%>");
	$("#rdoMkPbCodeKubun_<%= xintInitJyoken_MkPbCode_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoMkPbCodeKubun]").click(function(){
		$("#txtMkPbCodeFrom").show();
		$("#txtMkPbCodeMulti").hide();
		$("#txtMkPbCodeTo").attr("disabled", "true");
		$("#txtMkPbCodeTo").addClass("txtDisabled");
		switch ($(this).attr("id")) {
			case "rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>":
				$("#txtMkPbCodeFrom").hide();
				$("#txtMkPbCodeMulti").show();
				break;
			case "rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtMkPbCodeTo").removeAttr("disabled");
				$("#txtMkPbCodeTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MkPbCode() {
	$("#hidMkPbCodeKubun").val( $("input[name=rdoMkPbCodeKubun]:checked").val() );
	// 区分別に処理を実行
	switch (parseInt($("#hidMkPbCodeKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			// Fromのみ入力チェック
			$("#txtMkPbCodeFrom").val($.trim($("#txtMkPbCodeFrom").val()));
			if (csFuncChkLength($("#txtMkPbCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtMkPbCodeFrom")[0], "", true) == false) { return false; }
			$("#hidMkPbCodeFrom").val( $("#txtMkPbCodeFrom").val() );
			apInputJyokenCount += (($("#hidMkPbCodeFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			// From、Toを入力チェック
			$("#txtMkPbCodeFrom").val($.trim($("#txtMkPbCodeFrom").val()));
			$("#txtMkPbCodeTo").val($.trim($("#txtMkPbCodeTo").val()));
			if (csFuncChkLength($("#txtMkPbCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtMkPbCodeFrom")[0], "", true) == false) { return false; }
			if (csFuncChkLength($("#txtMkPbCodeTo")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtMkPbCodeTo")[0], "", true) == false) { return false; }
			$("#hidMkPbCodeFrom" ).val( $("#txtMkPbCodeFrom").val() );
			$("#hidMkPbCodeTo"   ).val( $("#txtMkPbCodeTo").val() );
			apInputJyokenCount += ((($("#hidMkPbCodeFrom").val()=="") && (($("#hidMkPbCodeTo").val()==""))) ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var xTemp = $("#txtMkPbCodeMulti").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTemp = xTemp.replace(/ |　/g, "");
			xTemp = xTemp.replace(/,+/g, ",");
			xTemp = xTemp.replace(/^,/g, "");
			xTemp = xTemp.replace(/,$/g, "");
			var xTempArray = xTemp.split(",");
			for (var i=0; i < xTempArray.length; i++) {
			    $("#txtMkPbCodeTemp").val( $.trim(xTempArray[i]) );
			    if (cfValidateLength($("#txtMkPbCodeTemp")[0], 13) == false) { $("#txtMkPbCodeMulti").focus(); return false; }
			    if (cfValidateIsSyokuzaiCd($("#txtMkPbCodeTemp")[0], "", true) == false) { $("#txtMkPbCodeMulti").focus(); return false; }
			    xTempArray[i] = $("#txtMkPbCodeTemp").val();
			}
			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				$("#txtMkPbCodeMulti").focus();
				return false;
			}
	        $("#txtMkPbCodeMulti").val( xTempArray.join("\n") );
	        $("#hidMkPbCodeMulti").val( xTempArray.join(",") );
			apInputJyokenCount += (($("#hidMkPbCodeMulti").val()=="") ? 0 : 1);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidMkPbCodeMulti").val()=="") {
				$("#hidMkPbCodeKubun").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#hidMkPbCodeFrom").val("");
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
Sub asCreateHtml_AjaxPost_MkPbCode()
%>
, hidMkPbCodeFrom  : $("#hidMkPbCodeFrom" ).val()
, hidMkPbCodeTo    : $("#hidMkPbCodeTo"   ).val()
, hidMkPbCodeMulti : $("#hidMkPbCodeMulti").val()
, hidMkPbCodeKubun : $("#hidMkPbCodeKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MkPbCode()
%>
<input type="hidden" id="hidMkPbCodeFrom"  name="hidMkPbCodeFrom"  value="">
<input type="hidden" id="hidMkPbCodeTo"    name="hidMkPbCodeTo"    value="">
<input type="hidden" id="hidMkPbCodeMulti" name="hidMkPbCodeMulti" value="">
<input type="hidden" id="hidMkPbCodeKubun" name="hidMkPbCodeKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MkPbCode()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, xIdx)
			Case P_CON_SEARCH_KUBUN_CODE_MULTI
				'ワークテーブルから複数入力値を取得
				If Not cfConnectDatabaseSecond Then
					Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_MkPbCode(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
					Exit Sub
				End If
				Set xParameterList = New ParameterList
				xSql = ""
				xSql = xSql & "SELECT メーカープライベートコード"
				xSql = xSql & "  FROM WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID       = ?"
				xSql = xSql & "   AND 作成日時        = ?"
				xSql = xSql & "   AND 検索ID          = ?"
				Call xParameterList.AddVarchar(Session.SessionID, 20)								'SESSIONID:Varchar(20)
				Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)						'作成日時:Varchar(19)
				Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx), 3, 0)	'検索ID:Numeric(3, 0)
				'SQL実行
				Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_MkPbCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, xIdx) <> "" Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, xIdx) & "*"
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("ﾒｰｶｰ商品ｺｰﾄﾞ", xStr)
	Next

End Sub

'SQLの条件文を作成する
Sub asCreateSQL_Where_MkPbCode(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByVal vintShiteiCodeKbn, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.メーカープライベートコード = ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex), 14)	'メーカープライベートコード:Varchar(14)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If vintShiteiCodeKbn = 0 Or vintShiteiCodeKbn = 4 Then
			    xSql = xSql & " AND EXISTS "
			    xSql = xSql & "(SELECT *"
			    xSql = xSql & "   FROM WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
			    xSql = xSql & "  WHERE WM_DFS検索条件_メーカープライベートコード.SESSIONID = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_メーカープライベートコード.作成日時  = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_メーカープライベートコード.検索ID    = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_メーカープライベートコード.メーカープライベートコード = TBL_検索対象.メーカープライベートコード"
			    xSql = xSql & ")"
			    Call rSqlControlInfo.AddCommonSql(xSql)
			    Call rSqlControlInfo.AddCommonVarchar(vstrSessionId, 20)												'SESSIONID:Varchar(20)
			    Call rSqlControlInfo.AddCommonVarchar(vstrWorkDateTime, 19)												'作成日時:Varchar(19)
			    Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, vintWorkIndex), 3, 0)	'検索ID:Numeric(3, 0)
            End If
		Case P_CON_SEARCH_KUBUN_CODE_FORWARD
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.メーカープライベートコード Like ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex) & "%", 15)	'メーカープライベートコード:Varchar(14)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.メーカープライベートコード >= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_FROM, vintWorkIndex), 14)	'メーカープライベートコード:Varchar(14)
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_TO, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.メーカープライベートコード <= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKPBCODE_TO, vintWorkIndex), 14)	'メーカープライベートコード:Varchar(14)
			End If
	End Select
	
End Sub
%>
