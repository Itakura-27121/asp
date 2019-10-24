<!-- Rev 16.9.26 jyoken_A1_01_KKShnCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KKShnCode_From
Dim xstrInitJyoken_KKShnCode_To
Dim xstrInitJyoken_KKShnCode_Multi
Dim xintInitJyoken_KKShnCode_Kubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KKShnCode()
	afInitialize_Jyoken_KKShnCode = False
	'初期値をセット
	xstrInitJyoken_KKShnCode_From  = ""
	xstrInitJyoken_KKShnCode_To    = ""
	xstrInitJyoken_KKShnCode_Multi = ""
	xintInitJyoken_KKShnCode_Kubun = P_CON_SEARCH_KUBUN_CODE_SINGLE
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_KKShnCode_Kubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_KUBUN, 0))
		xstrInitJyoken_KKShnCode_From  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, 0)
		xstrInitJyoken_KKShnCode_To    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_TO, 0)
		'複数指定の場合リストを取得
		If xintInitJyoken_KKShnCode_Kubun = P_CON_SEARCH_KUBUN_CODE_MULTI Then
			Dim xIdx
			Dim xSql
			Dim xParameterList
			Dim xTempCnt
			Dim xTempTbl()
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & "SELECT 自社商品コード"
			xSql = xSql & "  FROM WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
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
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Jyoken_KKShnCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afInitialize_Jyoken_KKShnCode(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Set xParameterList = Nothing
					Exit Function
				Case SQL_SUCCESS
					For xIdx = 0 To UBound(xTempTbl, 2)
						If xIdx <> 0 Then
							xstrInitJyoken_KKShnCode_Multi = xstrInitJyoken_KKShnCode_Multi & "\r\n"	'←JavaScript上での初期値のため、"\r\n"で改行
						End If
						xstrInitJyoken_KKShnCode_Multi = xstrInitJyoken_KKShnCode_Multi & xTempTbl(0, xIdx)
					Next
			End Select
			Set xParameterList = Nothing
		End If
	End If
	'正常終了
	afInitialize_Jyoken_KKShnCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KKShnCode()
%>
<span style="width:100px;">
<textarea           name="txtKKShnCodeMulti" id="txtKKShnCodeMulti" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
<input type="text"  name="txtKKShnCodeFrom"  id="txtKKShnCodeFrom"    value=""  maxlength="13" style="width:140px; ime-mode:disabled;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtKKShnCodeTo"    id="txtKKShnCodeTo"      value=""    maxlength="13" style="width:140px; ime-mode:disabled;">
<input type="radio"  name="rdoKKShnCodeKubun" id="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>"  value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" checked><label for="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>" >値指定</label>
<input type="radio"  name="rdoKKShnCodeKubun" id="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"         ><label for="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>"  >複数指定</label>
<input type="radio"  name="rdoKKShnCodeKubun" id="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>" value="<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>"       ><label for="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>">前方一致</label>
<input type="radio"  name="rdoKKShnCodeKubun" id="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"   value="<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"         ><label for="rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>"  >範囲指定</label>
<input type="hidden" name="txtKKShnCodeTemp"  id="txtKKShnCodeTemp">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KKShnCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KKShnCode() {
	$("#txtKKShnCodeFrom").val("<%= xstrInitJyoken_KKShnCode_From%>");
	$("#txtKKShnCodeTo").val("<%= xstrInitJyoken_KKShnCode_To%>");
	$("#txtKKShnCodeMulti").val("<%= xstrInitJyoken_KKShnCode_Multi%>");
	$("#rdoKKShnCodeKubun_<%= xintInitJyoken_KKShnCode_Kubun%>").attr("checked", true);
}
// 区分選択時処理
$(function(){
	$("*[name=rdoKKShnCodeKubun]").click(function(){
		$("#txtKKShnCodeFrom").show();
		$("#txtKKShnCodeMulti").hide();
		$("#txtKKShnCodeTo").attr("disabled", "true");
		$("#txtKKShnCodeTo").addClass("txtDisabled");
		switch ($(this).attr("id")) {
			case "rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>":
				$("#txtKKShnCodeFrom").hide();
				$("#txtKKShnCodeMulti").show();
				break;
			case "rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>":
				$("#txtKKShnCodeTo").removeAttr("disabled");
				$("#txtKKShnCodeTo").removeClass("txtDisabled");
				break;
		}
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KKShnCode() {
	// 項目が存在しない場合はチェックを行わない
	if ($("#txtKKShnCodeFrom").length == 0) {
		return true;
	}
	
	$("#hidKKShnCodeKubun").val( $("input[name=rdoKKShnCodeKubun]:checked").val() );
	// 区分別に処理を実行
	switch (parseInt($("#hidKKShnCodeKubun").val())) {
		case <%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			// Fromのみ入力チェック
			$("#txtKKShnCodeFrom").val($.trim($("#txtKKShnCodeFrom").val()));
			if (csFuncChkLength($("#txtKKShnCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtKKShnCodeFrom")[0], "", true) == false) { return false; }
			$("#hidKKShnCodeFrom").val( $("#txtKKShnCodeFrom").val() );
			apInputJyokenCount += (($("#hidKKShnCodeFrom").val()=="") ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			// From、Toを入力チェック
			$("#txtKKShnCodeFrom").val($.trim($("#txtKKShnCodeFrom").val()));
			$("#txtKKShnCodeTo").val($.trim($("#txtKKShnCodeTo").val()));
			if (csFuncChkLength($("#txtKKShnCodeFrom")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtKKShnCodeFrom")[0], "", true) == false) { return false; }
			if (csFuncChkLength($("#txtKKShnCodeTo")[0], 13) == false) { return false; }
			if (csFuncChkSyokuzaiCd($("#txtKKShnCodeTo")[0], "", true) == false) { return false; }
			$("#hidKKShnCodeFrom" ).val( $("#txtKKShnCodeFrom").val() );
			$("#hidKKShnCodeTo"   ).val( $("#txtKKShnCodeTo").val() );
			apInputJyokenCount += ((($("#hidKKShnCodeFrom").val()=="") && (($("#hidKKShnCodeTo").val()==""))) ? 0 : 1);
			break;
		case <%= P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var xTemp = $("#txtKKShnCodeMulti").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTemp = xTemp.replace(/ |　/g, "");
			xTemp = xTemp.replace(/,+/g, ",");
			xTemp = xTemp.replace(/^,/g, "");
			xTemp = xTemp.replace(/,$/g, "");
			var xTempArray = xTemp.split(",");
			for (var i=0; i < xTempArray.length; i++) {
				$("#txtKKShnCodeTemp").val( $.trim(xTempArray[i]) );
				if (cfValidateLength($("#txtKKShnCodeTemp")[0], 13) == false) { $("#txtKKShnCodeMulti").focus(); return false; }
				if (cfValidateIsSyokuzaiCd($("#txtKKShnCodeTemp")[0], "", true) == false) { $("#txtKKShnCodeMulti").focus(); return false; }
				xTempArray[i] = $("#txtKKShnCodeTemp").val();
			}
			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				$("#txtKKShnCodeMulti").focus();
				return false;
			}
	        $("#txtKKShnCodeMulti").val( xTempArray.join("\n") );
			$("#hidKKShnCodeMulti").val( xTempArray.join(",") );
			apInputJyokenCount += (($("#hidKKShnCodeMulti").val()=="") ? 0 : 1);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidKKShnCodeMulti").val()=="") {
				$("#hidKKShnCodeKubun").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#hidKKShnCodeFrom").val("");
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
Sub asCreateHtml_AjaxPost_KKShnCode()
%>
, hidKKShnCodeFrom  : $("#hidKKShnCodeFrom" ).val()
, hidKKShnCodeTo    : $("#hidKKShnCodeTo"   ).val()
, hidKKShnCodeMulti : $("#hidKKShnCodeMulti").val()
, hidKKShnCodeKubun : $("#hidKKShnCodeKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KKShnCode()
%>
<input type="hidden" id="hidKKShnCodeFrom"  name="hidKKShnCodeFrom"  value="">
<input type="hidden" id="hidKKShnCodeTo"    name="hidKKShnCodeTo"    value="">
<input type="hidden" id="hidKKShnCodeMulti" name="hidKKShnCodeMulti" value="">
<input type="hidden" id="hidKKShnCodeKubun" name="hidKKShnCodeKubun" value="<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KKShnCode()
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xStr = ""
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_KUBUN, xIdx))
			Case P_CON_SEARCH_KUBUN_CODE_SINGLE
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, xIdx)
			Case P_CON_SEARCH_KUBUN_CODE_MULTI
				'ワークテーブルから複数入力値を取得
				If Not cfConnectDatabaseSecond Then
					Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_KKShnCode(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
					Exit Sub
				End If
				Set xParameterList = New ParameterList
				xSql = ""
				xSql = xSql & "SELECT 自社商品コード"
				xSql = xSql & "  FROM WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID       = ?"
				xSql = xSql & "   AND 作成日時        = ?"
				xSql = xSql & "   AND 検索ID          = ?"
				Call xParameterList.AddVarchar(Session.SessionID, 20)								'SESSIONID:Varchar(20)
				Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)						'作成日時:Varchar(19)
				Call xParameterList.AddNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx), 3, 0)	'検索ID:Numeric(3, 0)
				'SQL実行
				Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_KKShnCode(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
				If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, xIdx) <> "" Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, xIdx) & "*"
				End If
			Case P_CON_SEARCH_KUBUN_CODE_RANGE
				If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_TO, xIdx) <> "") Then
					xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_TO, xIdx)
				End If
		End Select
		Call asCreateHtml_JyokenDisplay_Common("ＫＫ商品ｺｰﾄﾞ", xStr)
	Next
	
End Sub

'SQLの条件文を作成する
Sub asCreateSQL_Where_KKShnCode(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByVal vintShiteiCodeKbn, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_KUBUN, vintWorkIndex))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.自社商品コード = ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex), 13)	'自社商品コード:Varchar(13)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If vintShiteiCodeKbn = 0 Or vintShiteiCodeKbn = 2 Then
			    xSql = xSql & " AND EXISTS "
			    xSql = xSql & "(SELECT *"
			    xSql = xSql & "   FROM WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
			    xSql = xSql & "  WHERE WM_DFS検索条件_自社商品コード.SESSIONID = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_自社商品コード.作成日時  = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_自社商品コード.検索ID    = ?"
			    xSql = xSql & "    AND WM_DFS検索条件_自社商品コード.自社商品コード = TBL_検索対象.自社商品コード"
			    xSql = xSql & ")"
			    Call rSqlControlInfo.AddCommonSql(xSql)
			    Call rSqlControlInfo.AddCommonVarchar(vstrSessionId, 20)												'SESSIONID:Varchar(20)
			    Call rSqlControlInfo.AddCommonVarchar(vstrWorkDateTime, 19)												'作成日時:Varchar(19)
			    Call rSqlControlInfo.AddCommonNumeric(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, vintWorkIndex), 3, 0)	'検索ID:Numeric(3, 0)
            End If
		Case P_CON_SEARCH_KUBUN_CODE_FORWARD
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.自社商品コード Like ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex) & "%", 14)	'自社商品コード:Varchar(13)
			End If
		Case P_CON_SEARCH_KUBUN_CODE_RANGE
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.自社商品コード >= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_FROM, vintWorkIndex), 13)	'自社商品コード:Varchar(13)
			End If
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_TO, vintWorkIndex) <> "" Then
				Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.自社商品コード <= ?")
				Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KKSHNCODE_TO, vintWorkIndex), 13)	'自社商品コード:Varchar(13)
			End If
	End Select
	
End Sub
%>
