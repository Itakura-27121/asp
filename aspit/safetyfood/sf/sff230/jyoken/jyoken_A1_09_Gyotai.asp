<!-- Rev12.11.6 jyoken_A1_09_Gyotai.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Gyotai

'予算グループ情報保持配列
' 列0 : 予算グループコード
' 列1 : 予算グループ名
Dim apintGyotaiCnt
Dim aparrGyotaiTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Gyotai()
Dim xSql
	
	afInitialize_Jyoken_Gyotai = False
	'初期値をセット
	xstrInitJyoken_Gyotai  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		Dim xIdx
		Dim xTempCnt
		Dim xTempTbl()
		xSql = ""
		xSql = xSql & "SELECT 業態コード"
		xSql = xSql & "  FROM WUR_K_見積検索条件_業態コード"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
		xSql = xSql & "   AND 検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, 0)
		'SQL実行
		Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInitialize_Jyoken_Gyotai(jyoken_A1_09_Gyotai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				For xIdx = 0 To UBound(xTempTbl, 2)
					If xIdx <> 0 Then
						xstrInitJyoken_Gyotai = xstrInitJyoken_Gyotai & ","
					End If
					xstrInitJyoken_Gyotai = xstrInitJyoken_Gyotai & xTempTbl(0, xIdx)
				Next
		End Select
	End If

	'業態情報取得
	xSql = ""
	xSql = xSql & "SELECT 業態コード"
	xSql = xSql & "     , 業態名"
	xSql = xSql & "  FROM UM_K業態マスタ"
	xSql = xSql & " WHERE 仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       業態コード"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apintGyotaiCnt, aparrGyotaiTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken_Gyotai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
	End Select
	'正常終了
	afInitialize_Jyoken_Gyotai = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Gyotai()
	Dim xIdx
%>
<select size="4" name="selGyotai" id="selGyotai" class="MultipleSelectBox" onchange="afOnClickSelGyotai(this.value);" multiple>
	<%
	If apintGyotaiCnt > 0 Then
		For xIdx = 0 To UBound(aparrGyotaiTbl, 2)
	%>
	<option value="<%= aparrGyotaiTbl(0, xIdx)%>"><%= aparrGyotaiTbl(1, xIdx)%></option>
	<%
		Next
	End If
	%>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Gyotai()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Gyotai() {
	<%
	If apintJyoken_WorkJyokenCnt = 0 Then
		If xstrInitJyoken_Gyotai <> "" Then
			Dim xArrayGyotai
			xArrayGyotai = Split(xstrInitJyoken_Gyotai, ",")
			For xIdx = UBound(xArrayGyotai) To 0 Step -1
	%>
	$("#selGyotai option[value=\"<%= xArrayGyotai(xIdx)%>\"]").attr("selected", true);
	<%
			Next
		End If
	End If
	%>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Gyotai() {
	if ($("#selGyotai").length != 0) {
		$("#hidGyotai").val( $("#selGyotai").val() );
		apInputJyokenCount += (($("#hidGyotai").val()=="") ? 0 : 1);
	}
}
// クリックで選択、未選択を切替(現在コメントアウト)
var apArraySelectedGyotai = new Array()
function afOnClickSelGyotai(xValue) {
	/*
	if (xValue == "") {
		// リセット押下時
		apArraySelectedGyotai.length = 0;
	} else {
		// 要素クリック時
		for (var val in $("#selGyotai").val()) {
			var i = $.inArray($("#selGyotai").val()[val], apArraySelectedGyotai);
			if (i == -1) {
				// 未選択なので選択値配列に追加
				apArraySelectedGyotai.push($("#selGyotai").val()[val]);
			} else {
				// 選択済みなので選択解除
				apArraySelectedGyotai.splice(i, 1);
			}
		}
		// セレクトボックスの選択状態を変更
		$("#selGyotai").val(apArraySelectedGyotai);
	}
	*/
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Gyotai()
%>
, hidGyotai : $("#hidGyotai").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Gyotai()
%>
<input type="hidden" id="hidGyotai" name="hidGyotai" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Gyotai()
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr

	xSql = ""
	xSql = xSql & "SELECT UM_K業態マスタ.業態名"
	xSql = xSql & "  FROM WUR_K_見積検索条件_業態コード"
	xSql = xSql & " INNER JOIN UM_K業態マスタ"
	xSql = xSql & "    ON UM_K業態マスタ.仕入先CD   = " & Session("wk_ComCd")
	xSql = xSql & "   AND UM_K業態マスタ.業態コード = WUR_K_見積検索条件_業態コード.業態コード"
	xSql = xSql & " WHERE WUR_K_見積検索条件_業態コード.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND WUR_K_見積検索条件_業態コード.作成日時  = '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "   AND WUR_K_見積検索条件_業態コード.検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xIdx)
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, True)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_Gyotai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Sub
	Case SQL_DATA_NONE
		Exit Sub
	Case SQL_SUCCESS
			xStr = ""
			For xIdx2 = 0 To UBound(xTempTbl, 2)
				If xIdx2 <> 0 Then
					xStr = xStr & ", "
				End If
				xStr = xStr & xTempTbl(0, xIdx2)
			Next
		Call asCreateHtml_JyokenDisplay_Common("業態", xStr)
	End Select

End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_Gyotai(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Gyotai = ""

	xSql = ""
	If (Trim(CStr(Request("hidGyotai"))) <> "") Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT 'X' "
		xSql = xSql & "   FROM UM_K得意先マスタ "
		xSql = xSql & "  WHERE TBL_検索対象_H.仕入先CD = UM_K得意先マスタ.仕入先CD "
		xSql = xSql & "    AND TBL_検索対象_H.会計単位 = UM_K得意先マスタ.会計単位 "
		xSql = xSql & "    AND TBL_検索対象_H.得意先コード = UM_K得意先マスタ.得意先コード "
		xSql = xSql & "    AND EXISTS (SELECT 'X'"
		xSql = xSql & "                  FROM WUR_K_見積検索条件_業態コード"
		xSql = xSql & "                 WHERE WUR_K_見積検索条件_業態コード.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "                   AND WUR_K_見積検索条件_業態コード.作成日時  = '" & xWorkDateTime & "'"
		xSql = xSql & "                   AND WUR_K_見積検索条件_業態コード.検索ID    =  " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ID, xWorkIndex)
		xSql = xSql & "                   AND CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','') THEN UM_K得意先マスタ.[新 業態コード]"
		xSql = xSql & "                            WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(TBL_検索対象_H.単価基準日,'/','')"
		xSql = xSql & "                                 AND"
		xSql = xSql & "                                 REPLACE(TBL_検索対象_H.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 業態コード]"
		xSql = xSql & "                       END"
		xSql = xSql & "                       = WUR_K_見積検索条件_業態コード.業態コード"
		xSql = xSql & "               ) "
		xSql = xSql & ") "
		xSql = xSql & " AND TBL_検索対象_H.見積先 = 1 "
	End If
	
	afCreateSQL_Where_Gyotai = xSql
End Function
%>
