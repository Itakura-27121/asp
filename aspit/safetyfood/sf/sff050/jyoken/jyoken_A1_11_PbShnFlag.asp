<!-- Rev 16.11.16 jyoken_A1_11_PbShnFlag.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_PbShnFlag
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_PbShnFlag(xIndex)
	afInitialize_Jyoken_PbShnFlag = False
	'初期値をセット
	xstrInitJyoken_PbShnFlag = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_PbShnFlag = "," & CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, 0)) & ","
	Else
		If xIndex = 1 Then
			xstrInitJyoken_PbShnFlag = ",1,3,"
		End If
	End If
	'正常終了
	afInitialize_Jyoken_PbShnFlag = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_PbShnFlag()
%>
<select size="4" name="selIncPbShn" id="selIncPbShn" class="MultipleSelectBox" multiple>
	<option value="1" <%= cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",1,") > 0, "selected", "")%>>ＮＢ</option>
	<option value="2" <%= cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",2,") > 0, "selected", "")%>>ＰＢ</option>
	<option value="3" <%= cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",3,") > 0, "selected", "")%>>留型手印</option>
	<option value="9" <%= cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",9,") > 0, "selected", "")%>>企業ＰＢ</option>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_PbShnFlag()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_PbShnFlag() {
	<% If xstrInitJyoken_PbShnFlag <> "" Then %>
	$("#selIncPbShn option[value='1']").attr("selected", <% = cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",1,") > 0, "true", "false") %>);
	$("#selIncPbShn option[value='2']").attr("selected", <% = cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",2,") > 0, "true", "false") %>);
	$("#selIncPbShn option[value='3']").attr("selected", <% = cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",3,") > 0, "true", "false") %>);
	$("#selIncPbShn option[value='9']").attr("selected", <% = cfIIf(InStr(xstrInitJyoken_PbShnFlag, ",9,") > 0, "true", "false") %>);
	<% End If %>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_PbShnFlag() {
	if ($("#selIncPbShn").length != 0) {
		$("#hidIncPbShn").val( $("#selIncPbShn").val() );
		apInputJyokenCount += (($("#hidIncPbShn").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_PbShnFlag()
%>
, hidIncPbShn : $("#hidIncPbShn").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_PbShnFlag()
%>
<input type="hidden" id="hidIncPbShn" name="hidIncPbShn" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_PbShnFlag()
	Dim xIdx
	Dim xTmp
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, xIdx) <> "" Then
			xTmp = "," & CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, xIdx)) & ","
			xStr = ""
			If InStr(xTmp, ",1,") > 0 Then
				xStr = xStr & "NB"
			End If
			If InStr(xTmp, ",2,") > 0 Then
				If xStr <> "" Then
					xStr = xStr & ", "
				End If
				xStr = xStr & "PB"
			End If
			If InStr(xTmp, ",3,") > 0 Then
				If xStr <> "" Then
					xStr = xStr & ", "
				End If
				xStr = xStr & "留型手印"
			End If
			If InStr(xTmp, ",9,") > 0 Then
				If xStr <> "" Then
					xStr = xStr & ", "
				End If
				xStr = xStr & "その他"
			End If
		Call asCreateHtml_JyokenDisplay_Common("PB商品", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_PbShnFlagに差し替え)
Function afCreateSQL_Where_PbShnFlag(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xTmp
	Dim xSql
	afCreateSQL_Where_PbShnFlag = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, xWorkIndex) <> "" Then
		xTmp = "," & CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, xWorkIndex)) & ","
		xSql = " AND TBL_検索対象.PB商品 IN ("
		If InStr(xTmp, ",1,") > 0 Then
			xSql = xSql & "1"
		End If
		If InStr(xTmp, ",2,") > 0 Then
			If xSql <> "" Then
				xSql = xSql & ","
			End If
			xSql = xSql & "2"
		End If
		If InStr(xTmp, ",3,") > 0 Then
			If xSql <> "" Then
				xSql = xSql & ","
			End If
			xSql = xSql & "3"
		End If
		If InStr(xTmp, ",9,") > 0 Then
			If xSql <> "" Then
				xSql = xSql & ","
			End If
			xSql = xSql & "9"
		End If
		xSql = xSql & ")"
	End If
	
	afCreateSQL_Where_PbShnFlag = xSql
End Function

Sub asCreateSQL_Where_PbShnFlag(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, vintWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.ＰＢ商品 IN ("
		xstrTemp = Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_PBSHN_FLAG, vintWorkIndex)), " ", "")
		xarrTemp = Split(xstrTemp, ",")
		For xIdx = 0 To UBound(xarrTemp)
			If xIdx <> 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call rSqlControlInfo.AddCommonVarchar(xarrTemp(xIdx), 1)	'ＰＢ商品:Varchar(1)
		Next
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
