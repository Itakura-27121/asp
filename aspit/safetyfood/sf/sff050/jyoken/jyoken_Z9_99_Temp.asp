<!-- Rev 13.9.26 jyoken_Z9_99_Temp.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Temp()
%>
<input type="hidden" id="hidJanMakerCode_Temp" name="hidJanMakerCode_Temp" value="">
<input type="hidden" id="hidMakerCode_Temp"    name="hidMakerCode_Temp"    value="">
<input type="hidden" id="hidCategoryDai_Temp"  name="hidCategoryDai_Temp"  value="">
<input type="hidden" id="hidCategoryChu_Temp"  name="hidCategoryChu_Temp"  value="">
<input type="hidden" id="hidCategorySho_Temp"  name="hidCategorySho_Temp"  value="">
<input type="hidden" id="hidTempJyokenFlag"    name="hidTempJyokenFlag"    value="0">
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Temp()
%>
, hidJanMakerCode_Temp : $("#hidJanMakerCode_Temp").val()
, hidMakerCode_Temp    : $("#hidMakerCode_Temp").val()
, hidCategoryDai_Temp  : $("#hidCategoryDai_Temp").val()
, hidCategoryChu_Temp  : $("#hidCategoryChu_Temp").val()
, hidCategorySho_Temp  : $("#hidCategorySho_Temp").val()
<%
End Sub
%>

<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Tempに差し替え)
Function afCreateSQL_Where_Temp(xTableName)
	Dim xSql
	
	xSql = ""
	If Trim(CStr(Request("hidJanMakerCode_Temp"))) <> "" Then
		xSql = xSql & " AND " & xTableName & ".JANメーカーコード = '" & Trim(CStr(Request("hidJanMakerCode_Temp"))) & "'"
	End If
	If Trim(CStr(Request("hidMakerCode_Temp"))) <> "" Then
		xSql = xSql & " AND " & xTableName & ".メーカーコード = '" & Trim(CStr(Request("hidMakerCode_Temp"))) & "'"
	End If
	If Trim(CStr(Request("hidCategoryDai_Temp"))) <> "" Then
		xSql = xSql & " AND " & xTableName & ".カテゴリーコード_大 = '" & Trim(CStr(Request("hidCategoryDai_Temp"))) & "'"
	End If
	If Trim(CStr(Request("hidCategoryChu_Temp"))) <> "" Then
		xSql = xSql & " AND " & xTableName & ".カテゴリーコード_中 = '" & Trim(CStr(Request("hidCategoryChu_Temp"))) & "'"
	End If
	If Trim(CStr(Request("hidCategorySho_Temp"))) <> "" Then
		xSql = xSql & " AND " & xTableName & ".カテゴリーコード_小 = '" & Trim(CStr(Request("hidCategorySho_Temp"))) & "'"
	End If
	
	afCreateSQL_Where_Temp = xSql
End Function

Function asCreateSQL_Where_Temp(ByVal vIsInsertWork_ForDisplay, ByVal vIsSelectCount_ForDisplay, ByVal vIsUpdateOrder_ForDisplay, _
								ByVal vIsInsertWork_ForDownload, ByVal vIsUpdateOrder_ForDownload, ByVal vTableName, ByRef rSqlControlInfo)
	
	If Trim(CStr(Request("hidJanMakerCode_Temp"))) <> "" Then
		Call rSqlControlInfo.AddSql(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
									" AND " & vTableName & ".JANメーカーコード = ?")
		Call rSqlControlInfo.AddVarchar(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
										Trim(CStr(Request("hidJanMakerCode_Temp"))), 9)	'JANメーカーコード:Varchar(9)
	End If
	If Trim(CStr(Request("hidMakerCode_Temp"))) <> "" Then
		Call rSqlControlInfo.AddSql(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
									" AND " & vTableName & ".メーカーコード = ?")
		Call rSqlControlInfo.AddVarchar(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
										Trim(CStr(Request("hidMakerCode_Temp"))), 5)	'メーカーコード:Varchar(5)
	End If
	If Trim(CStr(Request("hidCategoryDai_Temp"))) <> "" Then
		Call rSqlControlInfo.AddSql(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
									" AND " & vTableName & ".カテゴリーコード_大 = ?")
		Call rSqlControlInfo.AddVarchar(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
										Trim(CStr(Request("hidCategoryDai_Temp"))), 2)	'カテゴリーコード_大:Varchar(2)
	End If
	If Trim(CStr(Request("hidCategoryChu_Temp"))) <> "" Then
		Call rSqlControlInfo.AddSql(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
									" AND " & vTableName & ".カテゴリーコード_中 = ?")
		Call rSqlControlInfo.AddVarchar(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
										Trim(CStr(Request("hidCategoryChu_Temp"))), 2)	'カテゴリーコード_中:Varchar(2)
	End If
	If Trim(CStr(Request("hidCategorySho_Temp"))) <> "" Then
		Call rSqlControlInfo.AddSql(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
									" AND " & vTableName & ".カテゴリーコード_小 = ?")
		Call rSqlControlInfo.AddVarchar(vIsInsertWork_ForDisplay, vIsSelectCount_ForDisplay, vIsUpdateOrder_ForDisplay, vIsInsertWork_ForDownload, vIsUpdateOrder_ForDownload, _
										Trim(CStr(Request("hidCategorySho_Temp"))), 2)	'カテゴリーコード_小:Varchar(2)
	End If
	
End Function
%>
