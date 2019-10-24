<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

Dim apblnTitle_ButtonFlag	'検索条件表示切替ボタンの有無
Dim apstrTitle_TableWidth	'タイトルの幅（検索領域+5pxくらい）
	apblnTitle_ButtonFlag = False
	apstrTitle_TableWidth = "90%"
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apblnTitle_ButtonFlag = (apintDefault_ErrCd = 0)
		apstrTitle_TableWidth = "655px"
	Case P_CON_SHORI_MODE_PATTERN
		If Request("hidStep") <> 1 Then
			Select Case CStr(Request("hidPatternShoriMode"))
			Case "1"
				apstrTitleLabel = "(編集)"
			Case "2"
				apstrTitleLabel = "(複写)"
			Case "4"
				apstrTitleLabel = "(新規)"	
			Case Else
				apstrTitleLabel = ""
			End Select
		Else
			apstrTitleLabel = ""
		End If		
		apstrTitle = apstrTitle & apstrTitleLabel
		
		
	End Select

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="<% = apstrTitle_TableWidth %>">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
