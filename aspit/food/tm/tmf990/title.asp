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
		<div class="divTitleBox3" style="width:1000px;" nowrap>
<%
			Response.Write apstrTitle
			If apblnConst_DebugMode Then
				Response.Write "<span class=""forMessage"" style=""font-size:12px;"">★デバッグモード★</span>"
			End If

			If Not(IsNull(apstrSubTitle)) And apstrSubTitle <> "" Then
				Response.Write "<br /><span class=""spanSubTitle"">" & apstrSubTitle & "</span>"
			End If 
%>
			
		</div>

		<% End If %>
	</div>
</div>
