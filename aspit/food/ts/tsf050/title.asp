<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
If (apintDefault_ErrCd = 0) Then
apblnTitle_ButtonFlag = True
Else
apblnTitle_ButtonFlag = False
End If

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2("<span style=" + apstrTitleColor + ">" + apstrTitle + "</span>", apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td align="right" style="width:100px;display:none;" class="syouhizei_display">
				消費税率
			</td>
			<td style="width:120px;display:none;" class="syouhizei_display">
				<table height = "28px" width="100%"><tr><td class="cell_field_teisei" style="width:100%">
					<input type="radio" value="<%=apSyouhizeiTbl(2,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_0" <% = cfCompareToChecked(apSyouhizeiRate, apSyouhizeiTbl(2,0)) %>>
					<label for="rdoSyouhiRate_0"><%=apSyouhizeiTbl(2,0)%>%</label>
					<input type="radio" value="<%=apSyouhizeiTbl(1,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_1"<% = cfCompareToChecked(apSyouhizeiRate, apSyouhizeiTbl(1,0)) %>>
					<label for="rdoSyouhiRate_1"><%=apSyouhizeiTbl(1,0)%>%</label></td></tr>
				</table>
			</td>
			<td align="right" style="width:100px;display:none;" class="syouhizei_display_none">
				<table height = "28px" width="100%"><tr><td class="cell_header_teisei" style="width:100%">
				消費税率
				</td></tr></table>
			</td>
			<td style="width:120px;display:none;" class="syouhizei_display_none">
				<table height = "28px" width="100%"><tr><td class="cell_field_teisei" style="width:100%" id="idSyouhizeiritu_Now"></td></tr></table>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
