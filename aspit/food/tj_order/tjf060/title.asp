<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2("<span style=" + apstrTitleColor + ">" + apstrTitle + "</span>", apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<%If apintDefault_ErrCd = 0 Then%>
			<td align="right" style="width:100px;display:none;" class="syouhizei_display">
				è¡îÔê≈ó¶
			</td>
			<td style="width:120px;display:none;" class="syouhizei_display">
				<table height = "28px" width="100%"><tr><td class="cell_field_teisei" style="width:100%">
					<input type="radio" value="<%=apSyouhizeiTbl(2,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_0" <% = cfCompareToChecked(apSetSyouhizeiRate, apSyouhizeiTbl(2,0)) %>>
					<label for="rdoSyouhiRate_0"><%=apSyouhizeiTbl(2,0)%>%</label>
					<input type="radio" value="<%=apSyouhizeiTbl(1,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_1" <% = cfCompareToChecked(apSetSyouhizeiRate, apSyouhizeiTbl(1,0)) %>>
					<label for="rdoSyouhiRate_1"><%=apSyouhizeiTbl(1,0)%>%</label></td></tr>
				</table>
			</td>
			<td align="right" style="width:100px;display:none;" class="syouhizei_lbldisplay">
				<table height = "28px" width="100%"><tr><td class="cell_header_teisei" style="width:100%">
				è¡îÔê≈ó¶
				</td></tr></table>
			</td>
			<td style="width:120px;display:none;" class="syouhizei_lbldisplay">
				<table height = "28px" width="100%"><tr><td class="cell_field_teisei" style="width:100%" id="idSyouhizeiritu_Now"></td></tr></table>
			</td>
			<%End If%>
		</tr>
		</table>
	</div>
</div>
