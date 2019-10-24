<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'•\Ž¦ƒ^ƒCƒgƒ‹Ý’è
Dim apstrTitle_Title
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apstrTitle_Title = "U‘Ö“`•["
	Case P_CON_SHORI_MODE_JOUKEN, P_CON_SHORI_MODE_RETURN
		apstrTitle_Title = "U‘Ö“`•["
End Select

'ŒŸõðŒ•\Ž¦Ø‘Öƒ{ƒ^ƒ“‚Ì—L–³
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = ((apintDefault_ShoriMode = P_CON_SHORI_MODE_JOUKEN) OR (apintDefault_ShoriMode = P_CON_SHORI_MODE_RETURN)) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="885px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG %>" id="idSearchLayer" name="imgSearchLayer" alt="o—ÍðŒ‚ð”ñ•\Ž¦‚É‚µ‚Ü‚·" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG %>" id="idSearchLayer" name="imgSearchLayer" alt="o—ÍðŒ‚ð”ñ•\Ž¦‚É‚µ‚Ü‚·" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<table width="885px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
			</td>
			
			<% If xFurikaeDenpyouHFCnt <> 0 And apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then %>
		        <td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="idReturn" name="imgJoukenKensakuReturn" alt="–ß‚é" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="idReturn" name="imgJoukenKensakuReturn" alt="–ß‚é" style="cursor:pointer;" class="img_button img_right" onclick="">
				<%End If%>
			</td>
		    <% Else %>
		        <td align="right"></td>
		    <% End If %> 

		</tr>
		</table>
		<% End If %>
	</div>
</div>
