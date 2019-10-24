<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apstrTitle_Title = "廃棄一覧"
	Case P_CON_SHORI_MODE_AUTOMATIC
		apstrTitle_Title = "廃棄一覧"
	Case P_CON_SHORI_MODE_SEARCH
		apstrTitle_Title = "廃棄一覧"
End Select

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)
	Case P_CON_SHORI_MODE_AUTOMATIC
		apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_AUTOMATIC) And (apintDefault_ErrCd = 0)
	Case P_CON_SHORI_MODE_SEARCH
		apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_SEARCH) And (apintDefault_ErrCd = 0)
End Select
%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="800px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
