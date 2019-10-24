<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

Dim apblnTitle_ButtonFlag	'検索条件表示切替ボタンの有無
Dim apstrTitle_TableWidth	'タイトルの幅（検索領域+5pxくらい）
	apblnTitle_ButtonFlag = False
	apstrTitle_TableWidth = "90%"
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI,P_CON_SHORI_MODE_FUKUSHA_COMPLETE,P_CON_SHORI_MODE_JISSEKI_COMPLETE
		apblnTitle_ButtonFlag = (apintDefault_ErrCd = 0)
		apstrTitle_TableWidth = "725px"
	Case P_CON_SHORI_MODE_SUPPORT

	Case P_CON_SHORI_MODE_PATTERN_NAME
		apstrSubTitle = ""
		
	End Select

%>

<div class="divTitleBox1 divTitleBox1_th">
	<div class="divTitleBox2 divTitleBox2_th">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="<% = apstrTitle_TableWidth %>">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
