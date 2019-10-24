<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apstrTitle_Title = "配送・締時間設定（臨時）"
	Case P_CON_SHORI_MODE_PATTERN
		apstrTitle_Title = "プロトタイプ（パターン）"
	Case P_CON_SHORI_MODE_SAMPLE
		apstrTitle_Title = "プロトタイプ（サンプル）"
End Select

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
