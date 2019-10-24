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
		apstrTitle_TableWidth = "905px"
		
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
			<td>
				<table id="idTitle_CurrentTime" class="nodisp">
				<tr><td id="idTitle_CurrentTime_Header">現在時刻</td></tr>
				<tr><td id="idTitle_CurrentTime_Detail">99:99</td></tr>
				</table>
			</td>
			<td>
				<table id="idTitle_LastUpdateDate" class="nodisp">
				<tr><td id="idTitle_LastUpdateDate_Header">オーダーブック最終更新日</td></tr>
				<tr><td id="idTitle_LastUpdateDate_Detail">yyyy年MM月dd日</td></tr>
				</table>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TN %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TN %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
