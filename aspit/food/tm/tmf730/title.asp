<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
	<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
		<% If apblnTitle_ButtonFlag Then %>
		<table width="788px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td>
				<table id="idTitle_LastUpdateDate" class="nodisp">
				<tr><td id="idTitle_LastUpdateDate_Header">オーダーブック最終更新日</td></tr>
				<tr><td id="idTitle_LastUpdateDate_Detail">yyyy年MM月dd日</td></tr>
				</table>
			</td>
			<td align="right" width="200px">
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
