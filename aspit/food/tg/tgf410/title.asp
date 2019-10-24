<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title

	apstrTitle_Title = "半製品生産入力"


'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI Or apintDefault_ShoriMode = P_CON_SHORI_MODE_TRANSIT) And (apintDefault_ErrCd = 0)

%>
<div class="divTitleBox1" style="width:995px">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><% = apstrTitle_Title %></div>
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
		<div class="divTitleBox3"><% = apstrTitle_Title %></div>
		<% End If %>
	</div>
</div>
