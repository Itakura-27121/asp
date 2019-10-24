<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)

'タイトルの矩形の色を判定
Dim xTitleBoxColor1
Dim xTitleBoxColor2

If apstrWkComType <> CON_SIIRE Then
    xTitleBoxColor1 ="divTitleBox1_TH"
    xTitleBoxColor2 ="divTitleBox2_TH"
Else
    xTitleBoxColor1 =""
    xTitleBoxColor2 =""
End If
%>

<div class="divTitleBox1 <%=xTitleBoxColor1 %>">
	<div class="divTitleBox2 <%=xTitleBoxColor2 %>">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="838px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle_Title, apstrTitle_SubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle(apstrTitle_Title, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
