<!-- title.asp -->

<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_Kensaku
		apstrTitle_Title = P_CON_TITLE_BROWSER
End Select

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="890px">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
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
	</div>
</div>
