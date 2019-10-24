<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
apstrTitle_Title = "日別売上実績入力"
If apblnConst_DebugMode And InStrRev(Session("DB_CONNECTSTRING_MSSQL"), "aspitdbdev2008") > 0 Then
	apstrTitle_Title = apstrTitle_Title & "<span class=""forMessage"" style=""font-size:12px;"">デバッグモード</span>"
End If

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag =  (apintDefault_ErrCd = P_CON_ERR_CODE_SUCCESS)
%>



<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="430">
		<tr>
			<td>
				<div class="divTitleBox3"><% = apstrTitle_Title %></div>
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
		<div class="divTitleBox3"><% = apstrTitle_Title %></div>
		<% End If %>
	</div>
</div>
