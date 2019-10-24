<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1 divTitleBox1Red">
	<div class="divTitleBox2 divTitleBox2Red">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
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
		<div style="width:900px;">
		    <table width="90%">
		    <tr>
			    <td>
				    <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			    </td>
			    <td align="right">
		            <img src="<% = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>" id="idSearchDivToggle" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right">
		        </td>
		    </tr>
		    </table>
		</div>
		<% End If %>
	</div>
</div>
