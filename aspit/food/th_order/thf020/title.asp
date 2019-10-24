<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_SEARCH) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="1000">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td style="width:120px">
			</td>
			<td>
                <div class="GenzainoJikoku_Header">現在の時刻</div>
                <div class="GenzainoJikoku_Value"><%=Mid(apstrCurrentTime,12,5)%></div>
			</td>
			<td style="width:10px">
			</td>
            <%If apintReqShiteiKamokuCD <> 0 Then %>
                <!--科目指定された場合のみ表示-->
			    <td>
                    <div class="KamokuShitei_Header">科目指定</div>
                    <div class="KamokuShitei_Value"><%=apstrReqShiteiKamokuMeisho%></div>
			    </td>
            <%End If%>
			<td align="right">
				<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_kensaku_button" onclick="asChangeKensakuDisplay();">
				<%Else%>
				<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button" onclick="asChangeKensakuDisplay();">
				<%End If%>
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>