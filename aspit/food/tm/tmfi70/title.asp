<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
apstrTitle_Title = P_CON_TITLE_BROWSER

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag
apblnTitle_ButtonFlag = (apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI) And (apintDefault_ErrCd = 0)

%>

<div class="divTitleBox1 divTitleBox1Red">
	<div class="divTitleBox2 divTitleBox2Red">
		<%If apblnTitle_ButtonFlag Then%>
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><%= apstrTitle_Title%></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_kensaku_button img_right" onclick="asjChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
		<%Else%>
		<div class="divTitleBox3"><%= apstrTitle_Title%></div>
		<%End If%>
	</div>
</div>

