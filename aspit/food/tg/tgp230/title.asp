<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
apstrTitle_Title = P_CON_TITLE_BROWSER
%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="90%">
		<tr>
			<td>
				<div class="divTitleBox3"><% = apstrTitle_Title %></div>
			</td>
		</tr>
		</table>
	</div>
</div>
