<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

%>

<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
	<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
	</div>
</div>
