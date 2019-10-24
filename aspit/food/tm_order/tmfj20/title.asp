<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<div class="divTitleBox1 divTitleBox1_th">
	<div class="divTitleBox2 divTitleBox2_th">
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
	</div>
</div>
