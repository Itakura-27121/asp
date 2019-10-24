<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3 clearfix">
			<span class="left"><% = apstrTitle %></span>
			<img src="<% = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>" id="idSearchLayer" alt="出力条件を表示します" class="img_right img_button img_nodisp">
		</div>
	</div>
</div>
