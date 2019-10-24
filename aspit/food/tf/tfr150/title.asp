<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3 clearfix">
			<span class="left"><% = apstrTitle %></span>
			<img src="<% = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF %>" id="idSearchLayer" alt="出力条件を表示します" class="img_right img_button img_nodisp">
		</div>
	</div>
</div>
