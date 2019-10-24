<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3 clearfix">
			<span class="left"><% = apstrTitle %></span>
			<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>" id="imgSearchLayer" alt="出力条件を非表示にします" class="img_right img_button"
			 onclick="asjChangeKensakuDisplay();" style="display:none;">
		</div>
	</div>
</div>
