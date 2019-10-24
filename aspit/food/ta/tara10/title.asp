<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3 clearfix" style="width: <% = cfIIf(apblnIsTenpo, 400, 780) %>px;">
			<span class="left"><% = apstrTitle %></span>
			<%	If apstrMessage = "" Then %>
			<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer"
			 class="img_right img_button" alt="出力条件を非表示にします">
			<%	End If %>
		</div>
	</div>
</div>
