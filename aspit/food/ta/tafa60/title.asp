<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
        <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnDebugMode) %></div>
	</div>
</div>
