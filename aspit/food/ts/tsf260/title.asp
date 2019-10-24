<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.5.15  サブタイトル追加 by 福岡
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
<!--
		<div class="divTitleBox3"><%' = apstrTitle %></div>
-->
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrTitle_SubTitle, apblnDebugMode) %></div>
	</div>
</div>
