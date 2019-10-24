<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************

Dim apstrTitle_TableWidth	'タイトルの幅（検索領域+5pxくらい）
	apstrTitle_TableWidth = "655px"


%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="<% = apstrTitle_TableWidth %>">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnDegugMode) %></div>
			</td>
		</tr>
		</table>

	</div>
</div>
