<!-- title -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		: タイトル画面表示
'*	備考			:
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="485px">
		<tr>
			<td>
				<div class="divTitleBox3"><%= agstrTitle %></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>" id="imgBtnSearchLayer" name="imgSearchLayer" class="img_button img_nodisp" 
				     alt="出力条件を非表示にします">
			</td>
		</tr>
		</table>
	</div>
</div>
