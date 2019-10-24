<!-- title.asp -->
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.11 新規作成 by 神田
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%;">
		<tr>
			<td nowrap>
			<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnDebugMode) %></div>
			</td>
			<td align="left">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
				alt="出力条件を非表示にします" title="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right">
			</td>
		</tr>
		</table>
	</div>
</div>
