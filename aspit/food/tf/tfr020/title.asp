<!-- title.asp -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.4.25 新規作成 by 佐藤
'*          　    : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(P_CON_TITLE, apstrSubTitle, false) %></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;">
			</td>
		</tr>
		</table>
	</div>
</div>

