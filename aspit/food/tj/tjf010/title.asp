<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: title.asp
'*  機能概要　: タイトル画面を表示
'*  備考　　　:
'*  更新履歴　: Rev.11.11.16 新規作成 by 田坂
'************************************************************************
%>
<div class="divTitleBox1">
    <div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(P_CON_TITLE, apstrTitle_SubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ%>" id="idSearchLayer" class="img_button" alt="出力条件を非表示にします">
			</td>
		</tr>
		</table>
    </div>
</div>
