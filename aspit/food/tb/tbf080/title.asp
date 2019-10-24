<!-- title.asp Rev 14.12.15 -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/05/09 Ver 001 版数を001とする by 神田
'*				  : Rev 11.12.22 新勤怠管理対応 by 高木
'*				  : Rev 14.12.15 既存不具合対応(指マークにならない・PA処理月度表示) by 安田
'************************************************************************
%>

<%
Sub asMakeHtml_Title()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Title()
'*  版数　　　: 001
'*  機能概要　: タイトル部メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			  : Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 14.12.15 既存不具合対応(指マークにならない・PA処理月度表示) by 安田
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3">勤怠締</div>
			</td>
			<td class="kaizyo_Mark" width="100px" style="display:none;">締解除
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" class="img_right img_button"
				 onclick="asChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>