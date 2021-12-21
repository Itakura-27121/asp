<!-- pattern_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View1.asp
'*  機能概要    : 入荷予定・実績ダウンロード：入荷予定・実績パターン設定HTML(パターン選択画面)
'*  備考        : 
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

Sub asCreatePatternHtml_1()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_1
'*  機能概要    : 入荷予定・実績パターン設定(パターン選択画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xEditClasses
Dim xCopyClasses
Dim xIdx
Dim xIdx2
	
	If apstrMessage <> "" Then
		If apstrMessage = MSG_ERR001 Then
			Call asMake_MessageHtml(apstrMessage)
			Exit Sub
		Else
			Call asMake_MessageHtml_Height(apstrMessage, "40px")
		End If
	End If
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_ON %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="300px" />
			<col width="195px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center">パターン名</td>
			<td class="cell_header cell_center">操作</td>
		</tr>
<%
	If apPatternListCnt > 0 Then
		Dim xFlg_BasePatternLabelDisplay: xFlg_BasePatternLabelDisplay = False

		For xIdx = 0 To UBound(apPatternListTbl, 2)
			If CInt(apPatternListTbl(0, xIdx)) = 1 Then
				xEditClasses = "img_button"
				xCopyClasses = "img_button"
			Else
				xEditClasses = "img_button img_hidden"
				xCopyClasses = "img_button"
			End If

			'企業CDが"0"のデータの上に指定ラベル行を出す
			If apPatternListTbl(2, xIdx) = "0" And xFlg_BasePatternLabelDisplay = False Then
				xFlg_BasePatternLabelDisplay = True
				%>
				<tr>
					<td colspan="2" class="cell_field2">ASPIT基本パターン</td>
				</tr>
				<%
			End If
%>
		<tr>
			<td class="cell_field">
				<span><% = apPatternListTbl(1, xIdx) %></span>
			</td>
			<td class="cell_field cell_button">
				<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" alt="編集" class="<% = xEditClasses %>"
				 onclick="asjPatternEdit(<% = apPatternListTbl(2, xIdx) %>, <% = apPatternListTbl(3, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_COPY %>" alt="複写" class="<% = xCopyClasses %>"
				 onclick="asjPatternCopy(<% = apPatternListTbl(2, xIdx) %>, <% = apPatternListTbl(3, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" alt="削除" class="<% = xEditClasses %>"
				 onclick="asjPatternDelete(<% = apPatternListTbl(2, xIdx) %>, <% = apPatternListTbl(3, xIdx) %>);" />
			</td>
		</tr>
<%
		Next
	End If
%>
		</table>
	</div>
	<input type="hidden" name="hidDispMode" value="1">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>