<!-- pattern_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View1.asp
'*	機能概要		: 売上データダウンロード：売上データパターン設定HTML(パターン選択画面)
'*	備考			: 
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************

Sub asCreatePatternHtml_1()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_1
'*	機能概要		: 売上データパターン設定(パターン選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xTrClasses
Dim xEditClasses
Dim xCopyClasses
Dim xIdx
Dim xIdx2
	
Dim xGroupKey
Dim xGroupFlg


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
			<img src="<% = G_CON_IMG_ICON_STEP1_ON %>" alt="ステップ１：パターン選択" title="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" title="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" title="ステップ３：詳細設定" />
		</div>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="common_search_cell_header cell_center" style="width:300px;">パターン名</td>
			<td class="common_search_cell_header cell_center" style="width:182px;">操作</td>
		</tr>
<%
	xGroupFlg = False
	
	If apPatternListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternListTbl, 2)
		
			If (CLng(apPatternListTbl(P_CON_PATTERN_LIST_IS_EDITABLE, xIdx)) = P_CON_EDIT_KUBUN_BASE and xGroupFlg = False) Then
				xGroupFlg = True
%>
		<tr>
			<td class="cell_header" colspan="3">
				<div class="divCellBlockButton" onclick="asjToggleTree(0)">
					<img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" class="img_tree_icon group_0 img_button"
					 /><img src="<% = G_CON_IMG_ICON_TREE_OPEN %>" class="img_tree_icon group_0 img_button img_nodisp" />
					<span style="vertical-align: middle;">基本パターン</span>
				</div>
			</td>
		</tr>
<%			
			End If
		
			Select Case CLng(apPatternListTbl(P_CON_PATTERN_LIST_IS_EDITABLE, xIdx))
			Case P_CON_EDIT_KUBUN_KIGYO_EDITABLE
			'企業個別パターン行(編集可否OK)
				xTrClasses = ""
				xEditClasses = "img_button"
				xCopyClasses = "img_button"
			Case P_CON_EDIT_KUBUN_KIGYO_NOT_EDITABLE
			'企業個別パターン行(編集可否NG)
				xTrClasses = ""
				xEditClasses = "img_button img_hidden"
				xCopyClasses = "img_button"
			Case P_CON_EDIT_KUBUN_BASE , P_CON_EDIT_KUBUN_KIGYO_NOT_EDITABLE
			'テンプレート子
				xTrClasses = "nodisp group_0"
				xEditClasses = "img_button img_hidden"
				xCopyClasses = "img_button"
			End Select
%>
		<tr class="<% = xTrClasses %>">
			<td class="cell_field">
				<span><% = apPatternListTbl(P_CON_PATTERN_LIST_PATTERN_NAME, xIdx) %></span>
			</td>
			<td class="cell_field cell_button">
				<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" alt="編集" title="編集" class="<% = xEditClasses %>"
				 onclick="asjPatternEdit(<% = apPatternListTbl(P_CON_PATTERN_LIST_KIGYO_CODE, xIdx) %>, <% = apPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_COPY %>" alt="複写" title="複写" class="<% = xCopyClasses %>"
				 onclick="asjPatternCopy(<% = apPatternListTbl(P_CON_PATTERN_LIST_KIGYO_CODE, xIdx) %>, <% = apPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" alt="削除" title="削除" class="<% = xEditClasses %>"
				 onclick="asjPatternDelete(<% = apPatternListTbl(P_CON_PATTERN_LIST_KIGYO_CODE, xIdx) %>, <% = apPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) %>);" />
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