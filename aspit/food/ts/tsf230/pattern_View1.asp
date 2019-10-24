<!-- pattern_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View1.asp
'*	機能概要		: 会計連携ダウンロード：会計連携パターン設定HTML(パターン選択画面)
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************

Sub asCreatePatternHtml_1()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_1
'*	機能概要		: 会計連携パターン設定(パターン選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xGroupKey
Dim xTrClasses
Dim xNameStyle
Dim xEditClasses
Dim xCopyClasses
Dim xIdx
Dim xIdx2
	xGroupKey = -99999
	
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
	<div class="div_sub_title clearfix" >
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_ON %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP4_OFF %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP5_OFF %>" alt="ステップ５：抽出条件設定" />
		</div>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="width:1100px;">
		<tr>
			<td width="300px" class="cell_header cell_center">パターン名</td>
			<td width="300px" class="cell_header cell_center">出力形式</td>
			<td width="185px" class="cell_header cell_center">操作</td>
			<td width="280px" class="cell_header cell_center">説明</td>
		</tr>
<%
	If apPatternListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternListTbl, 2)
			If CLng(apPatternListTbl(0, xIdx)) = 0 Then
				If xGroupKey = -99999 Or xGroupKey <> CInt(apPatternListTbl(3, xIdx)) Then
				xGroupKey = CInt(apPatternListTbl(3, xIdx))
				'テンプレート親
%>
		<tr>
			<td class="cell_field2" colspan="4">
				<div class="divCellBlockButton" onclick="asjToggleTree(<% = xGroupKey %>)">
					<img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" class="img_tree_icon group_<% = xGroupKey %> img_button"
					 /><img src="<% = G_CON_IMG_ICON_TREE_OPEN %>" class="img_tree_icon group_<% = xGroupKey %> img_button img_nodisp" />
					<span style="vertical-align: 8px;"><% = apPatternListTbl(4, xIdx) %></span>
				</div>
			</td>
		</tr>
<%
				End If
			End If
			If CLng(apPatternListTbl(0, xIdx)) > 0 Then
				'企業個別パターン行
				xTrClasses = ""
				xNameStyle = ""
				If apPatternListTbl(7, xIdx) = Session("LogonId") Then
					xEditClasses = "img_button"
				Else
					xEditClasses = "img_hidden"
				End If
				xCopyClasses = "img_button"
			Else
				'テンプレート子
				xTrClasses = "nodisp group_" & xGroupKey
				xNameStyle = "margin-left: 21px;"
				xEditClasses = "img_button img_hidden"
				xCopyClasses = "img_button"
			End If
%>
		<tr class="<% = xTrClasses %>">
			<td width="300px" class="cell_field" nowrap>
				<span style="<% = xNameStyle %>"><% = apPatternListTbl(2, xIdx) %></span>
			</td>
			<td width="300px" class="cell_field" nowrap>
				<% = apPatternListTbl(5, xIdx) %>
			</td>
			<td width="185px" class="cell_field cell_button" nowrap>
				<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" alt="編集" class="<% = xEditClasses %>"
				 onclick="asjPatternEdit(<% = apPatternListTbl(0, xIdx) %>, <% = apPatternListTbl(1, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_COPY %>" alt="複写" class="<% = xCopyClasses %>"
				 onclick="asjPatternCopy(<% = apPatternListTbl(0, xIdx) %>, <% = apPatternListTbl(1, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" alt="削除" class="<% = xEditClasses %>"
				 onclick="asjPatternDelete(<% = apPatternListTbl(0, xIdx) %>, <% = apPatternListTbl(1, xIdx) %>);" />
			</td>
			<td width="280px" class="cell_field" nowrap>
				<% = apPatternListTbl(6,xIdx) %>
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