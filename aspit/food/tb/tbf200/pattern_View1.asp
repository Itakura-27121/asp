<!-- pattern_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View1.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データパターン設定HTML(パターン選択画面)
'*	備考			: 
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

Sub asCreatePatternHtml_1()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_1
'*	機能概要		: 勤怠データパターン設定(パターン選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xGroupKey
Dim xKubunCd
Dim xKubunName
Dim xTrClasses
Dim xNameStyle
Dim xEditClasses
Dim xCopyClasses
Dim xIdx
Dim xIdx2
	xGroupKey = -99999
	
	If apstrMessage <> "" Then
		If apstrMessage = MSG_ERR001 or apstrMessage = MSG_ERR057 Then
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
		<tr>
			<td class="cell_header cell_center" width="330px">パターン名</td>
			<td class="cell_header cell_center" width="182px">操作</td>
		</tr>
<%
	If apPatternListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternListTbl, 2)
			If CLng(apPatternListTbl(2, xIdx)) = 0 Then
				If xGroupKey = -99999 Or xGroupKey <> CLng(apPatternListTbl(5, xIdx)) Then
					xGroupKey = CLng(apPatternListTbl(5, xIdx))
					xKubunCd = 0
%>
		<tr>
			<td class="cell_field2" colspan="2">
				<div class="divCellBlockButton" onclick="asjToggleTree(<% = xGroupKey %>)">
					<img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" class="img_tree_icon group_<% = xGroupKey %> img_button"
					 /><img src="<% = G_CON_IMG_ICON_TREE_OPEN %>" class="img_tree_icon group_<% = xGroupKey %> img_button img_nodisp" />
					<span style="vertical-align: middle;"><% = cfHtmlEncode(apPatternListTbl(6, xIdx)) %></span>
				</div>
			</td>
		</tr>
<%
				End If
			End If
			If xKubunCd <> CLng(apPatternListTbl(4, xIdx)) And (CLng(apPatternListTbl(4, xIdx)) = 1 Or CLng(apPatternListTbl(4, xIdx)) = 2) Then
				xKubunCd = CLng(apPatternListTbl(4, xIdx))
				Select Case xKubunCd
				Case 1
					xKubunName = "従業員情報"
				Case 2
					xKubunName = "勤怠実績"
				End Select
				xTrClasses = "nodisp group_" & xGroupKey
				xNameStyle = "margin-left: 21px;"
%>
		<tr class="<% = xTrClasses %>">
			<td class="cell_field2" colspan="2">
				<span style="<% = xNameStyle %>"><% = xKubunName %></span>
			</td>
		</tr>
<%
			End If
			If CLng(apPatternListTbl(2, xIdx)) = 0 Then
				'テンプレート
				xTrClasses = "nodisp group_" & xGroupKey
				xNameStyle = "margin-left: 21px;"
			Else
				'企業個別パターン行
				xTrClasses = ""
				xNameStyle = ""
			End If
			If CLng(apPatternListTbl(0, xIdx)) = 1 Then
				xEditClasses = "img_button"
				xCopyClasses = "img_button"
			Else
				xEditClasses = "img_button img_hidden"
				xCopyClasses = "img_button"
			End If
%>
		<tr class="<% = xTrClasses %>">
			<td class="cell_field">
				<span style="<% = xNameStyle %>"><% = cfHtmlEncode(apPatternListTbl(1, xIdx)) %></span>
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
	<input type="hidden" name="hidDispMode" value="<% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>">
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