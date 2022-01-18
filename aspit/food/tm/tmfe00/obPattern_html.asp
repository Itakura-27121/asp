<!-- obPattern_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_ObMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ObMeisai() 
'*  機能概要    : ＯＢ登録パターン明細画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	'初期表示画面のHTMLはすべて含む
	Call asCreateHtml_Search()
	
	'メッセージ表示判定
	If apintObMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintObMeisai_ErrorMessage)
		Exit Sub
	End If
	Select Case apintObMeisai_SearchResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
		Exit Sub
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Exit Sub
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		Exit Sub
	Case Else
	End Select
%>


<%
'--------------------------------------------------
' 指定条件表示部
'--------------------------------------------------
%>
<div id="divDisplayJyoken">
	<table>
	<colgroup>
		<col width="130px">
		<col width="70px">
		<col width="80px">
		<col width="90px">
		<col width="90px">
		<col width="280px">
	</colgroup>
	<tr>
		<td>発注分類設定単位 ： </td>
		<td><% = afGetHacchuBunruiTaniName(apintSearch_HacchuBunruiTani) %></td>
		<td>支援単位 ： </td>
		<td><% = afGetSupportTaniName(apintSearch_HacchuBunruiTani, apintSearch_SupportTani) %></td>
		<td>支援パターン ： </td>
		<td><% = afGetSupportPatternName(apintSearch_SupportPattern, apintSearch_RegistMethod) %></td>
	</tr>
	</table>
</div>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divObMeisai" class="nodisp">
<%
	Call asCreateHtml_ObMeisai_Meisai(apintObMeisai_MaxCount, aplngObMeisai_RcdNumber, apintObMeisai_RcdCount, apstrObMeisai_ListTbl, apintObMeisai_SearchResult)
%>
	<input type="hidden" id="hidintHacchuBunruiTani"	value="<% = apintSearch_HacchuBunruiTani %>" />
	<input type="hidden" id="hidintSupportTani"			value="<% = apintSearch_SupportTani %>" />
	<input type="hidden" id="hidintSupportPattern"		value="<% = apintSearch_SupportPattern %>" />
	<input type="hidden" id="hidintRegistMethod"		value="<% = apintSearch_RegistMethod %>" />
	<input type="hidden" id="hidintDisplayCount"		value="<% = apintObMeisai_MaxCount %>" />
</div>


<%
'--------------------------------------------------
' ＯＢ登録パターン設定画面（レイヤ）
'--------------------------------------------------
%>
<div id="idObPatternDetailLayer" class="PopupWrapper tmfe00Layer" style="width: 830px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
			<div class="divTitleBox3">オーダーブック登録パターン設定</div>
		</div>
	</div>
	<div id="idObPatternDetailLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
End Sub

Sub asCreateHtml_ObMeisai_Meisai(vMaxCount, vRcdNumber, vRcdCount, vListTbl(), vSearchResult)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ObMeisai_Meisai() 
'*  機能概要    : ＯＢ登録パターン明細画面のHTMLを出力する（明細部）
'*  引数        : vMaxCount         : データ表示件数
'*              : vRcdNumber        : データレコード位置
'*              : vRcdCount         : データ数
'*              : vListTbl          : データリスト
'*              : vSearchResult     : データ検索結果
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	If apintObMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintObMeisai_ErrorMessage)
		Exit Sub
	End If
	Select Case vSearchResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
		Exit Sub
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Exit Sub
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		Exit Sub
	Case Else
		'明細HTMLを出力
	End Select
	
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xLabelCode
	Dim xLabelText
	Dim xCode
	Dim xText
	Dim xIdx
	Dim xFlg
	' 現在ページ
	xPage = vRcdNumber/vMaxCount + 1
	' 総ページ数
	xPageMax = (vRcdCount + vMaxCount - 1) \ vMaxCount
	If vSearchResult = BUTTON_BACK Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If vSearchResult = BUTTON_NEXT Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgObMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_ObMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgObMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_ObMeisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selObMeisai_Page" class="selNum4" onchange="asPageMove_ObMeisai(this);">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = vRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgObMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_ObMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgObMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_ObMeisai(this);" />
		</td>
		<td width="280px" class="cell_right">
			表示件数
			<select id="selObMeisai_DisplayCount" class="selNum3" onchange="onChange_ObMeisai_DisplayCount(this.value);">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(vMaxCount, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidObMeisai_MaxCount"      value="<% = apintObMeisai_MaxCount %>" />
	<input type="hidden" id="hidObMeisai_RcdNumber"     value="<% = aplngObMeisai_RcdNumber %>" />
	<input type="hidden" id="hidObMeisai_PageMax"       value="<% = xPageMax %>" />
</div>


<div id="divObMeisaiMain" class="divMaisaiMain">
	<table width="680px" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_center" style="width: 75px">
			発注分類CD
		</td>
		<td class="cell_header cell_center">
			発注分類名称
		</td>
		<td class="cell_header cell_center" style="width: 60px">
			設定済み
		</td>
		<td class="cell_header cell_center" style="width: 60px">
			設定
		</td>
		<td class="cell_header cell_center" style="width: 60px">
			削除
		</td>
	</tr>
	<%
	Select Case apintSearch_SupportTani
	Case P_CON_SUPPORT_TANI_INDIVIDUAL
		'○○個別
		For xIdx = 0 To UBound(vListTbl, 2)
			xFlg = False
			xCode = vListTbl(0, xIdx)
			xText = vListTbl(1, xIdx)
			If xLabelCode <> CStr(vListTbl(2, xIdx)) Then
				xLabelCode = CStr(vListTbl(2, xIdx))
				xLabelText = CStr(vListTbl(3, xIdx))
				xFlg = True
			End If
			If xFlg Then
	%>
	<tr>
		<td class="sub_cell_header3" style="height:20px; padding-left: 5px;" colspan="5">
			<% = xLabelCode %>　<% = xLabelText %>
		</td>
	</tr>
	<%		End If %>
	<tr id="trObMeisai_<% = xIdx %>">
		<td class="cell_field cell_right">
			<% = xCode %>
		</td>
		<td class="cell_field cell_left">
			<% = xText %>
		</td>
		<td class="cell_field cell_center">
			<span id="idObMeisai_Setting_<% = xIdx %>"><% = cfIIf(CInt(vListTbl(4, xIdx)) > 0, "済", "") %></span>
			<input type="hidden" id="hidObMeisai_HacchuBunruiCd_<% = xIdx %>"	value="<% = vListTbl(0, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_HacchuBunruiName_<% = xIdx %>"	value="<% = vListTbl(1, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_GyotaiTenpoCd_<% = xIdx %>"	value="<% = vListTbl(2, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_GyotaiTenpoName_<% = xIdx %>"	value="<% = vListTbl(3, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_PatternId_<% = xIdx %>"		value="<% = vListTbl(4, xIdx) %>" />
		</td>
		<td class="cell_field cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" name="imgEdit" class="img_button" alt="設定"
			 onclick="asOpenPopupObPatternDetailLayer(<% = xIdx %>)" />
		</td>
		<td class="cell_field cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" name="imgDelete" id="imgObMeisai_Delete_<% = xIdx %>"
			 class="img_button <% = cfIIf(CInt(vListTbl(4, xIdx)) > 0, "", "img_nodisp") %>"
			 alt="削除"
			 onclick="asDeleteObPatternDetail(<% = xIdx %>)" />
		</td>
	</tr>
	<%
		Next
	Case P_CON_SUPPORT_TANI_COMMON
		'○○共通
		Dim xHacchuBunruiNameDisplay
		xIdx = 0
		Do While xIdx <= UBound(vListTbl, 2)
			xCode = CStr(vListTbl(0, xIdx))
			xText = CStr(vListTbl(1, xIdx))
	%>
	<tr id="trObMeisai_<% = xIdx %>">
		<td class="cell_field cell_right" style="vertical-align: top; padding-top: 7px;">
			<% = xCode %>
		</td>
		<td class="cell_field cell_left">
			<%
			xHacchuBunruiNameDisplay = vListTbl(2, xIdx) & "　" & vListTbl(3, xIdx)
			xFlg = False
			Do While xIdx < UBound(vListTbl, 2)
				If xCode <> CStr(vListTbl(0, xIdx + 1)) Then
					Exit Do
				End If
				If xText <> CStr(vListTbl(1, xIdx + 1)) Then
					xFlg = True
				End If
				xIdx = xIdx + 1
				xHacchuBunruiNameDisplay = xHacchuBunruiNameDisplay & "<br />" & vListTbl(2, xIdx) & "　" & vListTbl(3, xIdx)
			Loop
			If xFlg Then
				xText = xText & "　他"
			End If
			%>
			<span onclick="asChangeHacchuBunruiNameDisplay(<% = xIdx %>)">
				<img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" id="imgHacchuBunruiNameToggle_<% = xIdx %>" class="img_button img_tree_icon" alt="開く" />
				<% = xText %>
			</span>
			<div id="idHacchuBunruiNameDisplay_<% = xIdx %>" class="nodisp" style="margin-left: 20px;">
				<% = xHacchuBunruiNameDisplay %>
			</div>
		</td>
		<td class="cell_field cell_center" style="vertical-align: top; padding-top: 7px;">
			<span id="idObMeisai_Setting_<% = xIdx %>"><% = cfIIf(CInt(vListTbl(4, xIdx)) > 0, "済", "") %></span>
			<input type="hidden" id="hidObMeisai_HacchuBunruiCd_<% = xIdx %>"	value="<% = xCode %>" />
			<input type="hidden" id="hidObMeisai_HacchuBunruiName_<% = xIdx %>"	value="<% = xText %>" />
			<input type="hidden" id="hidObMeisai_GyotaiTenpoCd_<% = xIdx %>"	value="<% = vListTbl(2, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_GyotaiTenpoName_<% = xIdx %>"	value="<% = vListTbl(3, xIdx) %>" />
			<input type="hidden" id="hidObMeisai_PatternId_<% = xIdx %>"		value="<% = vListTbl(4, xIdx) %>" />
		</td>
		<td class="cell_field cell_center" style="vertical-align: top; padding-top: 3px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" name="imgEdit" class="img_button" alt="設定"
			 onclick="asOpenPopupObPatternDetailLayer(<% = xIdx %>)" />
		</td>
		<td class="cell_field cell_center" style="vertical-align: top; padding-top: 3px;">
			<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" name="imgDelete" id="imgObMeisai_Delete_<% = xIdx %>"
			 class="img_button <% = cfIIf(CInt(vListTbl(4, xIdx)) > 0, "", "img_nodisp") %>"
			 alt="削除"
			 onclick="asDeleteObPatternDetail(<% = xIdx %>)" />
		</td>
	</tr>
	<%
			xIdx = xIdx + 1
		Loop
	End Select
	%>
	</table>
</div>
<%
End Sub
%>
