<!-- hacchuBunruiMeisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_HacchuBunruiMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuBunruiMeisai() 
'*  機能概要    : 発注分類明細画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_WAIT Then
		'待ち合わせ中のHTMLを表示する
		Call asCreateHtml_HacchuBunruiMeisai_Wait()
		Exit Sub
	End If
	
	'初期表示画面のHTMLはすべて含む
	Call asCreateHtml_Search()
	
	'メッセージ表示判定
	If apintHacchuBunruiMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintHacchuBunruiMeisai_ErrorMessage)
		Exit Sub
	End If
	If apintHacchuBunruiMeisai_ObRegistStatus = P_CON_OB_REGIST_STATUS_SUCCESSFUL Then
		'更新が終了しました。
		Call asCreateHtml_CreateMessageHtml(MSG_INF003)
		Exit Sub
	End If
	Select Case apintHacchuBunruiMeisai_SearchResult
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
<div id="divDisplayJyoken" class="nodisp">
	<table>
	<colgroup>
		<col width="130px" />
		<col width="70px" />
		<col width="80px" />
		<col width="90px" />
		<col width="90px" />
		<col width="280px" />
		<col />
	</colgroup>
	<tr>
		<td>発注分類設定単位 ： </td>
		<td><% = afGetHacchuBunruiTaniName(apintSearch_HacchuBunruiTani) %></td>
		<td>支援単位 ： </td>
		<td><% = afGetSupportTaniName(apintSearch_HacchuBunruiTani, apintSearch_SupportTani) %></td>
		<td>支援パターン ： </td>
		<td><% = afGetSupportPatternName(apintSearch_SupportPattern, apintSearch_RegistMethod) %></td>
		<td><img class="img_right img_button CommandButton" name="imgCmdBackToUrl" alt="戻る" src="<%= G_CON_IMG_BTN_SUB_RETURN%>" /></td>
	</tr>
	</table>
</div>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divHacchuBunruiMeisai">
<%
	Call asCreateHtml_HacchuBunruiMeisai_Meisai(apintHacchuBunruiMeisai_MaxCount, aplngHacchuBunruiMeisai_RcdNumber, apintHacchuBunruiMeisai_RcdCount, apstrHacchuBunruiMeisai_ListTbl, apintHacchuBunruiMeisai_SearchResult)
%>
</div>
<%'CSVダウンロード用%>
<div id="divHacchuBunruiDownload">
</div>
<form name="frmHacchuBunruiDownload" id="frmHacchuBunruiDownload" action="../tmfe00/hacchuBunruiMeisai_csvDownload.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidHacchuBunruiTani"	value="<% = apintSearch_HacchuBunruiTani %>" />
	<input type="hidden" name="hidShoriId"			value="<% = apstrHacchuBunruiMeisai_ShoriId %>" />
	<input type="hidden" name="hidDownloadType"		value="<% = P_CON_DOWNLOAD_TYPE_CURRENT %>" />
	<input type="hidden" name="hidLogName"			value="<% = apstrLogName %>" />
</form>
<%'画面遷移用フォーム%>
<form name="frmHacchuBunrui" id="frmHacchuBunrui" action="../tmfe00/default.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidShoriMode"				id="hidHacchuBunrui_ShoriMode" />
	<input type="hidden" name="hidDisplayPattern"			id="hidHacchuBunrui_DisplayPattern"			value="<% = apintSearch_DisplayPattern %>" />
	<input type="hidden" name="hidExecuteSupport"			id="hidHacchuBunrui_ExecuteSupport"			value="<% = apintHacchuBunruiMeisai_ExecuteSupport %>" />
	<input type="hidden" name="hidObRegistStatus"			id="hidHacchuBunrui_ObRegistStatus"			value="<% = apintHacchuBunruiMeisai_ObRegistStatus %>" />
	<input type="hidden" name="hidFromHacchuBunruiMeisai"	id="hidHacchuBunrui_FromHacchuBunruiMeisai"	value="1" />
	<input type="hidden" name="hidCreateDate"				id="hidHacchuBunrui_CreateDate"				value="<% = apstrHacchuBunruiMeisai_CreateDate %>" />
	<input type="hidden" name="hidShoriId"					id="hidHacchuBunrui_ShoriId"				value="<% = apstrHacchuBunruiMeisai_ShoriId %>" />
	<%'検索画面項目%>
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoMeisaiDisplayTani"		value="<% = apintSearch_MeisaiDisplayTani %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoSearch_HacchuBunruiTani"	value="<% = apintSearch_HacchuBunruiTani %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoSearch_SupportTani"		value="<% = apintSearch_SupportTani %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selGyotai"					value="<% = apintSearch_GyotaiCd %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTenpo"					value="<% = apintSearch_TenpoIdx %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selHacchuBunrui"			value="<% = apintSearch_HacchuBunruiCd %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoSupportPattern"			value="<% = apintSearch_SupportPattern %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoRegistMethod"			value="<% = apintSearch_RegistMethod %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoDeleteJyoken"			value="<% = apintSearch_DeleteJyoken %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selDeleteJyokenKikan"		value="<% = apstrSearch_DeleteJyokenKikan %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_rdoMenuCodeShiteiMethod"	value="<% = apintSearch_MenuCodeMethod %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_txtMenuCodeFrom"			value="<% = apstrSearch_MenuCodeFrom %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_txtMenuCodeTo"				value="<% = apstrSearch_MenuCodeTo %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_txtMenuName"				value="<% = apstrSearch_MenuName %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_txtMenuCode"				value="<% = apstrSearch_MenuCode %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuGroup"				value="<% = apstrSearch_MenuGroup %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuBumon"				value="<% = apstrSearch_MenuBumon %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuBunrui1"				value="<% = apstrSearch_MenuBunrui1 %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuBunrui2"				value="<% = apstrSearch_MenuBunrui2 %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selBumon"					value="<% = apstrSearch_Bumon %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selShiiresaki"				value="<% = apstrSearch_Shiiresaki %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selDaiBunrui"				value="<% = apstrSearch_DaiBunrui %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selChuBunrui"				value="<% = apstrSearch_ChuBunrui %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selRecipeUpdateDate_Y"		value="<% = Left(apstrSearch_RecipeUpdateDate, 4) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selRecipeUpdateDate_M"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 6, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selRecipeUpdateDate_D"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 9, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanF_Y"			value="<% = Left(apstrSearch_MenuKikanF, 4) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanF_M"			value="<% = Mid(apstrSearch_MenuKikanF, 6, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanF_D"			value="<% = Mid(apstrSearch_MenuKikanF, 9, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanT_Y"			value="<% = Left(apstrSearch_MenuKikanT, 4) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanT_M"			value="<% = Mid(apstrSearch_MenuKikanT, 6, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selMenuKikanT_D"			value="<% = Mid(apstrSearch_MenuKikanT, 9, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanF_Y"			value="<% = Left(apstrSearch_TaishoKikanF, 4) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanF_M"			value="<% = Mid(apstrSearch_TaishoKikanF, 6, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanF_D"			value="<% = Mid(apstrSearch_TaishoKikanF, 9, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanT_Y"			value="<% = Left(apstrSearch_TaishoKikanT, 4) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanT_M"			value="<% = Mid(apstrSearch_TaishoKikanT, 6, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selTaishoKikanT_D"			value="<% = Mid(apstrSearch_TaishoKikanT, 9, 2) %>" />
	<input type="hidden" class="hidHacchuBunrui_Search" id="hidHacchuBunrui_selDisplayCount"			value="<% = apintHacchuBunruiMeisai_MaxCount %>" />
</form>


<%
'--------------------------------------------------
' オーダーブック反映詳細レイヤ
'--------------------------------------------------
%>
<div id="idHacchuBunruiMeisaiDetailLayer" class="PopupWrapper tmfe00Layer" style="width: 830px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
			<div class="divTitleBox3">オーダーブック反映詳細</div>
		</div>
	</div>
	<div id="idHacchuBunruiMeisaiDetailLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
End Sub

Sub asCreateHtml_HacchuBunruiMeisai_Meisai(vMaxCount, vRcdNumber, vRcdCount, vListTbl(), vSearchResult)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuBunruiMeisai_Meisai() 
'*  機能概要    : 発注分類明細画面のHTMLを出力する（明細部）
'*  引数        : vMaxCount         : データ表示件数
'*              : vRcdNumber        : データレコード位置
'*              : vRcdCount         : データ数
'*              : vListTbl          : データリスト
'*              : vSearchResult     : データ検索結果
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	If apintHacchuBunruiMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintHacchuBunruiMeisai_ErrorMessage)
		Exit Sub
	End If
	If apintHacchuBunruiMeisai_ObRegistStatus = P_CON_OB_REGIST_STATUS_SUCCESSFUL Then
		'更新が終了しました。
		Call asCreateHtml_CreateMessageHtml(MSG_INF003)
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
	Dim xTrClass
	Dim xTdClass
	Dim xEnabled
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
<div id="divPageButtons" class="nodisp">
	<table>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgHacchuBunruiMeisai_SelectAll" class="img_button" alt="全選択"
			 onclick="$('.chkHacchuBunruiMeisaiMain_Flg').attr('checked','checked');asOnChangeCheckbox_HacchuBunruiMeisaiMain();" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgHacchuBunruiMeisai_SelectAllCancel" class="img_button" alt="全選択解除"
			 onclick="$('.chkHacchuBunruiMeisaiMain_Flg').removeAttr('checked');asOnChangeCheckbox_HacchuBunruiMeisaiMain();" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgHacchuBunruiMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_HacchuBunruiMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgHacchuBunruiMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_HacchuBunruiMeisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selHacchuBunruiMeisai_Page" class="selNum4" onchange="asPageMove_HacchuBunruiMeisai(this);">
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
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgHacchuBunruiMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_HacchuBunruiMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgHacchuBunruiMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_HacchuBunruiMeisai(this);" />
		</td>
		<% If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
		<td width="250px" class="cell_right">
		<% Else %>
		<td width="130px" class="cell_right">
		<% End If %>
			表示件数
			<select id="selHacchuBunruiMeisai_DisplayCount" class="selNum3" onchange="onChange_HacchuBunruiMeisai_DisplayCount(this.value);">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(vMaxCount, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidHacchuBunruiMeisai_ShoriId"       value="<% = apstrHacchuBunruiMeisai_ShoriId %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_CreateDate"    value="<% = apstrHacchuBunruiMeisai_CreateDate %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_MaxCount"      value="<% = apintHacchuBunruiMeisai_MaxCount %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_RcdNumber"     value="<% = aplngHacchuBunruiMeisai_RcdNumber %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_PageMax"       value="<% = xPageMax %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_CountSelected" value="<% = apintHacchuBunruiMeisai_CountSelected %>" />
	<input type="hidden" id="hidHacchuBunruiMeisai_CountCurrent"  value="0" />
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divHacchuBunruiMeisaiMain" class="divMaisaiMain nodisp" width="900px;">
	<table class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="30px">
		<col width="70px">
		<col width="250px">
		<col width="50px">
		<col width="50px">
		<col width="50px">
		<col width="50px">
		<col width="60px">
		<% If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
		<col width="130px">
		<% End If %>
	</colgroup>
	<%
	Select Case apintSearch_SupportTani
	Case P_CON_SUPPORT_TANI_INDIVIDUAL
		'業態個別 or 店舗個別
		xLabelCode = "発注分類CD"
		xLabelText = "発注分類名"
	Case P_CON_SUPPORT_TANI_COMMON
		Select Case apintSearch_HacchuBunruiTani
		Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
			'業態共通
			xLabelCode = "業態CD"
			xLabelText = "業態名"
		Case P_CON_HACCHU_BUNRUI_TANI_TENPO
			'店舗共通
			xLabelCode = "店舗CD"
			xLabelText = "店舗名"
		End Select
	End Select
	%>
	<tr>
		<td class="cell_header cell_center" rowspan="2">
			選択
		</td>
		<td class="cell_header cell_center" rowspan="2">
			<% = xLabelCode %>
		</td>
		<td class="cell_header cell_center" rowspan="2">
			<% = xLabelText %>
		</td>
		<td class="cell_header cell_center" colspan="4">
			食材件数
		</td>
		<td class="cell_header cell_center" rowspan="2">
			修正
		</td>
		<% If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
		<td class="cell_header cell_center" rowspan="2">
			OB反映日時
		</td>
		<% End If %>
	</tr>
	<tr>
		<td class="cell_header cell_center">
			変更前
		</td>
		<td class="cell_header cell_center">
			追加
		</td>
		<td class="cell_header cell_center">
			削除
		</td>
		<td class="cell_header cell_center">
			変更後
		</td>
	</tr>
	<% For xIdx = 0 To UBound(vListTbl, 2)
		xFlg = False
		Select Case apintSearch_SupportTani
		Case P_CON_SUPPORT_TANI_INDIVIDUAL
			xCode = vListTbl(2, xIdx)
			xText = vListTbl(4, xIdx)
			Select Case apintSearch_HacchuBunruiTani
			Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
				'業態個別
				If xLabelCode <> CStr(vListTbl(0, xIdx)) Or xLabelText <> CStr(vListTbl(3, xIdx)) Then
					xLabelCode = CStr(vListTbl(0, xIdx))
					xLabelText = CStr(vListTbl(3, xIdx))
					xFlg = True
				End If
			Case P_CON_HACCHU_BUNRUI_TANI_TENPO
				'店舗個別
				If xLabelCode <> CStr(vListTbl(1, xIdx)) Or xLabelText <> CStr(vListTbl(3, xIdx)) Then
					xLabelCode = CStr(vListTbl(1, xIdx))
					xLabelText = CStr(vListTbl(3, xIdx))
					xFlg = True
				End If
			End Select
		Case P_CON_SUPPORT_TANI_COMMON
			If xLabelCode <> CStr(vListTbl(2, xIdx)) Or xLabelText <> CStr(vListTbl(4, xIdx)) Then
				xLabelCode = CStr(vListTbl(2, xIdx))
				xLabelText = CStr(vListTbl(4, xIdx))
				xFlg = True
			End If
			Select Case apintSearch_HacchuBunruiTani
			Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
				'業態共通
				xCode = vListTbl(0, xIdx)
				xText = vListTbl(3, xIdx)
			Case P_CON_HACCHU_BUNRUI_TANI_TENPO
				'店舗共通
				xCode = vListTbl(1, xIdx)
				xText = vListTbl(3, xIdx)
			End Select
		End Select
		If CInt(vListTbl(6, xIdx)) = 1 Then
			xEnabled = False
			xTrClass = ""
		Else
			xEnabled = True
			xTrClass = "trHacchuBunruiMeisaiMain"
		End If
		If CInt(vListTbl(6, xIdx)) = 1 Or apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_NONE Then
			xTdClass = "cell_field cell_field_gray"
		Else
			xTdClass = "cell_field"
		End If
		If xFlg Then
	%>
	<tr>
		<% If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
		<td class="sub_cell_header3" style="height:20px; padding-left: 5px;" colspan="9">
		<% Else %>
		<td class="sub_cell_header3" style="height:20px; padding-left: 5px;" colspan="8">
		<% End If %>
			<% = xLabelCode %>　<% = xLabelText %>
		</td>
	</tr>
	<%	End If %>
	<tr class="<% = xTrClass %>">
		<td class="cell_field cell_center">
			<% If xEnabled Then %>
			<input type="checkbox" id="chkHacchuBunruiMeisaiMain_Flg_<% = xIdx %>" class="chkHacchuBunruiMeisaiMain_Flg"
			 value="<% = vListTbl(0, xIdx) & ":" & vListTbl(1, xIdx) & ":" & vListTbl(2, xIdx) %>"
			 onclick="asOnChangeCheckbox_HacchuBunruiMeisaiMain()"
			 <% = cfCompareToChecked(CInt(vListTbl(5, xIdx)), 1) %>
			 />
			<% Else %>
			<input type="checkbox" value="0" disabled <% = cfCompareToChecked(CInt(vListTbl(5, xIdx)), 1) %> />
			<% End If %>
		</td>
		<td class="cell_field cell_right">
			<% = xCode %>
		</td>
		<td class="cell_field cell_left">
			<% = xText %>
		</td>
		<td class="cell_field cell_right">
			<%'変更前%>
			<span id="idHacchuBunrui_BeforeCount_<% = xIdx %>"><% = vListTbl(8, xIdx) %></span>
		</td>
		<td class="<% = xTdClass %> cell_right">
			<%'追加%>
			<span id="idHacchuBunrui_AddCount_<% = xIdx %>"><% = vListTbl(9, xIdx) %></span>
		</td>
		<td class="<% = xTdClass %> cell_right">
			<%'削除%>
			<span id="idHacchuBunrui_DelCount_<% = xIdx %>"><% = vListTbl(10, xIdx) %></span>
		</td>
		<td class="<% = xTdClass %> cell_right" style="<% = cfIIf(CInt(vListTbl(6, xIdx)) = 1, "", "color:red") %>">
			<%'変更後%>
			<span id="idHacchuBunrui_AfterCount_<% = xIdx %>"><% = vListTbl(11, xIdx) %></span>
		</td>
		<td class="<% = xTdClass %> %> cell_center">
			<% If apstrHacchuBunruiMeisai_ShoriId <> "0" And CInt(vListTbl(6, xIdx)) = 0 Then %>
			<img src="<% = G_CON_IMG_BTN_SUB_MODIFY %>" name="imgSubModify" class="img_button" alt="修正"
			 onclick="asOpenPopupHacchuBunruiMeisaiDetailLayer(<% = xIdx %>, <% = vListTbl(0, xIdx) %>, <% = vListTbl(1, xIdx) %>, <% = vListTbl(2, xIdx) %>)"
			 />
			<input type="hidden" id="hidHacchuBunrui_GyotaiTenpoName_<% = xIdx %>"	value="<% = vListTbl(3, xIdx) %>" />
			<input type="hidden" id="hidHacchuBunrui_HacchuBunruiName_<% = xIdx %>"	value="<% = vListTbl(4, xIdx) %>" />
			<% Else %>
			&nbsp;
			<% End If %>
		</td>
		<% If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL Then %>
		<td class="cell_field cell_left">
			<%'OB反映日時%>
			<% = vListTbl(12, xIdx) %>
		</td>
		<% End If %>
	</tr>
	<% Next %>
	</table>
</div>
<%
End Sub


Sub asCreateHtml_HacchuBunruiMeisai_Wait()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuBunruiMeisai_Wait()
'*  機能概要    : 発注分類明細画面のHTMLを出力する（待ち合わせ中）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Const MAX_STEP = 5
Dim xRate
	xRate = apintHacchuBunruiMeisai_ExecRate * 100 / MAX_STEP

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
%>
<div id="idCommonMessageBlock" style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;">作成支援実行中です。しばらくお待ちください。<br><% = MAX_STEP %>ステップ中<% = apintHacchuBunruiMeisai_ExecRate %>ステップ目まで処理完了</div>
</div>
<table style="width: 300px; height: 30px; margin: 50px 300px; border: 1px solid black; align: center;" cellspacing="0" cellpadding="0">
<tr>
	<td>
		<table style="width: 100%; height: 100%;">
		<tr>
			<% If apintHacchuBunruiMeisai_ExecRate = 0 Then %>
			<td width="100%" style="text-align: center; color: black; background-color: #dcdcdc">&nbsp;</td>
			<% Else %>
			<td width="<% = xRate %>%" style="text-align: center; color: white; background-color: #ff6699">&nbsp;</td>
			<td width="*" style="color: black; background-color: #dcdcdc">&nbsp;</td>
			<% End If %>
		</tr>
		</table>
	</td>
</tr>
</table>
<%'画面遷移用フォーム%>
<form name="frmCheckExecRate" action="../tmfe00/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidShoriMode"		value="<% = P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>" />
	<input type="hidden" name="hidDisplayPattern"	value="<% = apintSearch_DisplayPattern %>" />
	<input type="hidden" name="hidExecuteSupport"	value="<% = P_CON_EXECUTE_SUPPORT_WAIT %>" />
	<input type="hidden" name="hidWaitCount"		value="<% = apintHacchuBunruiMeisai_WaitCount %>" />
	<input type="hidden" name="hidExecRate"			value="<% = apintHacchuBunruiMeisai_ExecRate %>" />
	<input type="hidden" name="hidCreateDate"		value="<% = apstrHacchuBunruiMeisai_CreateDate %>" />
	<%'検索画面項目%>
	<input type="hidden" name="rdoMeisaiDisplayTani"		value="<% = apintSearch_MeisaiDisplayTani %>" />
	<input type="hidden" name="rdoSearch_HacchuBunruiTani"	value="<% = apintSearch_HacchuBunruiTani %>" />
	<input type="hidden" name="rdoSearch_SupportTani"		value="<% = apintSearch_SupportTani %>" />
	<input type="hidden" name="selGyotai"					value="<% = apintSearch_GyotaiCd %>" />
	<input type="hidden" name="selTenpo"					value="<% = apintSearch_TenpoIdx %>" />
	<input type="hidden" name="selHacchuBunrui"				value="<% = apintSearch_HacchuBunruiCd %>" />
	<input type="hidden" name="rdoSupportPattern"			value="<% = apintSearch_SupportPattern %>" />
	<input type="hidden" name="rdoRegistMethod"				value="<% = apintSearch_RegistMethod %>" />
	<input type="hidden" name="rdoDeleteJyoken"				value="<% = apintSearch_DeleteJyoken %>" />
	<input type="hidden" name="selDeleteJyokenKikan"		value="<% = apstrSearch_DeleteJyokenKikan %>" />
	<input type="hidden" name="rdoMenuCodeShiteiMethod"		value="<% = apintSearch_MenuCodeMethod %>" />
	<input type="hidden" name="txtMenuCodeFrom"				value="<% = apstrSearch_MenuCodeFrom %>" />
	<input type="hidden" name="txtMenuCodeTo"				value="<% = apstrSearch_MenuCodeTo %>" />
	<input type="hidden" name="txtMenuName"					value="<% = apstrSearch_MenuName %>" />
	<input type="hidden" name="txtMenuCode"					value="<% = apstrSearch_MenuCode %>" />
	<input type="hidden" name="selMenuGroup"				value="<% = apstrSearch_MenuGroup %>" />
	<input type="hidden" name="selMenuBumon"				value="<% = apstrSearch_MenuBumon %>" />
	<input type="hidden" name="selMenuBunrui1"				value="<% = apstrSearch_MenuBunrui1 %>" />
	<input type="hidden" name="selMenuBunrui2"				value="<% = apstrSearch_MenuBunrui2 %>" />
	<input type="hidden" name="selBumon"					value="<% = apstrSearch_Bumon %>" />
	<input type="hidden" name="selShiiresaki"				value="<% = apstrSearch_Shiiresaki %>" />
	<input type="hidden" name="selDaiBunrui"				value="<% = apstrSearch_DaiBunrui %>" />
	<input type="hidden" name="selChuBunrui"				value="<% = apstrSearch_ChuBunrui %>" />
	<input type="hidden" name="selRecipeUpdateDate_Y"		value="<% = Left(apstrSearch_RecipeUpdateDate, 4) %>" />
	<input type="hidden" name="selRecipeUpdateDate_M"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 6, 2) %>" />
	<input type="hidden" name="selRecipeUpdateDate_D"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 9, 2) %>" />
	<input type="hidden" name="selMenuKikanF_Y"				value="<% = Left(apstrSearch_MenuKikanF, 4) %>" />
	<input type="hidden" name="selMenuKikanF_M"				value="<% = Mid(apstrSearch_MenuKikanF, 6, 2) %>" />
	<input type="hidden" name="selMenuKikanF_D"				value="<% = Mid(apstrSearch_MenuKikanF, 9, 2) %>" />
	<input type="hidden" name="selMenuKikanT_Y"				value="<% = Left(apstrSearch_MenuKikanT, 4) %>" />
	<input type="hidden" name="selMenuKikanT_M"				value="<% = Mid(apstrSearch_MenuKikanT, 6, 2) %>" />
	<input type="hidden" name="selMenuKikanT_D"				value="<% = Mid(apstrSearch_MenuKikanT, 9, 2) %>" />
	<input type="hidden" name="selTaishoKikanF_Y"			value="<% = Left(apstrSearch_TaishoKikanF, 4) %>" />
	<input type="hidden" name="selTaishoKikanF_M"			value="<% = Mid(apstrSearch_TaishoKikanF, 6, 2) %>" />
	<input type="hidden" name="selTaishoKikanF_D"			value="<% = Mid(apstrSearch_TaishoKikanF, 9, 2) %>" />
	<input type="hidden" name="selTaishoKikanT_Y"			value="<% = Left(apstrSearch_TaishoKikanT, 4) %>" />
	<input type="hidden" name="selTaishoKikanT_M"			value="<% = Mid(apstrSearch_TaishoKikanT, 6, 2) %>" />
	<input type="hidden" name="selTaishoKikanT_D"			value="<% = Mid(apstrSearch_TaishoKikanT, 9, 2) %>" />
	<input type="hidden" name="selDisplayCount"				value="<% = apintHacchuBunruiMeisai_MaxCount %>" />
</form>
<%
End Sub
%>
