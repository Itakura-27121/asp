<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  モジュール名	: sub_search_shain_result.asp
'*  版数			: 001
'*  機能概要		: 検索結果画面を作成
'*  備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

	Call asSearchShain_MeisaiHtml()

Sub asSearchShain_MeisaiHtml()
'************************************************************************
'*	関数名			: Sub asSearchShain_MeisaiHtml 
'*	版数			: 001
'*	機能概要		: 検索結果明細HTMLを出力
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xKigyoCd		'企業CD
Dim xKigyoNm		'企業略称
Dim xTenpoCd		'所属店舗CD
Dim xTenpoNm		'所属店舗名称
Dim xShainCd		'社員CD
Dim xShainNm		'氏名

Dim xKigyoCdBefore	'企業CDのブレーク用
Dim xTenpoCdBefore	'店舗CDのブレーク用
Dim xCodeContent	'社員CD部分のHTML
Dim xNameContent	'氏名部分のHTML
Dim xIdx
	
	' 現在ページ
	xPage = apSearchShain_RcdNumber/CLng(apSearchShain_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchShain_ShainCnt + CLng(apSearchShain_DispMaxCnt) - 1) \ CLng(apSearchShain_DispMaxCnt)
	If apSearchShain_Result = BUTTON_BACK Or apSearchShain_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchShain_Result = BUTTON_NEXT Or apSearchShain_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="100px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearchShain_DispMaxCnt" value="<% = apSearchShain_DispMaxCnt %>" />
					<input type="hidden" id="hidSearchShain_RcdNumber" value="<% = apSearchShain_RcdNumber %>" />
				</td>
				<td width="10px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchShainPrev" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td class="common_search_cell_title">
					件数：<strong><% = apSearchShain_ShainCnt %></strong>件（
					<select size="1" id="selSearchShainPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xPageMax %>）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchShainNext" alt="次のデータ" class="img_button"
					 onclick="asjMoveNextPage();" style="visibility:<% = xVisibleBtnNext %>;" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<%'明細 %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td width="60px" class="sub_cell_header cell_center">従業員CD</td>
		<td width="*" class="sub_cell_header cell_center">氏　名</td>
		<%	If apSearchShain_Shonin = 1 Then %>
		<td width="44px" class="sub_cell_header cell_center">承認</td>
		<%	End If %>
	</tr>
	</table>
<%
	If apSearchShain_ShainCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0px; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0px">
<%
		xKigyoCdBefore = 0
		xTenpoCdBefore = -1
		For xIdx = 0 To UBound(apSearchShain_ShainTbl, 2)
			xKigyoCd = CLng(apSearchShain_ShainTbl(0, xIdx))
			xKigyoNm = CStr(apSearchShain_ShainTbl(1, xIdx))
			xTenpoCd = CLng(apSearchShain_ShainTbl(2, xIdx))
			xTenpoNm = CStr(apSearchShain_ShainTbl(3, xIdx))
			xShainCd = CLng(apSearchShain_ShainTbl(4, xIdx))
			xShainNm = CStr(apSearchShain_ShainTbl(5, xIdx))
			If afIsTMF611() Then
				'○企業でグループ化
				If xKigyoCdBefore <> xKigyoCd Then
					xKigyoCdBefore = xKigyoCd
					xTenpoCdBefore = -1
%>
		<tr>
			<%	If apSearchShain_Shonin = 1 Then %>
			<td class="sub_cell_header sub_cell_header2" colspan="3"><% = xKigyoNm %></td>
			<%	Else %>
			<td class="sub_cell_header sub_cell_header2" colspan="2"><% = xKigyoNm %></td>
			<%	End If %>
		</tr>
<%
				End If
			End If
			
			If apSearchShain_SortOrder = 1 Then
				'○店舗ソート時、店舗でグループ化
				If xTenpoCdBefore <> xTenpoCd Then
					xTenpoCdBefore = xTenpoCd
					If xTenpoCd = 0 Then
						xNameContent = "社　　　　員"
					Else
						xNameContent = xTenpoNm
					End If
%>
		<tr>
			<%	If apSearchShain_Shonin = 1 Then %>
			<td class="sub_cell_header sub_cell_header3" colspan="3"><% = xNameContent %></td>
			<%	Else %>
			<td class="sub_cell_header sub_cell_header3" colspan="2"><% = xNameContent %></td>
			<%	End If %>
		</tr>
<%
				End If
			End If
			
			'○従業員列の表示
			If xTenpoCd = 0 And apSearchShain_TenpoKbn <> 1 Then
				xCodeContent = xShainCd
				xNameContent = xShainNm
			Else
				xCodeContent = "<a href=""javascript:asjChoiceShain(" & xKigyoCd & ", " & xShainCd & ");"">" & xShainCd & "</a>"
				xNameContent = "<a href=""javascript:asjChoiceShain(" & xKigyoCd & ", " & xShainCd & ");"">" & xShainNm & "</a>"
			End If
%>
		<tr>
			<td width="60px" class="sub_cell_field cell_right"><% = xCodeContent %></td>
			<td width="520px" class="sub_cell_field"><% = xNameContent %></td>
			<%	If apSearchShain_Shonin = 1 Then %>
			<td width="44px" class="sub_cell_field cell_center">
				<input type="checkbox" id="chkSearchShainShonin_<% = xIdx %>" value="<% = xKigyoCd & ":" & xShainCd %>" />
			</td>
			<%	End If %>
		</tr>
<%
		Next
%>
		</table>
	</div>
	<%	If apSearchShain_Shonin = 1 Then %>
	<div id="search_shain_divSaveButtonBlock" style="width: 95%; margin-top:10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_SHONIN %>" id="imgSearchShainShonin" alt="承認" class="img_right img_button"
		 onclick="asjSearchShain_Shonin(<% = (UBound(apSearchShain_ShainTbl, 2) + 1) %>);" />
	</div>
	<%	End If %>
<%
	End If
%>
</div>
<%
End Sub

Sub asSearchShain_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchShain_MessageHtml
'*	版数			: 001
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
