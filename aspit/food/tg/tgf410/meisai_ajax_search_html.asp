<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

'************************************************************************
'*  ファイル名  : meisai_ajax_serch_html.asp
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************

	'--------------------------------------------------
	' Javascript読み込み
	'--------------------------------------------------
''	Call asCreateJavascriptHtml_AjaxMeisai()
	
	'--------------------------------------------------
	' 検索条件表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Jyoken()

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Main()



End Sub


Sub asCreateHtml_Meisai_Search_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Jyoken()
'*  機能概要    : 検索条件表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xDate
	
	xDate = Year(xstrProductionDate) & "年" & Month(xstrProductionDate) & "月" & Day(xstrProductionDate) & "日 (" & WeekDayName(Weekday(xstrProductionDate), True) & ")"

	%>
	<div id="idDisplayJyoken" class="divKensakuFrame" style="width:800px;">
		<table style="width:100%;">
		<%
		If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
		%>
			<tr>
				<td class="cell_left" width="6%">店舗</td>
				<td class="cell_right" width="1%">：</td>
				<td class="cell_right" width="4%"><%= aplngTenpoCd %></td>
				<td class="cell_left" width="38%"><%= xstrTenpoNm %></td>
				<td width="7%"></td>
				<td width="1%"></td>
			</tr>
		<%
		End If
		%>
		<tr>
			<td class="cell_left">部門</td>
			<td class="cell_right">：</td>
			<td class="cell_right"><%= cfIIf(xintBumon = 0, "", xintBumon) %></td>
			<td class="cell_left"><%= xstrBumonNm %></td>
			<td class="cell_left">生産日</td>
			<td class="cell_right">：</td>
			<td class="cell_left"><% = xDate %></td>
		</tr>
		</table>

		<%
		'ページ遷移用hidden項目 
		%>
		<input type="hidden" id="hidTenpoCd"		value="<%= aplngTenpoCd %>">
		<input type="hidden" id="hidTenpoNm"		value="<%= xstrTenpoNm %>">
		<input type="hidden" id="hidBumonCd"		value="<%= xintBumon %>">
		<input type="hidden" id="hidBumonNm"		value="<%= xstrBumonNm %>">
		<input type="hidden" id="hidProductionDate"	value="<%= xstrProductionDate %>">
	</div>
	<br>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
	Dim xIdx
	Dim xBGColor
	Dim xdecRecip
	Dim xdecZaiko
	Dim xDaiB_Cd
	Dim xChuB_Cd
	Dim xLastTime_DaiB_Cd
	Dim xLastTime_ChuB_Cd
	Dim xSpace3
	Dim xSpace10
	
	xLastTime_DaiB_Cd = 0
	xLastTime_ChuB_Cd = 0
	xSpace3 = "&nbsp;&nbsp;&nbsp;"
	xSpace10 = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
%>
	<div id="idDisplayMeisai" style="width:1000px;">
		<%
		Call asCreateHtml_Meisai_Search_Header()
		%>

		<table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">

			<!-- ヘッダ部 -->
			<tr>
				<td class="cell_header cell_center" rowspan="2" width="12%">
					食材コード
				</td>
				<td class="cell_header cell_center" rowspan="2">
					食材名称
				</td>
				<td class="cell_header cell_center" rowspan="2"  width="13%">
					レシピ<br>登録量
				</td>	
				<td class="cell_header cell_center" rowspan="2"  width="7%">
					在庫<br>単位
				</td>	
				<td class="cell_header cell_center" colspan="2" width="30%">
					生産数入力
				</td>	
			</tr>
			<tr>
				<td class="cell_header cell_center">
					レシピ登録単位
				</td>	
				<td class="cell_header cell_center">
					在庫単位
				</td>
			</tr>

			<!-- データ部 -->
			<%
			For xIdx = 0 To ubound(apstrHanseihinList,2)
				'＜データヘッダ表示＞
				Select Case xintSort
				Case P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI	
				'-- 大分類ヘッダ表示
					If xIdx = 0 Or xLastTime_DaiB_Cd <> CLng(apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx)) Then
					%>
						<tr>
							<td class="cell_field_header cell_left" colspan="6">
								<%= xSpace3 %>大分類 <%= apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx) %>：<%= apstrHanseihinList(P_CON_COL_DAIBUNRUI_NM,xIdx) %>
							</td>	
						</tr>
						<%
						xLastTime_DaiB_Cd = CLng(apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx)) 
					End If
					
				Case P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI
				'-- 大分類、中分類ヘッダ表示
					If xIdx = 0 Or xLastTime_DaiB_Cd <> CLng(apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx)) Or xLastTime_ChuB_Cd <> CLng(apstrHanseihinList(P_CON_COL_CHUBUNRUI_CD,xIdx)) Then
					%>
						<tr>
							<td class="cell_field_header cell_left" colspan="6">
								<%= xSpace3 %>大分類 <%= apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx) %>：<%= apstrHanseihinList(P_CON_COL_DAIBUNRUI_NM,xIdx) %>
								<%= xSpace10 %>中分類 <%= apstrHanseihinList(P_CON_COL_CHUBUNRUI_CD,xIdx) %>：<%= apstrHanseihinList(P_CON_COL_CHUBUNRUI_NM,xIdx) %>
							</td>	
						</tr>
						<%
						xLastTime_DaiB_Cd = CLng(apstrHanseihinList(P_CON_COL_DAIBUNRUI_CD,xIdx))
						xLastTime_ChuB_Cd = CLng(apstrHanseihinList(P_CON_COL_CHUBUNRUI_CD,xIdx))
					End If
				
				End Select
				
				'＜データ表示＞
				xBGColor = "cell_field"			'-- 茶色
					
				if xIdx mod 2 = 0 then
					'-- 偶数行は背景色を変更
					xBGColor = "cell_field_odd" '-- 白
				end if
				%>
				<tr>
					<!-- 企業食材CD -->
					<td class="<%=xBGColor%> cell_left">
						<%= apstrHanseihinList(P_CON_COL_SHOKUZAI_CD,xIdx)%>
					</td>
					<input type="hidden" id="lblSyokuzaiCd_<%= xIdx %>" value="<%= apstrHanseihinList(P_CON_COL_SHOKUZAI_CD,xIdx)%>" >
					<!-- 企業食材名称 -->
					<td class="<%=xBGColor%> cell_left">
						<span class="lblLink" title="レシピ情報表示"
							onclick="afRecipeInfoLayer(1,'<%= apstrHanseihinList(P_CON_COL_SHOKUZAI_CD,xIdx)%>',1,<%= apstrHanseihinList(P_CON_COL_RECIPE_VIEW_KBN,xIdx)%>)">
							<%= apstrHanseihinList(P_CON_COL_SHOKUZAI_NM,xIdx)%>
						</span>
					</td>
					<!-- レシピ登録量 -->
					<td class="<%=xBGColor%> cell_right">
						<%= apstrHanseihinList(P_CON_COL_RECIPE_BASE,xIdx)%>
					</td>
					<input type="hidden" id="hidRecipBase_<%= xIdx %>" value="<%= apstrHanseihinList(P_CON_COL_RECIPE_BASE,xIdx) %>" >
					<!-- 在庫単位 -->
					<td class="<%=xBGColor%> cell_center">
						<%= apstrHanseihinList(P_CON_COL_ZAIKO_TANI,xIdx)%>
					</td>
					
					<%
					xdecRecip = apstrHanseihinList(P_CON_COL_INPUT_RECIPETANI,xIdx)
					xdecZaiko = apstrHanseihinList(P_CON_COL_INPUT_ZAIKOTANI,xIdx)
					
					'-- 表示変換（空白、カンマ編集）
					If xdecRecip = 0 Then
						xdecRecip = ""
					Else
					    If (xdecRecip - Fix(xdecRecip)) = 0 Then
						    xdecRecip = cfFormatCommaNumber(Fix(CCur(xdecRecip)), 0)
					    Else
						    xdecRecip = cfFormatCommaNumber(Fix(CCur(xdecRecip)), 0) & "." & Mid((xdecRecip - Fix(xdecRecip)), 3)
						End If
					End If
					If xdecZaiko = 0 Then
						xdecZaiko = ""
					Else
					    If (xdecZaiko - Fix(xdecZaiko)) = 0 Then
						    xdecZaiko = cfFormatCommaNumber(Fix(CCur(xdecZaiko)), 0)
						Else
						    xdecZaiko = cfFormatCommaNumber(Fix(CCur(xdecZaiko)), 0) & "." & Mid((xdecZaiko - Fix(xdecZaiko)), 3)
						End If
					End If
					
					'-- 入力方法による表示の制御
					Select Case xintInputType
					Case P_CON_MEISAI_INPUTTYPE_RECIPE		'-- レシピ登録単位（在庫単位ラベル表示）
					%>
						<!-- レシピ登録単位（生産数入力） -->
						<td class="<%=xBGColor%> cell_right">
							<input type="text" id="txtInput_Recip_<%= xIdx %>" class="txtSeisansu_Input" maxlength="10"
								onblur="afSeisansuChange('txtInput_Recip_<%= xIdx %>','txtInput_Zaiko_<%= xIdx %>','hidInput_Recip_<%= xIdx %>',<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>,<%= xIdx %>)"
								onkeyup="if(window.event.keyCode==13){afChgTab(<%= xIdx %>,'Recipe');}"
								value="<%= xdecRecip %>" >
						</td>
						<!-- 在庫単位（生産数入力） -->
						<td class="<%=xBGColor%> cell_right">
							<span class="txtInput_Zaiko_<%= xIdx %>"><%= xdecZaiko %></sapn>
						</td>
						<input type="hidden" id="txtInput_Zaiko_<%= xIdx %>" value="<%= xdecZaiko %>" >
						
					<%
					Case P_CON_MEISAI_INPUTTYPE_ZAIKO		'-- 在庫単位（レシピ登録単位ラベル表示）
					%>
						<!-- レシピ登録単位（生産数入力） -->
 						<td class="<%=xBGColor%> cell_right">
							<span class="txtInput_Recip_<%= xIdx %>"><%= xdecRecip %></sapn>
						</td>
						<input type="hidden" id="txtInput_Recip_<%= xIdx %>" value="<%= xdecRecip %>" >
						<!-- 在庫単位（生産数入力） -->
						<td class="<%=xBGColor%> cell_right">
							<input type="text" id="txtInput_Zaiko_<%= xIdx %>" class="txtSeisansu_Input" maxlength="10"
								onblur="afSeisansuChange('txtInput_Zaiko_<%= xIdx %>','txtInput_Recip_<%= xIdx %>','hidInput_Zaiko_<%= xIdx %>',<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>,<%= xIdx %>)"
								onkeyup="if(window.event.keyCode==13){afChgTab(<%= xIdx %>,'Zaiko');}"
								value="<%= xdecZaiko %>" >
						</td>
					<%
					Case P_CON_MEISAI_INPUTTYPE_ALL		'-- レシピ登録単位＋在庫単位
					%>
						<!-- レシピ登録単位（生産数入力） -->
						<td class="<%=xBGColor%> cell_right">
							<input type="text" id="txtInput_Recip_<%= xIdx %>" class="txtSeisansu_Input" maxlength="10"
								onblur="afSeisansuChange('txtInput_Recip_<%= xIdx %>','txtInput_Zaiko_<%= xIdx %>','hidInput_Recip_<%= xIdx %>',<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>,<%= xIdx %>)"
								onkeyup="if(window.event.keyCode==13){afChgTab(<%= xIdx %>,'Recipe');}"
								value="<%= xdecRecip %>" >
						</td>
						<!-- 在庫単位（生産数入力） -->
						<td class="<%=xBGColor%> cell_right">
							<input type="text" id="txtInput_Zaiko_<%= xIdx %>" class="txtSeisansu_Input" maxlength="10"
								onblur="afSeisansuChange('txtInput_Zaiko_<%= xIdx %>','txtInput_Recip_<%= xIdx %>','hidInput_Zaiko_<%= xIdx %>',<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>,<%= xIdx %>)"
								onkeyup="if(window.event.keyCode==13){afChgTab(<%= xIdx %>,'Zaiko');}"
								value="<%= xdecZaiko %>" >
						</td>
					<%
					End Select
					
					' ワークテーブル更新用に値を保持
					'	- 表示明細件数ループ用
					%>
					<input type="hidden" id="hidRowCnt_<%= xIdx %>"		 value="<%= xIdx %>" class="hidRowCnt" >
					<input type="hidden" id="hidInput_Recip_<%= xIdx %>" value="<%= apstrHanseihinList(P_CON_COL_INPUT_RECIPETANI,xIdx) %>" >
					<input type="hidden" id="hidInput_Zaiko_<%= xIdx %>" value="<%= apstrHanseihinList(P_CON_COL_INPUT_ZAIKOTANI,xIdx) %>" >
					
				</tr>
			<%Next%>

		</table>		
				
        <%'更新処理用hidden項目 %>
        <input type="hidden" id="hidKessanDay"              value="<%= apintKessanDay %>" />
        <input type="hidden" id="hidGatsudoFlg"             value="<%= apintGatsudoFlg %>" />
        <input type="hidden" id="hidZaikoShimeYM"           value="<%= apstrZaikoShimeYM %>" />
        <input type="hidden" id="hidMZaikoCtrlFlg"          value="<%= apintMZaikoCtrlFlg %>" />
        <input type="hidden" id="hidNextZaikoShimeDay"      value="<%= apstrNextZaikoShimeDay %>" />
<!--    <input type="hidden" id="hidTenpoCd"                value="<%= aplngTenpoCd %>">
        <input type="hidden" id="hidBumonCd"                value="<%= xintBumon %>">
        <input type="hidden" id="hidProductionDate"         value="<%= xstrProductionDate %>" />
-->     <input type="hidden" id="hidTenpoID"                value="<%= xintTenpoID %>">
        <input type="hidden" id="hidInputType"              value="<%= xintInputType %>" />
        <input type="hidden" id="hidSort"                   value="<%= xintSort %>" />
        <input type="hidden" id="hidZeihyojiKbn"            value="<%= xintZeihyojiKbn %>" />
        <input type="hidden" id="hidZaikoShimeJyokyoYM"     value="<%= apstrZaikoShimeJyokyoYM %>" />
        <input type="hidden" id="hidZaikoShimeJyokyoStatus" value="<%= apstrZaikoShimeJyokyoStatus %>" />

	</div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
		
	'--- 現在ページ
	xPage = clng(aplngDispPage)
	'--- 総ページ数
	xPageMax = (clng(apintHanseihinAllCnt) + clng(aplngMeisaiDispCnt) - 1) \ clng(aplngMeisaiDispCnt)
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>
	<div id="divPageButtons">

		<table style="width:100%;">
		<tr>
			<td class="cell_center">
				<table>
				<tr>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="10%" nowrap>
						<select id="selPage" class="selNum3" onchange="afPageMove(this);">
						<%
						For xIdx = 1 To xPageMax
						%>	
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%
						Next
						%>
						</select>
						/ <%=xPageMax%>ページ&nbsp;&nbsp;（<%=apintHanseihinAllCnt%>件）
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td class="cell_center" width="30%">
				表示件数
				<select id="selMeisaiDispCnt" class="selNum3" onchange="afPageMove(this);">
				<%
				For xIdx = 0 To UBound(aparrDisplayCount)	'asChange_DisplayCount()
				%>
					<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(aplngMeisaiDispCnt, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
				<%
				Next
				%>
				</select>
				件
			</td>
		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
		<input type="hidden" id="hidPageMax"			value="<%= xPageMax %>">
		<input type="hidden" id="hidHanseihinAllCnt"	value="<%= apintHanseihinAllCnt %>">

	</div>
<%
End Sub
%>
