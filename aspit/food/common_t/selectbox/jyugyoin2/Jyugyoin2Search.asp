<!-- Jyugyoin2Search.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: Jyugyoin2Search.asp
'*	機能概要		: 従業員検索レイヤー共通処理
'*	備考			: 
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'*					: Rev 12.8.8  従業員検索画面のHTMLを作成(フレーム無し)を追加 by 佐藤
'*                  : Rev 14.10.9  No.14_003 勤怠シフト改修 文言変更 by 内田
'************************************************************************

Sub csCreateJyugyoin2SearchHtml()
'************************************************************************
'*	関数名			: Sub csCreateJyugyoin2SearchHtml()
'*	機能概要		: 従業員検索画面のHTMLを作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'*                  : Rev 14.10.9  No.14_003 勤怠シフト改修 文言変更 by 内田
'************************************************************************
Dim xTitle
Dim xintDefaultCodeType
Dim xintDefaultNameType
Dim xintDefaultDispType
Dim xstrYearFrom
Dim xstrYearTo
Dim xstrYear
Dim xstrMonth
Dim xstrDay
	xTitle = "従業員検索"
	xintDefaultCodeType = 1
	xintDefaultNameType = 1
	xintDefaultDispType = 1
	xstrYearFrom = Year(Now) - 2
	xstrYearTo = Year(Now) + 1
	xstrYear = CStr(Year(Now))
	xstrMonth = Right("0" & CStr(Month(Now)), 2)
	xstrDay = Right("0" & CStr(Day(Now)), 2)
%>
<div id="idJyugyoin2SearchArea" class="PopupWrapper common_search_background" style="width:585px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;" alt="閉じる">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmJyugyoinListSearch" class="clearfix">
			<table class="Jyugyoin2SearchArea_SearchTable left" style="width:100%;">
			<tr id="idJyugyoin2Search_Return" class="nodisp">
				<td colspan="2" class="cell_header clearfix" style="height:30px">
					<div style="float:left; margin-top: 5px;">検　索　条　件</div>
					<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button img_right"
					 onclick="cfOnclick_JyugyoinReturn();" />
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td colspan="2" class="cell_header clearfix" style="height:30px">
					<div style="float:left;">検　索　条　件</div>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td width="80px" class="cell_header">
					表示件数
				</td>
				<td width="*" class="cell_field">
					<select size="1" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr class="<% = cfIIf((CStr(Session("wk_ComType")) = CON_TENPO), "nodisp", "conditionJyugyoin2Search") %>">
				<td class="cell_header">
					店舗名
				</td>
				<td class="cell_field">
					<select name="selTenpo" id="idSearch_Jyugyoin2_selTenpo" class="sel_100per" onchange="cfOnChangeTenpoJyugyoin2Search()">
					</select>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					部署名
				</td>
				<td class="cell_field">
					<select name="selBusho" id="idSearch_Jyugyoin2_selBusho" class="sel_100per">
					</select>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					従業員CD
				</td>
				<td class="cell_field">
					<input type="text" name="txtCodeFrom" maxlength="8" class="txtNum8" value="">
					～
					<input type="text" name="txtCodeTo" maxlength="8" class="txtNum8" value="">
					<label for="idJyugyoin2Search_rdoCodeType_1">
						<input type="radio" name="rdoCodeType" id="idJyugyoin2Search_rdoCodeType_1" value="1" onclick="cfOnChangeCodeTypeJyugyoin2Search()"
						 <% = cfCompareToChecked(xintDefaultCodeType, 1) %> />値指定
					</label>
					<label for="idJyugyoin2Search_rdoCodeType_2">
						<input type="radio" name="rdoCodeType" id="idJyugyoin2Search_rdoCodeType_2" value="2" onclick="cfOnChangeCodeTypeJyugyoin2Search()"
						 <% = cfCompareToChecked(xintDefaultCodeType, 2) %> />範囲指定
					</label>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					氏名
				</td>
				<td class="cell_field">
					<input type="text" name="txtName" maxlength="20" style="width:150px;">
					<label for="idJyugyoin2Search_rdoNameType_1">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_1" value="1"
						 <% = cfCompareToChecked(xintDefaultNameType, 1) %> />部分一致
					</label>
					<label for="idJyugyoin2Search_rdoNameType_2">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_2" value="2"
						 <% = cfCompareToChecked(xintDefaultNameType, 2) %> />完全一致
					</label>
					<label for="idJyugyoin2Search_rdoNameType_3">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_3" value="3"
						 <% = cfCompareToChecked(xintDefaultNameType, 3) %> />前方一致
					</label>
					<label for="idJyugyoin2Search_rdoNameType_4">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_4" value="4"
						 <% = cfCompareToChecked(xintDefaultNameType, 4) %> />後方一致
					</label>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					基準日
				</td>
				<td class="cell_field">
					<% If Trim(CStr(Session("ComType"))) = "1" Then %>
					<input type="text" name="selYear" id="idJyugyoin2Search_selYear" class="txtNum4" maxlength="4" value="<% = xstrYear %>"
					 onchange="cfSetWeekdayNameJyugyoin2Search()" />年
					<% Else %>
					<select name="selYear" id="idJyugyoin2Search_selYear" class="selNum4" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(xstrYearFrom, xstrYearTo, 4, xstrYear, NULL) %>
					</select>
					年
					<% End If %>
					<select name="selMonth" id="idJyugyoin2Search_selMonth" class="selNum2" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(1, 12, 2, xstrMonth, NULL) %>
					</select>
					月
					<select name="selDay" id="idJyugyoin2Search_selDay" class="selNum2" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(1, 31, 2, xstrDay, NULL) %>
					</select>
					日<span id="idJyugyoin2Search_WeekDay"></span>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					表示対象
				</td>
				<td class="cell_field">
					<span id="idDispTypeArea">
					<label for="idJyugyoin2Search_DispType_1">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_1" value="1"
						 <% = cfCompareToChecked(xintDefaultDispType, 1) %> />所属のみ
					</label>
					<label for="idJyugyoin2Search_DispType_2">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_2" value="2"
						 <% = cfCompareToChecked(xintDefaultDispType, 2) %> />応援のみ
					</label>
					<label for="idJyugyoin2Search_DispType_3">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_3" value="3"
						 <% = cfCompareToChecked(xintDefaultDispType, 3) %> />全員
					</label>
					</span>
				</td>
			</tr>
			</table>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idJyugyoin2SearchArea_MeisaiWrapper" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idJyugyoin2SearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" class="img_button btnJyugyoin2Search" onclick="cfOnclick_JyugyoinReset();" alt="入力リセット">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" class="img_button btnJyugyoin2Search" onclick="cfOnclick_Jyugyoin2Search();" alt="検索">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
<%
Sub csCreateJyugyoin2SearchHtml_NoFrame()
'************************************************************************
'*  関数名		: Sub csCreateJyugyoin2SearchHtml_NoFrame()
'*  機能概要	: 従業員検索画面のHTMLを作成(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.8.2 新規作成 By 佐藤
'************************************************************************
Dim xTitle
Dim xintDefaultCodeType
Dim xintDefaultNameType
Dim xintDefaultDispType
Dim xstrYearFrom
Dim xstrYearTo
Dim xstrYear
Dim xstrMonth
Dim xstrDay
	xTitle = "従業員検索"
	xintDefaultCodeType = 1
	xintDefaultNameType = 1
	xintDefaultDispType = 1
	xstrYearFrom = Year(Now) - 2
	xstrYearTo = Year(Now) + 1
	xstrYear = CStr(Year(Now))
	xstrMonth = Right("0" & CStr(Month(Now)), 2)
	xstrDay = Right("0" & CStr(Day(Now)), 2)

%>
<div id="idJyugyoin2SearchArea" class="PopupWrapper common_search_background">
	
	<%'タイトル部%>
	<div class="common_search_div_title" style="width:94%; margin-left:3%; margin-right:3%;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;" alt="閉じる">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%;">
		<form name="frmJyugyoinListSearch" class="clearfix">
			<table class="Jyugyoin2SearchArea_SearchTable left" style="width:100%;">
			<tr id="idJyugyoin2Search_Return" class="nodisp">
				<td colspan="2" class="cell_header clearfix" style="height:30px">
					<div style="float:left; margin-top: 5px;">検　索　条　件</div>
					<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button img_right"
					 onclick="cfOnclick_JyugyoinReturn();" />
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td colspan="2" class="cell_header clearfix" style="height:30px">
					<div style="float:left;">検　索　条　件</div>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td width="60px" class="cell_header">
					表示件数
				</td>
				<td width="*" class="cell_field">
					<select size="1" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr class="<% = cfIIf((CStr(Session("wk_ComType")) = CON_TENPO), "nodisp", "conditionJyugyoin2Search") %>">
				<td class="cell_header">
					店舗名
				</td>
				<td class="cell_field">
					<select name="selTenpo" id="idSearch_Jyugyoin2_selTenpo" style="width:160px;" onchange="cfOnChangeTenpoJyugyoin2Search()">
					</select>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					部署名
				</td>
				<td class="cell_field">
					<select name="selBusho" id="idSearch_Jyugyoin2_selBusho" style="width:160px;">
					</select>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header" rowspan="2">
					従業員CD
				</td>
				<td class="cell_field">
					<input type="text" name="txtCodeFrom" maxlength="8" class="txtNum8" value="">
					～
					<input type="text" name="txtCodeTo" maxlength="8" class="txtNum8" value="">
				</td>
			</tr>			
			<tr class="conditionJyugyoin2Search">
				<td class="cell_field">
					<label for="idJyugyoin2Search_rdoCodeType_1">
						<input type="radio" name="rdoCodeType" id="idJyugyoin2Search_rdoCodeType_1" value="1" onclick="cfOnChangeCodeTypeJyugyoin2Search()"
						 <% = cfCompareToChecked(xintDefaultCodeType, 1) %> />値指定
					</label>
					<label for="idJyugyoin2Search_rdoCodeType_2">
						<input type="radio" name="rdoCodeType" id="idJyugyoin2Search_rdoCodeType_2" value="2" onclick="cfOnChangeCodeTypeJyugyoin2Search()"
						 <% = cfCompareToChecked(xintDefaultCodeType, 2) %> />範囲指定
					</label>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header" rowspan="2">
					氏名
				</td>
				<td class="cell_field">
					<input type="text" name="txtName" maxlength="20" style="width:100px;">
				</td>
			</tr>			
			<tr class="conditionJyugyoin2Search">
				<td class="cell_field">
					<label for="idJyugyoin2Search_rdoNameType_1">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_1" value="1"
						 <% = cfCompareToChecked(xintDefaultNameType, 1) %> />曖昧
					</label>
					<label for="idJyugyoin2Search_rdoNameType_2">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_2" value="2"
						 <% = cfCompareToChecked(xintDefaultNameType, 2) %> />完全一致
					</label>
					<label for="idJyugyoin2Search_rdoNameType_3">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_3" value="3"
						 <% = cfCompareToChecked(xintDefaultNameType, 3) %> />前方一致
					</label>
					<label for="idJyugyoin2Search_rdoNameType_4">
						<input type="radio" name="rdoNameType" id="idJyugyoin2Search_rdoNameType_4" value="4"
						 <% = cfCompareToChecked(xintDefaultNameType, 4) %> />後方一致
					</label>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					基準日
				</td>
				<td class="cell_field">
					<% If Trim(CStr(Session("ComType"))) = "1" Then %>
					<input type="text" name="selYear" id="idJyugyoin2Search_selYear" class="txtNum4" maxlength="4" value="<% = xstrYear %>"
					 onchange="cfSetWeekdayNameJyugyoin2Search()" />年
					<% Else %>
					<select name="selYear" id="idJyugyoin2Search_selYear" class="selNum4" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(xstrYearFrom, xstrYearTo, 4, xstrYear, NULL) %>
					</select>
					年
					<% End If %>
					<select name="selMonth" id="idJyugyoin2Search_selMonth" class="selNum2" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(1, 12, 2, xstrMonth, NULL) %>
					</select>
					月
					<select name="selDay" id="idJyugyoin2Search_selDay" class="selNum2" onchange="cfSetWeekdayNameJyugyoin2Search()">
						<% Call csMakeNumberList(1, 31, 2, xstrDay, NULL) %>
					</select>
					日<span id="idJyugyoin2Search_WeekDay"></span>
				</td>
			</tr>
			<tr class="conditionJyugyoin2Search">
				<td class="cell_header">
					表示対象
				</td>
				<td class="cell_field">
					<span id="idDispTypeArea">
					<label for="idJyugyoin2Search_DispType_1">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_1" value="1"
						 <% = cfCompareToChecked(xintDefaultDispType, 1) %> />所属のみ
					</label>
					<label for="idJyugyoin2Search_DispType_2">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_2" value="2"
						 <% = cfCompareToChecked(xintDefaultDispType, 2) %> />応援のみ
					</label>
					<label for="idJyugyoin2Search_DispType_3">
						<input type="radio" name="rdoDispType" id="idJyugyoin2Search_DispType_3" value="3"
						 <% = cfCompareToChecked(xintDefaultDispType, 3) %> />全員
					</label>
					</span>
				</td>
			</tr>
			</table>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idJyugyoin2SearchArea_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idJyugyoin2SearchArea_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" class="img_button btnJyugyoin2Search" onclick="cfOnclick_JyugyoinReset();" alt="入力リセット">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" class="img_button btnJyugyoin2Search" onclick="cfOnclick_Jyugyoin2Search();" alt="検索">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>