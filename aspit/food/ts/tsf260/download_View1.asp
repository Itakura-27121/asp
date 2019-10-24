<!-- download_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_View1.asp
'*	機能概要		: 入荷予定・実績ダウンロード：ダウンロード画面HTML出力asp(ダウンロード条件画面)
'*	備考			: 
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************

Sub asCreateDownloadHtml_Jyoken()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml_Jyoken
'*	機能概要		: ダウンロード条件画面のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13   複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************
Dim xIdx
	If apblnIsError Then
		Call asMake_MessageHtml_Height(apstrMessage, "50px")
		Exit Sub
	End If
%>
<form name="frmJyoken" id="idFrmKensaku" action="default.asp" method="post" target="_self">
	
	<div style="width:660px; margin-left:10px; ">
		<table class="tbl_radius tbl_border" width="660px">
		<colgroup>
			<col width="120px" />
			<col />
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center" colspan="2">
				DLファイル指定
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				DLパターン
			</td>
			<td class="cell_field">
				<select id="selDLPattern" name="selDLPattern" class="sel_100per">
					<% Call csMakeTblList(apDLPatternListTbl, apDLPatternListCnt, 0, 1, apstrDLPattern) %>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				DLファイル名
			</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" style="width:250px;" maxlength="30" value="<% = apstrDLFileName %>" />
				<span id="lblDLFileNameDefault"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				圧縮形式
			</td>
			<td class="cell_field">
				<label for="rdoArchiveType_1">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_1" value="1" <% = cfCompareToChecked(apintArchiveType, 1) %>>CAB形式
				</label>
				<%
				'Zip圧縮にはAPサーバーにvjlib.dllのインストールが必要な為、とりあえず選択不可
				'バッチ側はZip圧縮処理に対応
				If apblnDebugMode Then
				%>
				<label for="rdoArchiveType_2">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_2" value="2" <% = cfCompareToChecked(apintArchiveType, 2) %>>ZIP形式
				</label>
				<%
				End If
				%>
				<label for="rdoArchiveType_3">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_3" value="3" <% = cfCompareToChecked(apintArchiveType, 3) %>>非圧縮
				</label>
			</td>
		</tr>
		</table>
		
		<table class="tbl_radius tbl_border" width="660px" style="margin-top: 10px;">
		<colgroup>
			<col width="120px" />
			<col width="220px" />
			<col width="55px" />
			<col />
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center" colspan="4">
				DLデータ抽出条件
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				対象日付
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoDateType_1">
					<input type="radio" name="rdoDateType" id="rdoDateType_1" value="1" <% = cfCompareToChecked(apintDateType, 1) %>>発注日
				</label>
				<label for="rdoDateType_2">
					<input type="radio" name="rdoDateType" id="rdoDateType_2" value="2" <% = cfCompareToChecked(apintDateType, 2) %>>仕入日
				</label>
				<label for="rdoDateType_3">
					<input type="radio" name="rdoDateType" id="rdoDateType_3" value="3" <% = cfCompareToChecked(apintDateType, 3) %>>精算仕入日
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="2">
				対象期間
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoKikanType_1">
					<input type="radio" name="rdoKikanType" id="rdoKikanType_1" value="1" <% = cfCompareToChecked(apintKikanType, 1) %>>単日指定
				</label>
				<label for="rdoKikanType_2">
					<input type="radio" name="rdoKikanType" id="rdoKikanType_2" value="2" <% = cfCompareToChecked(apintKikanType, 2) %>>範囲指定
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<div id="idKikanArea_F" class="left">
					<% If apstrComType = CON_ASPIT Then %>
					<input type="text" id="selKikanF_Y" name="selKikanF_Y" class="txtNum4" maxlength="4" value="<% = apstrKikanF_Y %>">年
					<% Else %>
					<select id="selKikanF_Y" name="selKikanF_Y">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrKikanF_Y, NULL) %>
					</select>年
					<% End If %>
					<select id="selKikanF_M" name="selKikanF_M">
						<% Call csMakeNumberList(1, 12, 2, apstrKikanF_M, NULL) %>
					</select>月
					<select id="selKikanF_D" name="selKikanF_D">
						<% Call csMakeNumberList(1, 31, 2, apstrKikanF_D, NULL) %>
					</select>日
					<span id="idKikanF_WeekdayName"></span>&nbsp;
					<img id="idKikanF_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" style="margin-top:3px;" alt="カレンダーを表示します"
					 onclick="csSetCalender('selKikanF_Y', 'selKikanF_M', 'selKikanF_D', '対象期間(開始)', '', afGetWeekdayName_F, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 180, 60);">
				</div>
				<div id="idKikanArea_T" class="left">
					　～　
					<% If apstrComType = CON_ASPIT Then %>
					<input type="text" id="selKikanT_Y" name="selKikanT_Y" class="txtNum4" maxlength="4" value="<% = apstrKikanT_Y %>">年
					<% Else %>
					<select id="selKikanT_Y" name="selKikanT_Y">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrKikanT_Y, NULL) %>
					</select>年
					<% End If %>
					<select id="selKikanT_M" name="selKikanT_M">
						<% Call csMakeNumberList(1, 12, 2, apstrKikanT_M, NULL) %>
					</select>月
					<select id="selKikanT_D" name="selKikanT_D">
						<% Call csMakeNumberList(1, 31, 2, apstrKikanT_D, NULL) %>
					</select>日
					<span id="idKikanT_WeekdayName"></span>&nbsp;
					<img id="idKikanT_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" style="margin-top:3px;" alt="カレンダーを表示します"
					 onclick="csSetCalender('selKikanT_Y', 'selKikanT_M', 'selKikanT_D', '対象期間(終了)', '', afGetWeekdayName_T, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 180, 330);">
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				検品
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoKenpin_1">
					<input type="radio" name="rdoKenpin" id="rdoKenpin_1" value="1" <% = cfCompareToChecked(apintKenpin, 1) %>>済
				</label>
				<label for="rdoKenpin_0">
					<input type="radio" name="rdoKenpin" id="rdoKenpin_0" value="0" <% = cfCompareToChecked(apintKenpin, 0) %>>未
				</label>
				<label for="rdoKenpin_9">
					<input type="radio" name="rdoKenpin" id="rdoKenpin_9" value="9" <% = cfCompareToChecked(apintKenpin, 9) %>>全て
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				出荷確定
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoShukkaKakutei_1">
					<input type="radio" name="rdoShukkaKakutei" id="rdoShukkaKakutei_1" value="1" <% = cfCompareToChecked(apintShukkaKakutei, 1) %>>済
				</label>
				<label for="rdoShukkaKakutei_0">
					<input type="radio" name="rdoShukkaKakutei" id="rdoShukkaKakutei_0" value="0" <% = cfCompareToChecked(apintShukkaKakutei, 0) %>>未
				</label>
				<label for="rdoShukkaKakutei_9">
					<input type="radio" name="rdoShukkaKakutei" id="rdoShukkaKakutei_9" value="9" <% = cfCompareToChecked(apintShukkaKakutei, 9) %>>全て
				</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				伝票
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoDenpyo_9">
					<input type="radio" name="rdoDenpyo" id="rdoDenpyo_9" value="9" <% = cfCompareToChecked(apintDenpyo, 9) %>>全伝票
				</label>
				<label for="rdoDenpyo_1">
					<input type="radio" name="rdoDenpyo" id="rdoDenpyo_1" value="1" <% = cfCompareToChecked(apintDenpyo, 1) %>>発注入力分
				</label>
				<label for="rdoDenpyo_2">
					<input type="radio" name="rdoDenpyo" id="rdoDenpyo_2" value="2" <% = cfCompareToChecked(apintDenpyo, 2) %>>新規伝票
				</label>
				<label for="rdoDenpyo_3">
					<input type="radio" name="rdoDenpyo" id="rdoDenpyo_3" value="3" <% = cfCompareToChecked(apintDenpyo, 3) %>>追加伝票
				</label>
				<label for="rdoDenpyo_4">
					<input type="radio" name="rdoDenpyo" id="rdoDenpyo_4" value="4" <% = cfCompareToChecked(apintDenpyo, 4) %>>返品伝票
				</label>
			</td>
		</tr>
		<% If apintFcMode = 2 Then %>
		<tr>
			<td class="cell_header">
				企業 (E)
			</td>
			<td class="cell_field" colspan="3">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
				<%'企業セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Kigyo_InitValue" value="<% = apstrKigyo %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" value="1">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header">
				地区
			</td>
			<td class="cell_field">
				<% If apblnIsTenpo Then %>
				<input type="hidden" name="selChiku" value="0">
				<% = apstrDispChiku %>
				<% Else %>
				<select id="idChikuSelector" name="selChiku" class="sel_100per" size="5" multiple></select>
				<input type="hidden" id="idSelect_Chiku_InitValue"    value="<% = apstrChiku %>">
				<input type="hidden" id="idSelect_Chiku_FlagNoSelect" value="1">
				<% End If %>
			</td>
			<td class="cell_header">
				業態
			</td>
			<td class="cell_field">
				<% If apblnIsTenpo Then %>
				<input type="hidden" name="selGyotai" value="0">
				<% = apstrDispGyotai %>
				<% Else %>
				<select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="5" multiple></select>
				<input type="hidden" id="idSelect_Gyotai_InitValue"    value="<% = apstrGyotai %>">
				<input type="hidden" id="idSelect_Gyotai_FlagNoSelect" value="1">
				<% End If %>
			</td>
		</tr>
		<tr>
			<% If apblnIsTenpo Then %>
			<td class="cell_header" nowrap>
				店舗
			</td>
			<td class="cell_field" nowrap>
				<input type="hidden" name="selTenpo" value="0">
				<% = apstrDispTenpo %>
			</td>
			<% Else %>
			<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
				店舗
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
		<%If apblnBumonDispFlg = True then %>
			<td class="cell_field" nowrap>
		<%Else %>
			<td class="cell_field" colspan="3" nowrap>
		<%End If %>
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    value="<% = apstrTenpo %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" value="1">
			</td>
			<% End If %>
		<%If apblnBumonDispFlg = True then %>
			<td class="cell_header">
				部門 
			</td>
			<td class="cell_field">
				<select id="idBumonSelector" name="selBumon" class="sel_100per" size="5" multiple></select>
				<input type="hidden" id="idSelect_Bumon_InitValue"    value="<% = apstrBumon %>">
				<input type="hidden" id="idSelect_Bumon_FlagNoSelect" value="1">
			</td>
		<%End If %>
		</tr>
		<tr>
			<td class="cell_header_search ShiiresakiSearchAreaOpener">
				仕入先
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per" size="5" multiple>
				<option value="" selected>選択なし</option>
				</select>
				<input type="hidden" id="idSelect_Shiiresaki_InitValue"    value="<% = apstrShiiresaki %>">
				<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" value="1">
			</td>
			<td class="cell_header">
				科目
			</td>
			<td class="cell_field">
				<select id="idKamokuSelector" name="selKamoku" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idSelect_Kamoku_InitValue"    value="<% = apstrKamoku %>">
				<input type="hidden" id="idSelect_Kamoku_FlagNoSelect" value="1">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				食材分類【中分類】
			</td>
			<td class="cell_field" colspan="3">
				<select id="idDaiChuBunruiSelector" name="selDaiChuBunrui" class="sel_100per" size="5" multiple>
				<option value="" selected>選択なし</option>
				</select>
				<input type="hidden" id="idSelect_DaiChuBunrui_InitValue"    value="<% = apstrDaiChuBunrui %>">
				<input type="hidden" id="idSelect_DaiChuBunrui_FlagNoSelect" value="1">
			</td>
		</tr>
		<%If apblnHaisouPatternDispFlg = True then %>
		<tr>
			<td class="cell_header">
				配送パターン名
			</td>
			<td class="cell_field" colspan="3">
				<select id="idShiiresakiHaisouPatternSelector" name="selShiiresakiHaisouPattern" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"     value="<% = apstrHaisouPattern %>">
			    <input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"  value="<% = 2 %>">
			    <input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN %>">
			    <input type="hidden" id="idShiiresakiHaisouPatternSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
			    <input type="hidden" id="idShiiresakiHaisouPatternSelector_CouplingType"  value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>">
			    <input type="hidden" id="idShiiresakiHaisouPatternSelector_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
			</td>
		</tr>
		<%End If %>
		<tr>
			<td class="cell_header">
				食材コード
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" name="txtCodeFrom" class="txt_left" style="ime-mode: disabled; width: 100px;" maxlength="13" value="<% = apstrCodeFrom %>">
				～
				<input type="text" name="txtCodeTo" class="txt_left" style="ime-mode: disabled; width: 100px;" maxlength="13" value="<% = apstrCodeTo %>">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				食材名
			</td>
			<td class="cell_field" colspan="3">
				＊<input type="text" name="txtName" style="width:340px;" maxlength="50" value="<% = apstrName %>">＊
			</td>
		</tr>
		</table>
		
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button" style="margin-top:5px; float:right;" />
		
	</div>
	<%'hidden項目%>
	<input type="hidden" name="hidStep"  value="2">
	<% If apintFcMode <> 2 Then %>
	<input type="hidden" name="selKigyo" value="0">
	<% End If %>
	<input type="hidden" name="hidHaisouPatternDisp" value="<%=cfIIf(apblnHaisouPatternDispFlg, 1, 0) %>">
	<input type="hidden" name="hidBumonDisp" value="<%=cfIIf(apblnBumonDispFlg, 1, 0) %>">
	
	<%
	'パターンに対応するデフォルトファイル名
	If apDLPatternListCnt <> 0 Then
		For xIdx = 0 To UBound(apDLPatternListTbl, 2)
			Response.Write "<input type=""hidden"" id=""hidDLFileName_" & apDLPatternListTbl(0, xIdx) & """ name=""hidDLFileName_" & apDLPatternListTbl(0, xIdx) & """ value=""" & apDLPatternListTbl(2, xIdx) & """ />"
		Next
	End If
	%>
	<%'共通セレクトボックス用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="300">
	<%'仕入先検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Shiiresaki_LayerTop"  value="">
	<input type="hidden" id="idSearch_Shiiresaki_LayerLeft" value="300">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub
%>
