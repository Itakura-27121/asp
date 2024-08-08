<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 検索画面（初期表示）のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
Dim xIdx

'--- 初期表示日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日
Dim xTenpo
Dim xBumon
	xYear	= Year(apstrStartUpDateTime)
	xMonth	= Month(apstrStartUpDateTime)
    xDay	= Day(apstrStartUpDateTime)
	xTenpo = apintTenpoIndex
	xBumon = cfRequestToCLng("bumon", 0)
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divJyoken" class="divKensakuFrame" style="height:auto; width:1000px">
<form name="frmJyoken" id="idFrmJyoken" action="../tgf410/default.asp" method="POST" target="_self" onsubmit="return false">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<% If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener" width="15%" nowrap>
				店舗
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="150" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3" width="85%">
				<select id="idTenpoSelector" name="selTenpo" style="width:334px;">
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = xTenpo %>">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header" width="15%" nowrap>
				部門
			</td>
			<td class="cell_field" style="padding: 3px;" width="35%">
				<select id="idBumonSelector" name="selTenpo" class="sel_100per">
				</select>
				<input type="hidden" id="idBumonSelector_InitValue"			value="<% = xBumon %>">
				<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 1, 0) %>">
				<input type="hidden" id="idBumonSelector_NoSelectLabelType"	value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">
				<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1) %>">
				<input type="hidden" id="idBumonSelector_OneDataAutoSelected"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
				<input type="hidden" id="idBumonSelector_ValueType"			value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idBumonSelector_IdTenpoSelect" 	value="idTenpoSelector">
				<input type="hidden" id="idBumonSelector_BumonKitenDate" value="<% cwStr(apstrZaikoShimeNextYMD) %>">
			</td>
			<td class="cell_header" width="15%" nowrap>
				生産日
			</td>
			<td class="cell_field" width="35%">
				<span id="id_DateFrom" style>
					<% '--- 開始年 %>
					<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
						<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, Cstr(xYear), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
					年
					<% '--- 開始月 %>
					<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
						<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="">
					月
					<% '--- 開始日 %>
					<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
						<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="">
					日
					<% '--- 曜日、カレンダ %>
					<span id="idYoubiFrom"></span>&nbsp;
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
						onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','生産日','',afGetYoubiFrom,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear)%>',10,100);">
				</span>
			</td>
		</tr>
	</table>
	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">

		<tr>
			<td class="cell_header cell_center" nowrap colspan="4"  width="100%">
				半製品絞込条件
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="15%">
				食材コード
			</td>
			<td class="cell_field" colspan="3" width="85%">
				<div style="width:150px;" class="left">
					<textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
					<input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</div>
				<div style="vertical-align: top;" class="left">
					&nbsp;～&nbsp;
					<input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</div>
				
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
				<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoShokuzai_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="15%">
				食材名称
			</td>
			<td class="cell_field" width="35%">
				＊&nbsp;<input type="text" id="txtSyokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
			</td>
			<td class="cell_header" width="15%">
				発注分類
			</td>
			<td class="cell_field" width="35%">
				<select id="idHacchuBunruiSelector" name="selHacchuBunruiList" class="sel_100per"></select>
				<input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<%= 0 %>">
				<input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idHacchuBunruiSelector_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">
				<input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector">
			    <input type="hidden" id="idHacchuBunruiSelector_IdBumonSelect" value="idBumonSelector">				

			</td>
		</tr>
		<tr>
			<td class="cell_header">
				食材大分類
			</td>
			<td class="cell_field" style="padding: 3px;">
				<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="4" multiple></select>
				<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<%= 0 %>">
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<%= G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			</td>
			<td class="cell_header">
				食材中分類
			</td>
			<td class="cell_field" style="padding: 3px;">
				<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="4" multiple></select>
				<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<%= 0 %>">
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<%= G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				入力
			</td>
			<td class="cell_field" colspan="3">
				<input type="radio" value="<%= P_CON_MEISAI_DATA_ALL %>"	name="rdoInput" id="rdoInput_<%= P_CON_MEISAI_DATA_ALL %>" checked	><label for="rdoInput_<%= P_CON_MEISAI_DATA_ALL %>"		>全て</label>
				<input type="radio" value="<%= P_CON_MEISAI_DATA_INPUT %>"	name="rdoInput" id="rdoInput_<%= P_CON_MEISAI_DATA_INPUT %>" 		><label for="rdoInput_<%= P_CON_MEISAI_DATA_INPUT %>"	>有り</label>
				<input type="radio" value="<%= P_CON_MEISAI_DATA_NONE %>"	name="rdoInput" id="rdoInput_<%= P_CON_MEISAI_DATA_NONE %>" 		><label for="rdoInput_<%= P_CON_MEISAI_DATA_NONE %>"	>無し</label>
			</td>
		</tr>
	</table>
	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="cell_header cell_center" nowrap colspan="2" width="100%">
				表示条件
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="15%">
				表示件数
			</td>
			<td class="cell_field" width="*">
				<select id="idSelKensu" name="selKensu" class="selNum3">
				<%
				For xIdx = 5 To 25 Step 5 
				%>
					<option value="<%= xIdx %>" <%= cfCompareToSelected(xIdx, apintSelKensu) %>><%= xIdx %></option>
				<%
				Next
				%>
					<option value="50"	<%= cfCompareToSelected(50, apintSelKensu) %>>50</option>
					<option value="100"	<%= cfCompareToSelected(100, apintSelKensu) %>>100</option>
				</select>&nbsp;件
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				生産数量入力方法
			</td>
			<td class="cell_field" col="3">
				<input type="radio" name="rdoInputType" id="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>"
					value="<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_INPUTTYPE_RECIPE) %>>
					<label for="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>">レシピ登録単位</label>
				<input type="radio" name="rdoInputType" id="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>"
					value="<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_INPUTTYPE_ZAIKO) %>>
					<label for="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>">在庫単位</label>
				<input type="radio" name="rdoInputType" id="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_ALL %>"
					value="<%= P_CON_MEISAI_INPUTTYPE_ALL %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_INPUTTYPE_ALL) %>>
					<label for="rdoInputType_<%= P_CON_MEISAI_INPUTTYPE_ALL %>">レシピ登録単位＋在庫単位</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				表示順
			</td>
			<td class="cell_field" col="3">
				<input type="radio" name="rdoSort" id="rdoSort_<%= P_CON_MEISAI_SORT_SYOKUZAI %>"
					value="<%= P_CON_MEISAI_SORT_SYOKUZAI %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_SORT_SYOKUZAI) %>>
					<label for="rdoSort_<%= P_CON_MEISAI_SORT_SYOKUZAI %>">食材ＣＤ</label>
				<input type="radio" name="rdoSort" id="rdoSort_<%= P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI %>"
					value="<%= P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI) %>>
					<label for="rdoSort_<%= P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI %>">大分類ＣＤ、食材ＣＤ</label>
				<input type="radio" name="rdoSort" id="rdoSort_<%= P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI %>"
					value="<%= P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI) %>>
					<label for="rdoSort_<%= P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI %>">大分類ＣＤ、中分類ＣＤ、食材ＣＤ</label>
				<input type="radio" name="rdoSort" id="rdoSort_<%= P_CON_MEISAI_SORT_OB_ORDER %>"
					value="<%= P_CON_MEISAI_SORT_OB_ORDER %>" <% = cfCompareToChecked(apintInputType, P_CON_MEISAI_SORT_OB_ORDER) %>>
					<label for="rdoSort_<%= P_CON_MEISAI_SORT_OB_ORDER %>">ＯＢ優先順</label>
			</td>
		</tr>
        <tr>
            <td class="cell_header">
                税表示区分
                </td>
            <td class="cell_field" col="3">
                <input type="radio" name="rdoZeihyoji" id="rdoZeihyoji_<%= G_CON_TAX_HYOJI_KUBUN_INCLUDE %>" 
                    value="<%= G_CON_TAX_HYOJI_KUBUN_INCLUDE %>" <% = cfCompareToChecked(apintZeihyoji, G_CON_TAX_HYOJI_KUBUN_INCLUDE) %> />
                <label for="rdoZeihyoji_<%= G_CON_TAX_HYOJI_KUBUN_INCLUDE %>">税込</label>
                <input type="radio" name="rdoZeihyoji" id="rdoZeihyoji_<%= G_CON_TAX_HYOJI_KUBUN_EXCLUDE %>" 
                    value="<%= G_CON_TAX_HYOJI_KUBUN_EXCLUDE %>" <% = cfCompareToChecked(apintZeihyoji, G_CON_TAX_HYOJI_KUBUN_EXCLUDE) %> />
                <label for="rdoZeihyoji_<%= G_CON_TAX_HYOJI_KUBUN_EXCLUDE %>">税抜</label>
            </td>
        </tr>
	</table>
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>"/>
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>"/>
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>"/>
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>"/>
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>"/>
	<input type="hidden" id="idSelect_Common_FormId"            value="divJyoken" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<%'個別画面用hidden項目 %>
	<input type="hidden" id="idLogName"			value="<%= apstrLogName %>"/>
	<input type="hidden" id="hidKessanDay"		value="<%= apintKessanDay %>" />
	<input type="hidden" id="hidGatsudoFlg"		value="<%= apintGatsudoFlg %>" />
	<input type="hidden" id="idKitenDay"		value="<%= apstrKitenDay %>"/>
	<input type="hidden" id="idStartUpDateTime" value="<%= apstrStartUpDateTime %>" />
	<input type="hidden" id="hidSyokuzaiCodeTmp" name="hidSyokuzaiCodeTmp"/>
	<input type="hidden" id="hidExistBumonFlg"	value="<%= apblnExistBumonFlg %>" />
	<input type="hidden" id="hidTanaoroshiJisshiKbn" value="<%= apintTanaoroshiJisshiKbn %>"/>
	
	<%' PDF帳票設定用 %>
	<input type="hidden" name="hidPage" id="hidPage"/>
	<input type="hidden" name="hidDate" id="hidDate"/>
	<input type="hidden" name="hidTime" id="hidTime"/>		

</form>		
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message


'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiLayer" class="PopupWrapper" style="width: 1050px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">半製品レシピ</div>
		</div>
	</div>
	<div id="divRecipeLayer" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function

%>
