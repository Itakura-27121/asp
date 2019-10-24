<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:740px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>&nbsp;件
        </td>
    </tr>
    <% If apblnIsTenpo Then %>

    <% Else %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            設定店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" align="center" colspan="4">
            メニュー絞込み条件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニューグループ
        </td>
        <td class="cell_field" width="240px">
            <select id="lngMenuGroup" class="sel_100per" size="5" multiple>
            </select>
			<input type="hidden" aspitignore="true" id="lngMenuGroup_InitValue"    value="">
			<input type="hidden" aspitignore="true" id="lngMenuGroup_FlagNoSelect" value="1">
			<input type="hidden" aspitignore="true" id="lngMenuGroup_ValueType"    value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngMenuGroup_IdTenpoSelect" value="lngTenpo">
        </td>
        <td class="cell_header" width="120px">
            メニュー部門
        </td>
        <td class="cell_field" width="240px">
            <select id="lngMenuBumon" class="sel_100per" size="5" multiple>
            </select>
			<input type="hidden" aspitignore="true" id="lngMenuBumon_InitValue"    value="">
			<input type="hidden" aspitignore="true" id="lngMenuBumon_FlagNoSelect" value="1">
			<input type="hidden" aspitignore="true" id="lngMenuBumon_ValueType"    value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_IdTenpoSelect" value="lngTenpo">
            <input type="hidden" aspitignore="true" id="lngMenuBumon_GyotaiTenpoKubun" value="<% cwStr(G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE) %>">
            
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            基準日
        </td>
        <td class="cell_field" colspan="3">
            <select id="dateKijunDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijunDate), NULL) %>
            </select>年
            <select id="dateKijunDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijunDate), NULL) %>
            </select>月
            <select id="dateKijunDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijunDate), NULL) %>
            </select>日
            <span id="dateKijunDate_W">　</span>
            <img name="imgKijunDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            取扱メニュー
        </td>
        <td class="cell_field" colspan="3">
            <label for="blnToriatsukai">
                <input type="checkbox" id="blnToriatsukai" value="1" <% cwStr(cfIIf(apblnToriatsukai, "checked", "")) %> />
                基準日時点で取扱中
            </label>
            <label for="blnToriatsukaiMae">
                <input type="checkbox" id="blnToriatsukaiMae" value="1" <% cwStr(cfIIf(apblnToriatsukaiMae, "checked", "")) %> />
                基準日時点で取扱前
            </label>
            <label for="blnToriatsukaiEnd">
                <input type="checkbox" id="blnToriatsukaiEnd" value="1" <% cwStr(cfIIf(apblnToriatsukaiEnd, "checked", "")) %> />
                基準日時点で終了
            </label>
        </td>
    </tr>


    <tr>
        <td class="cell_header" width="120px">
            メニューコード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idMenuCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strMenuCodeFrom" class="txtAlphabet txtCode" maxlength="14"
                 value="<% cwStr(apstrMenuCodeFrom) %>" />
            </div>
            <div id="idMenuCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strMenuCode" class="txtCode"><% cwStr(apstrMenuCode) %></textarea>
                <input type="hidden" id="strMenuCodeTemp" />
            </div>
            <div id="idMenuCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strMenuCodeTo" class="txtAlphabet txtCode" maxlength="14"
                 value="<% cwStr(apstrMenuCodeTo) %>" disabled />
            </div>
            <div id="idMenuCodeShiteiMethod" class="left">
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngMenuCodeShiteiMethod"
                     id="lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngMenuCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            メニュー名
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strMenuName" class="txtName" maxlength="50"
             value="<% //cwStr(apstrMenuName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            管理対象
        </td>
        <td class="cell_field" colspan="3">
            <div id="idKanriTaisyo" class="left">
                <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_ALL) %>">
                    <input type="radio" name="lngKanriTaisyo"
                     id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_ALL) %>"
                     value="<% cwStr(P_CON_KANRITAISYO_ALL) %>"
                     <% cwStr(cfCompareToChecked(aplngKanriTaisyo, P_CON_KANRITAISYO_ALL)) %>
                     />全て
                </label>
                <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>">
                    <input type="radio" name="lngKanriTaisyo"
                     id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>"
                     value="<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>"
                     <% cwStr(cfCompareToChecked(aplngKanriTaisyo, P_CON_KANRITAISYO_TAISYOGAI)) %>
                     />対象外
                </label>
                <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYO) %>">
                    <input type="radio" name="lngKanriTaisyo"
                     id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TAISYO) %>"
                     value="<% cwStr(P_CON_KANRITAISYO_TAISYO) %>"
                     <% cwStr(cfCompareToChecked(aplngKanriTaisyo, P_CON_KANRITAISYO_TAISYO)) %>
                     />対象
                </label>
                <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>">
                    <input type="radio" name="lngKanriTaisyo"
                     id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>"
                     value="<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>"
                     <% cwStr(cfCompareToChecked(aplngKanriTaisyo, P_CON_KANRITAISYO_MOCHIKOMI)) %>
                     />持込みのみ
                </label>
                <label for="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>">
                    <input type="radio" name="lngKanriTaisyo"
                     id="idKanriTaisyo_<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"
                     value="<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"
                     <% cwStr(cfCompareToChecked(aplngKanriTaisyo, P_CON_KANRITAISYO_TENPOSEISAN)) %>
                     />店舗生産
                </label>（
                <label for="blnMochikomiAri" name="txtMochikomiAri" id="txtMochikomiAri">
                    <input type="checkbox" name="blnMochikomiAri" id="blnMochikomiAri" value="1" <% cwStr(cfIIf(apblnMochikomiAri, "checked", "")) %> />
                    持込み有り
                </label>
                <label for="blnMochidashiAri" name="txtMochidashiAri" id="txtMochidashiAri">
                    <input type="checkbox" name="blnMochidashiAri" id="blnMochidashiAri" value="1" <% cwStr(cfIIf(apblnMochidashiAri, "checked", "")) %> />
                    持出し有り
                </label>
                ）
            </div>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>

    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
</div>
</form>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '業態検索レイヤー用
    Call csCreateGyotaiSearchLayerHtml_Param(True)
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
    Call csCreateTenpo_tmfk40_SearchLayerHtml_Param(True)
End If

'--------------------------------------------------
' 複写登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuCopyLayer()
'--------------------------------------------------
' 食材検索レイヤ
'--------------------------------------------------
Call asCreateHtml_SyokuzaiSearchLayer()

End Sub


Sub asCreateHtml_KensakuCopyLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuCopyLayer()
'*  機能概要    : 複写登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
<div id="divCopyLayer" class="PopupWrapper common_search_background" style="width:580px;">

    <div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">複写登録</div>
		<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる" >
	    <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" id="imgUpdate_Copy" name="imgUpdate_Copy" alt="登録" title="登録"  class="img_right img_button"
         onclick="asInsert_Fukusha(this);">
		<div style="clear:both;">
	    </div>
	</div>
    <%'レイヤメイン領域'%>
    <div id="idFukushaKensaku" style="margin-top: 10px;width:580px;">
		<form id="frmFukushaLayer" name="frmFukushaLayer">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header cell_center">■複写元</td>
			</tr>
			<tr>
                <td class="cell_header_search cell_left TenpoSearchAreaOpenerSecond " width="120px">
                    店舗名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngTenpoCode_FukushaMoto" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    <select id="lngTenpoCode_FukushaMoto" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_InitValue"     value="">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_FlagNoSelect"  value="0">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                </td>
			</tr>
			</table>

			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header cell_center">■複写先</td>
			</tr>
			<tr>
                <td class="cell_header cell_left" width="120px">
                    表示件数
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    <select id="intDisplayCount_Fukusha" class="selNum3">
                    <% For xIdx = 0 To UBound(aparrMaxCount) %>
                        <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(10, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                    <% Next %>
                    </select>
                    件
                </td>
			</tr>
            <tr>
		        <td class="cell_header_search cell_left GyotaiSearchAreaOpenerSecond">
		            業態名
			        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="350" />			 
		        </td>
		        <td class="cell_field cell_left cell_select_field">
			        <select id="idGyotaiSelector" name="idGyotaiSelector" class="sel_100per">
			        </select>
			        <input type="hidden" id="idGyotaiSelector_InitValue"     value="">
			        <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			        <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
		   		

                </td>
			</tr>
			<tr>
                <td class="cell_header_search cell_left Tenpo_tmfk40_SearchAreaOpenerSecond">
                    店舗名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngTenpoCode_FukushaSaki" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    <select id="lngTenpoCode_FukushaSaki" class="sel_100per" style="height:71px;" multiple>
                    </select>
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_InitValue"     value="0">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_FlagNoSelect"  value="1">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_IdGyotaiSelect" value="idGyotaiSelector">				
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_IdTenpoSelect"  value="lngTenpoCode_FukushaMoto">	
                </td>
			</tr>
            <tr>
                <td class="cell_header cell_left">
                    設定
                </td>
                <td class="cell_field cell_left">
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" name="rdoSetteiJokyo_Fukusha" 
                            value="<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" />設定済み
                    </label>
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" name="rdoSetteiJokyo_Fukusha" 
                            value="<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" checked />未設定
                    </label>
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" name="rdoSetteiJokyo_Fukusha"
                            value="<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" />全件
                    </label>
                </td>
            </tr>
		    <tr>
			    <td align="right" colspan="2" style="height:40px;">
				    <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR)%>" id="imgClear_Fukusha" name="imgClear_Fukusha"class="img_button" 
                        alt="クリア" title="クリア">
				    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH)%>" id="imgSearch_Fukusha" name="imgSearch_Fukusha" class="img_button" 
                        alt="検索" title="検索">
			    </td>
		    </tr>
		</table>
		</form>		
	</div>
		
	<%'明細部%>
	<div id="idFukushaArea_MeisaiWrapper">
	</div>

    <%'メッセージ表示部%>
    <div id="idCommonMessageBlock_Fukusha" class="nodisp messageBlock" style="margin-top:10px; margin-bottom:20px;">
		<img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH_AGAIN) %>" id="imgSearchAgain_Copy" alt="再検索" class="img_right img_button" 
            onclick="$('#idFukushaKensaku').show();$('#idCommonMessageBlock_Fukusha').hide();"/>
        <br><br>
        <div class="forMessage" id="spanJyokenMessage_Fukusha" style="width:100%;text-align:center;"></div>
    </div>
</div>
<%
End Sub


Sub asCreateHtml_SyokuzaiSearchLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuCopyLayer()
'*  機能概要    : 持込み用食材検索レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
<div id="divSyokuzaiSearchLayer" class="PopupWrapper common_search_background" style="width:750px;">

    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
        <table width="100%">
        <tr>
            <td class="cell_left">
                <div class="divTitleBox3 cell_left">持込み用食材検索</div>
            </td>
            <td align="right">
		    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser">
            </td>
        </tr>
        </table>
	    </div>
	</div>
    <%'レイヤメイン領域'%>
    <div id="idSyokuzaiSearchKensaku" style="margin-top: 10px;width:750px;">
		<form id="frmSyokuzaiSearchLayer" name="frmSyokuzaiSearchLayer">
			<table style="width:750px; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header cell_center">検索条件</td>
			</tr>
			<tr>
                <td class="cell_header cell_left" width="120px">
                    表示件数
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    <select id="intDisplayCount_SyokuzaiSearch" class="selNum3">
                    <% For xIdx = 0 To UBound(aparrMaxCount) %>
                        <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(10, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                    <% Next %>
                    </select>
                    件
                </td>
			</tr>
			<tr>
                <td class="cell_header cell_left" width="120px">
                    食材コード
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    <div id="idSyokuzaiCodeText" class="left wrapTxtCodeFrom">
                        <input type="text" id="strSyokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="13"
                         value="<% 'cwStr(apstrSyokuzaiCodeFrom) %>" />
                    </div>
                    <div id="idSyokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                        <textarea id="strSyokuzaiCode" class="txtAlphabet txtCode"><% 'cwStr(apstrSyokuzaiCode) %></textarea>
                        <input type="hidden" id="strSyokuzaiCodeTemp" />
                    </div>
                    <div id="idSyokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　        ～　
                        <input type="text" id="strSyokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="13"
                         value="<% 'cwStr(apstrSyokuzaiCodeTo) %>" disabled />
                    </div>
                    <div id="idSyokuzaiCodeShiteiMethod" class="left">
                        <label for="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                            <input type="radio" name="lngSyokuzaiCodeShiteiMethod"
                             id="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                             value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                             <% 'cwStr(cfCompareToChecked(aplngSyokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                             />値指定
                        </label>
                        <label for="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                            <input type="radio" name="lngSyokuzaiCodeShiteiMethod"
                             id="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                             value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                             <% 'cwStr(cfCompareToChecked(aplngSyokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                             />複数指定
                        </label>
                        <label for="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                            <input type="radio" name="lngSyokuzaiCodeShiteiMethod"
                             id="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                             value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                             <% 'cwStr(cfCompareToChecked(aplngSyokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                             />前方一致
                        </label>
                        <label for="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                            <input type="radio" name="lngSyokuzaiCodeShiteiMethod"
                             id="lngSyokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                             value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                             <% 'cwStr(cfCompareToChecked(aplngSyokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                             />範囲指定
                        </label>
                    </div>
                </td>
			</tr>
			<tr>
                <td class="cell_header cell_left" width="120px">
                    食材名
                </td>
                <td class="cell_field cell_left" style="padding: 3px;" >
                    ＊
                    <input type="text" id="strSyokuzaiName" class="txtName" maxlength="50"
                     value="<% 'cwStr(apstrSyokuzaiName) %>" />
                    ＊
                </td>
			</tr>
		    <tr>
			    <td align="right" colspan="2" style="height:40px;">
				    <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR)%>" class="img_button" onclick="asInitialize_SyokuzaiSearch();"
                        alt="入力リセット" >
				    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH)%>" id="imgSearch_Syokuzai" name="imgSearch_Syokuzai" class="img_button" /
                        alt="検索" >
			    </td>
		    </tr>
		</table>
        
        <input type="hidden" id="lngSyokuzaiIndex" value="" />
        <input type="hidden" id="lngTenpoCode_SyokuzaiSearch"          value="<% cstr(aplngTenpoCode) %>" />
        <input type="hidden" id="hidCurrentPage_SyokuzaiSearch"        value="" />
		</form>		
	</div>
		
	<%'明細部%>
	<div id="idSyokuzaiSearch_MeisaiWrapper">
	</div>

    <%'メッセージ表示部%>
    <div id="idCommonMessageBlock_SyokuzaiSearch" class="nodisp messageBlock" style="margin-top:10px; margin-bottom:20px;">
        <br><br>
        <div class="forMessage" id="spanJyokenMessage_SyokuzaiSearch" style="width:100%;text-align:center;"></div>
    </div>
</div>
<%
End Sub
%>
