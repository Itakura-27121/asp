<!-- JugyoinSearch.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名    : JugyoinSearch.asp
'*  機能概要        : 従業員検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*                  : Rev 14.10.9  No.14_003 勤怠シフト改修 旧レイヤーと処理をあわせる by 内田
'*                  : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、部署セレクトが店舗連動するように修正 by 吉村
'*                  : Rev 24.7.2   V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************

Sub csCreateJugyoinSearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateJugyoinSearchLayerHtml_Param
'*  機能概要    : 従業員検索画面のHTMLを作成（旧版：使用禁止）
'*  引数        : ByVal vblnIsSecond        : 二番名のレイヤになりうる場合True
'*  備考        : Rev 15.10.5以降使用禁止
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 14.10.9  No.14_003 勤怠シフト改修 旧レイヤーと処理をあわせる by 内田
'*              : Rev 15.10.5  csCreateJugyoinSearchLayerHtml_Param_151005を呼ぶように修正 by 吉村
'************************************************************************
    Call csCreateJugyoinSearchLayerHtml_Param_151005(vblnIsSecond, "", False)
End Sub

Sub csCreateJugyoinSearchLayerHtml_Param_151005(ByVal vblnIsSecond, ByVal vstrIdKigyoSelect, ByVal vblnOnlyKigyoBusho)
'************************************************************************
'*  関数名      : Sub csCreateJugyoinSearchLayerHtml_Param_151005
'*  機能概要    : 従業員検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond        : 二番名のレイヤになりうる場合True
'*              : ByVal vstrIdKigyoSelect   : 部署セレクトに連動させる企業セレクトボックスのID(例："lngKigyo")
'*              : ByVal vblnOnlyKigyoBusho  : 全ての店舗で部署管理単位が企業単位で管理の場合にTrue
'*  備考        : 「No.15_035 店舗ごとに部署作成・時間表記対応」に伴い、
'*              : 部署セレクトが店舗セレクトに連動する可能性が出てきたので、
'*              : 引数追加版を新規作成
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
Dim xSecond
Dim xConditionClass
Dim xTenpoConditionClass
Dim xMinYear
Dim xMaxYear
Dim xdateKijunDate
Dim xstrIdKigyoSelect
    xSecond = cfIIf(vblnIsSecond, "Second", "")
    xConditionClass = "JugyoinSearch" & xSecond & "_Param_Condition"
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        xTenpoConditionClass = "nodisp"
    Else
        xTenpoConditionClass = xConditionClass
    End If
    xMinYear = Year(Now) - 2
    xMaxYear = Year(Now) + 1
    xdateKijunDate = cfSetDatetime()
    xstrIdKigyoSelect = cfNullToDefault(vstrIdKigyoSelect, "")
%>
<div id="idJugyoinSearchArea<% = xSecond %>_Param" class="PopupWrapper<% = xSecond %> common_search_background" style="width:590px; height:auto;">
    
    <%'タイトル部%>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">従業員検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
    </div>
    
    <%'検索条件入力部%>
    <div style="width:100%; text-align:left;">
        <form id="frmJugyoinSearch<% = xSecond %>_Param" class="clearfix">
            <table class="left" style="width:100%;">
            <colgroup>
                <col width="80px">
                <col width="*">
            </colgroup>
            <tr id="idJugyoinSearch<% = xSecond %>_Param_ReturnArea" class="nodisp">
                <td colspan="2" class="cell_header clearfix" style="height:30px">
                    <div class="left" style="margin-top: 5px;">検索条件</div>
                    <img src="<% = G_CON_IMG_BTN_SUB_RETURN%>" class="img_button img_right" id="idJugyoinSearchArea<% = xSecond %>_Param_btnReturn" alt="戻る" title="戻る">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>" style="height:30px">
                <td colspan="2" class="cell_header">検索条件</td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    表示件数
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_intDispMaxCnt" class="selNum2">
                        <option value="5">5</option>
                        <option value="10" selected>10</option>
                        <option value="15">15</option>
                        <option value="20">20</option>
                        <option value="25">25</option>
                    </select>件
                </td>
            </tr>
            <tr class="<% = xTenpoConditionClass %>">
                <td class="cell_header">
                    店舗名
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_strTenpo" class="sel_100per">
                    </select>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_intTenpo_ValueType" value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    部署名
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_strBusho" class="sel_100per">
                    </select>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdKigyoSelect" value="<% = xstrIdKigyoSelect %>">
                    <% If vblnOnlyKigyoBusho Then %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdTenpoSelect" value="">
                    <% Else %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdTenpoSelect" value="idJugyoinSearch<% = xSecond %>_Param_strTenpo">
                    <% End If %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_ShiborikomiKbn" value="1">
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_FlagManageBusho">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    従業員CD
                </td>
                <td class="cell_field">
                    <input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strCodeFrom" maxlength="8" class="txtNum8">
                    ～
                    <input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strCodeTo" maxlength="8" class="txtNum8">
                    
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
                         value="<%=G_CON_SHITEI_METHOD_VALUE%>"
                         checked
                         >値指定
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
                         value="<%=G_CON_SHITEI_METHOD_RANGE%>"
                         >範囲指定
                    </label>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    氏名
                </td>
                <td class="cell_field">
                    <input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strName" maxlength="20" style="width:150px;" value="">
                    
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>"
                         checked
                         >部分一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>"
                         >完全一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>"
                         >前方一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>"
                         >後方一致
                    </label>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    基準日
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y" aspitdate="true">
                        <% Call csMakeNumberList(xMinYear, xMaxYear, 4, cfYear(xdateKijunDate), NULL) %>
                    </select>年
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(xdateKijunDate), NULL) %>
                    </select>月
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(xdateKijunDate), NULL) %>
                    </select>日
                    <span id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_W">　</span>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    表示対象
                </td>
                <td class="cell_field">
                    <span id="idJugyoinSearch<% = xSecond %>_Param_DispTypeArea">
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>"
                             checked
                             >所属のみ
                        </label>
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>"
                             >応援のみ
                        </label>
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>"
                             >全員
                        </label>
                    </span>
                </td>
            </tr>
            </table>
        </form>
    </div>
    
    <%'明細部%>
    <div id="idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
    
    <%'コマンドボタン部%>
    <div id="idJugyoinSearchArea<% = xSecond %>_Param_CommandWrapper" style="width:100%; height:30px;">
        <table width="100%">
        <tr>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idJugyoinSearchArea<% = xSecond %>_Param_btnClear" alt="クリア" title="クリア">
            </td>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idJugyoinSearchArea<% = xSecond %>_Param_btnSearch" alt="検索" title="検索">
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub


Sub csCreateJugyoinSearchLayerHtml_NoFrame_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateJugyoinSearchLayerHtml_NoFrame_Param
'*  機能概要    : 従業員検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        : Rev 15.10.5以降使用禁止
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
    Call csCreateJugyoinSearchLayerHtml_NoFrame_Param_151005(vblnIsSecond, "", False)
End Sub

Sub csCreateJugyoinSearchLayerHtml_NoFrame_Param_151005(ByVal vblnIsSecond, ByVal vstrIdKigyoSelect, ByVal vblnOnlyKigyoBusho)
'************************************************************************
'*  関数名      : Sub csCreateJugyoinSearchLayerHtml_NoFrame_Param_151005
'*  機能概要    : 従業員検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond        : 二番名のレイヤになりうる場合True
'*              : ByVal vstrIdKigyoSelect   : 部署セレクトに連動させる企業セレクトボックスのID(例："lngKigyo")
'*              : ByVal vblnOnlyKigyoBusho  : 全ての店舗で部署管理単位が企業単位で管理の場合にTrue
'*  備考        : 「No.15_035 店舗ごとに部署作成・時間表記対応」に伴い、
'*              : 部署セレクトが店舗セレクトに連動する可能性が出てきたので、
'*              : 引数追加版を新規作成
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'*  更新履歴    : Rev 15.10.13 幅調整   by 西野
'************************************************************************
Dim xSecond
Dim xConditionClass
Dim xTenpoConditionClass
Dim xMinYear
Dim xMaxYear
Dim xdateKijunDate
Dim xstrIdKigyoSelect
    xSecond = cfIIf(vblnIsSecond, "Second", "")
    xConditionClass = "JugyoinSearch" & xSecond & "_Param_Condition"
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        xTenpoConditionClass = "nodisp"
    Else
        xTenpoConditionClass = xConditionClass
    End If
    xMinYear = Year(Now) - 2
    xMaxYear = Year(Now) + 1
    xdateKijunDate = cfSetDatetime()
    xstrIdKigyoSelect = cfNullToDefault(vstrIdKigyoSelect, "")
%>
<div id="idJugyoinSearchArea<% = xSecond %>_Param" class="PopupWrapper<% = xSecond %> common_search_background" style="width:90%; height:auto;">
    
    <%'タイトル部%>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">従業員検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
    </div>
    
    <%'検索条件入力部%>
    <div style="width:94%; text-align:left; margin-left:3%; margin-right:3%;">
        <form id="frmJugyoinSearch<% = xSecond %>_Param" class="clearfix">
            <table class="left" style="width:100%;">
            <colgroup>
                <col width="80px">
                <col width="*">
            </colgroup>
            <tr id="idJugyoinSearch<% = xSecond %>_Param_ReturnArea" class="nodisp">
                <td colspan="2" class="cell_header clearfix" style="height:30px">
                    <div class="left" style="margin-top: 5px;">検索条件</div>
                    <img src="<% = G_CON_IMG_BTN_SUB_RETURN%>" class="img_button img_right" id="idJugyoinSearchArea<% = xSecond %>_Param_btnReturn" alt="戻る" title="戻る">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>" style="height:30px">
                <td colspan="2" class="cell_header">検索条件</td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    表示件数
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_intDispMaxCnt" class="selNum2">
                        <option value="5">5</option>
                        <option value="10" selected>10</option>
                        <option value="15">15</option>
                        <option value="20">20</option>
                        <option value="25">25</option>
                    </select>件
                </td>
            </tr>
            <tr class="<% = xTenpoConditionClass %>">
                <td class="cell_header">
                    店舗名
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_strTenpo" class="sel_100per">
                    </select>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_intTenpo_ValueType" value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    部署名
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_strBusho" class="sel_100per">
                    </select>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdKigyoSelect" value="<% = xstrIdKigyoSelect %>">
                    <% If vblnOnlyKigyoBusho Then %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdTenpoSelect" value="">
                    <% Else %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_IdTenpoSelect" value="idJugyoinSearch<% = xSecond %>_Param_strTenpo">
                    <% End If %>
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_ShiborikomiKbn" value="1">
                    <input type="hidden" id="idJugyoinSearch<% = xSecond %>_Param_strBusho_FlagManageBusho">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header" rowspan="2">
                    従業員CD
                </td>
                <td class="cell_field">
                <%'テキストボックスに値を入力するとテキストボックスが上にずれる現象が起きたので本来不要なテーブルタグを記載%>
                    <table>
                        <tr>
                            <td><input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strCodeFrom" maxlength="8" class="txtNum8"></td>
                            <td style="text-align:center;">～</td>
                            <td><input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strCodeTo" maxlength="8" class="txtNum8"></td>
                        </tr>
                    </table>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
               <td class="cell_field">
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
                         value="<%=G_CON_SHITEI_METHOD_VALUE%>"
                         checked
                         >値指定
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
                         value="<%=G_CON_SHITEI_METHOD_RANGE%>"
                         >範囲指定
                    </label>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header" rowspan="2">
                    氏名
                </td>
                <td class="cell_field">
                    <input type="text" id="idJugyoinSearch<% = xSecond %>_Param_strName" maxlength="20" style="width:150px;" value="">
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_field">
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH%>"
                         checked
                         >部分一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_EXACT_MATCH%>"
                         >完全一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH%>"
                         >前方一致
                    </label>
                    <label for="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>">
                        <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod"
                         id="idJugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod_<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>"
                         value="<%=G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH%>"
                         >後方一致
                    </label>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    基準日
                </td>
                <td class="cell_field">
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y" aspitdate="true">
                        <% Call csMakeNumberList(xMinYear, xMaxYear, 4, cfYear(xdateKijunDate), NULL) %>
                    </select>年
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(xdateKijunDate), NULL) %>
                    </select>月
                    <select id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(xdateKijunDate), NULL) %>
                    </select>日
                    <span id="idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_W">　</span>
                </td>
            </tr>
            <tr class="<% = xConditionClass %>">
                <td class="cell_header">
                    表示対象
                </td>
                <td class="cell_field">
                    <span id="idJugyoinSearch<% = xSecond %>_Param_DispTypeArea">
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_BELONG%>"
                             checked
                             >所属のみ
                        </label>
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_OUEN%>"
                             >応援のみ
                        </label>
                        <label for="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>">
                            <input type="radio" name="JugyoinSearch<% = xSecond %>_Param_intDispType"
                             id="idJugyoinSearch<% = xSecond %>_Param_intDispType_<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>"
                             value="<%=G_CON_JUGYOIN_DISP_TYPE_ALL%>"
                             >全員
                        </label>
                    </span>
                </td>
            </tr>
            </table>
        </form>
    </div>
    
    <%'明細部%>
    <div id="idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
    
    <%'コマンドボタン部%>
    <div id="idJugyoinSearchArea<% = xSecond %>_Param_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
        <table width="100%">
        <tr>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idJugyoinSearchArea<% = xSecond %>_Param_btnClear" alt="クリア" title="クリア">
            </td>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idJugyoinSearchArea<% = xSecond %>_Param_btnSearch" alt="検索" title="検索">
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub
%>
