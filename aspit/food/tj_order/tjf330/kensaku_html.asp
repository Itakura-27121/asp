<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:760px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            
            <td class="cell_header" width="140px">
                表示件数
            </td>
            <td class="cell_field" width="600px" colspan="3">
                <select id="lngDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>

        </tr>
        
        <tr>
            <td class="cell_header">
                表示対象
            </td>
            
            <td class="cell_field" colspan="3">
                <div id="idTargetShitei" class="left">
                    <label for="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_NOT_COMPLETE) %>">
                        <input type="radio" name="lngTargetShitei"
                         id="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_NOT_COMPLETE) %>"
                         value="<% cwStr(P_CON_TARGET_SHORI_NOT_COMPLETE) %>"
                         <% cwStr(cfCompareToChecked(aplngTargetShitei, P_CON_TARGET_SHORI_NOT_COMPLETE)) %>
                         />未処理
                    </label>
                    <label for="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_COMPLETE) %>">
                        <input type="radio" name="lngTargetShitei"
                         id="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_COMPLETE) %>"
                         value="<% cwStr(P_CON_TARGET_SHORI_COMPLETE) %>"
                         <% cwStr(cfCompareToChecked(aplngTargetShitei, P_CON_TARGET_SHORI_COMPLETE)) %>
                         />処理済
                    </label>
                    <label for="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_TORIKESHI) %>">
                        <input type="radio" name="lngTargetShitei"
                         id="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_TORIKESHI) %>"
                         value="<% cwStr(P_CON_TARGET_SHORI_TORIKESHI) %>"
                         <% cwStr(cfCompareToChecked(aplngTargetShitei, P_CON_TARGET_SHORI_TORIKESHI)) %>
                         />依頼取消
                    </label>
                    <% If Not apblnIsShiire Then %>
                    <label for="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_ALL) %>">
                        <input type="radio" name="lngTargetShitei"
                         id="lngTargetShitei_<% cwStr(P_CON_TARGET_SHORI_ALL) %>"
                         value="<% cwStr(P_CON_TARGET_SHORI_ALL) %>"
                         <% cwStr(cfCompareToChecked(aplngTargetShitei, P_CON_TARGET_SHORI_ALL)) %>
                         />全て
                    </label>
                    <% End If %>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                種別
            </td>
            
            <td class="cell_field" colspan="3">
                <div id="idEntryType" class="left">
                    <label for="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_SHOKUZAI) %>">
                        <input type="radio" name="lngEntryType"
                         id="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_SHOKUZAI) %>"
                         value="<% cwStr(P_CON_ENTRY_TYPE_SHOKUZAI) %>"
                         <% cwStr(cfCompareToChecked(aplngEntryType, P_CON_ENTRY_TYPE_SHOKUZAI)) %>
                         />食材登録依頼
                    </label>
                    <label for="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_MITSUMORI) %>">
                        <input type="radio" name="lngEntryType"
                         id="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_MITSUMORI) %>"
                         value="<% cwStr(P_CON_ENTRY_TYPE_MITSUMORI) %>"
                         <% cwStr(cfCompareToChecked(aplngEntryType, P_CON_ENTRY_TYPE_MITSUMORI)) %>
                         />見積依頼
                    </label>
                    <label for="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_ALL) %>">
                        <input type="radio" name="lngEntryType"
                         id="lngEntryType_<% cwStr(P_CON_ENTRY_TYPE_ALL) %>"
                         value="<% cwStr(P_CON_ENTRY_TYPE_ALL) %>"
                         <% cwStr(cfCompareToChecked(aplngEntryType, P_CON_ENTRY_TYPE_ALL)) %>
                         />全て
                    </label>
                </div>
            </td>

        </tr>

        <% If apblnIsShiire Then %>

            <tr>
                <td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki">
                    企業名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TJ) %>" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="strKigyoCd" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" colspan="3">
                    <select id="strKigyoCd" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="strKigyoCd_InitValue"    value="0">
                    <input type="hidden" aspitignore="true" id="strKigyoCd_FlagNoSelect" value="1">
                    <input type="hidden" aspitignore="true" id="strKigyoCd_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
                    <input type="hidden" aspitignore="true" id="strKigyoCd_ValueType"    value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
                </td>
            </tr>
        <% Else %>

            <tr>
                <td class="cell_header_search ShiiresakiSearchAreaOpenerSecond">
                    仕入先
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS) %>" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngShiiresaki" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;">
                    <select id="lngShiiresaki" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_InitValue"        value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagNoSelect"     value="1">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ValueType"        value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagKeepSelected" value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagRefineOnlyKigyo"      value="<%cwStr(aplngShiiresakiListWhere) %>">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ExcludeAutoKenpinKubun"   value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_ReferTorihikiSetting"     value="0">
                    <input type="hidden" aspitignore="true" id="lngShiiresaki_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
                </td>
            </tr>
        <% End If %>

        <tr>
            <td class="cell_header" rowspan="2">
                依頼日
            </td>
            <td class="cell_field" colspan="3">
                <div id="idIraiDayShitei" class="left">

                    <label for="lngIraiDayShitei_<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>">
                        <input type="radio" name="lngIraiDayShitei"
                            id="lngIraiDayShitei_<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>"
                            value="<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>"
                            <% cwStr(cfCompareToChecked(aplngIraiDayShitei, P_CON_DATE_SHITEI_NOTHING)) %>
                            onchange="asChangeIraiDayShitei()"/>指定無し
                    </label>
                    <label for="lngIraiDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>">
                        <input type="radio" name="lngIraiDayShitei"
                            id="lngIraiDayShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                            value="<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                            <% cwStr(cfCompareToChecked(aplngIraiDayShitei, P_CON_DATE_SHITEI_MULTIPLE)) %>
                            onchange="asChangeIraiDayShitei()"/>範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <% If apblnIsAspit Then%>
                    <input type="text" id="dateIraiDayDateFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateIraiDayDateFrom)%>">
                <%Else%>
                    <select id="dateIraiDayDateFrom_Y" aspitdate="true">
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateIraiDayDateFrom), NULL) %>
                    </select>
                <%End If %>年
                <select id="dateIraiDayDateFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateIraiDayDateFrom), NULL) %>
                </select><span id="lbldateIraiDayDateFrom_M">月</span>
                <select id="dateIraiDayDateFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateIraiDayDateFrom), NULL) %>
                </select><span id="lbldateIraiDayDateFrom_D">日</span>
                <span id="dateIraiDayDateFrom_W"></span>
                <img id="imgIraiDayDateFrom_Calender" name="imgIraiDayDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　    ～　
                <% If apblnIsAspit Then%>
                    <input type="text" id="dateIraiDayDateTo_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateIraiDayDateTo)%>">
                <%Else%>
                <select id="dateIraiDayDateTo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateIraiDayDateTo), NULL) %>
                </select>
                <%End If %>年
                <select id="dateIraiDayDateTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateIraiDayDateTo), NULL) %>
                </select><span id="lbldateIraiDayDateTo_M">月</span>
                <select id="dateIraiDayDateTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateIraiDayDateTo), NULL) %>
                </select><span id="lbldateIraiDayDateTo_D">日</span>
                <span id="dateIraiDayDateTo_W"></span>
                <img id="imgIraiDayDateTo_Calender" name="imgIraiDayDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>


        <tr>
            <td class="cell_header" rowspan="2">
                見積回答期限
            </td>
            <td class="cell_field" colspan="3">
                <div id="idKaitouKigenShitei" class="left">

                    <label for="lngKaitouKigenShitei_<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>">
                        <input type="radio" name="lngKaitouKigenShitei"
                            id="lngKaitouKigenShitei_<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>"
                            value="<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>"
                            <% cwStr(cfCompareToChecked(aplngKaitouKigenShitei, P_CON_DATE_SHITEI_NOTHING)) %>
                            onchange="asChangeKaitouKigenShitei()"/>指定無し
                    </label>
                    <label for="lngKaitouKigenShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>">
                        <input type="radio" name="lngKaitouKigenShitei"
                            id="lngKaitouKigenShitei_<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                            value="<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"
                            <% cwStr(cfCompareToChecked(aplngKaitouKigenShitei, P_CON_DATE_SHITEI_MULTIPLE)) %>
                            onchange="asChangeKaitouKigenShitei()"/>範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="3">
                <% If apblnIsAspit Then%>
                    <input type="text" id="dateKaitouKigenDateFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateKaitouKigenDateFrom)%>">
                <%Else%>
                    <select id="dateKaitouKigenDateFrom_Y" aspitdate="true">
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR_KAITOU, 4, cfYear(apdateKaitouKigenDateFrom), NULL) %>
                    </select>
                <%End If %>年
                <select id="dateKaitouKigenDateFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKaitouKigenDateFrom), NULL) %>
                </select><span id="lbldateKaitouKigenDateFrom_M">月</span>
                <select id="dateKaitouKigenDateFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateKaitouKigenDateFrom), NULL) %>
                </select><span id="lbldateKaitouKigenDateFrom_D">日</span>
                <span id="dateKaitouKigenDateFrom_W"></span>
                <img id="imgKaitouKigenDateFrom_Calender" name="imgKaitouKigenDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　    ～　
                <% If apblnIsAspit Then%>
                    <input type="text" id="dateKaitouKigenDateTo_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateKaitouKigenDateTo)%>">
                <%Else%>
                <select id="dateKaitouKigenDateTo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR_KAITOU, 4, cfYear(apdateKaitouKigenDateTo), NULL) %>
                </select>
                <%End If %>年
                <select id="dateKaitouKigenDateTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKaitouKigenDateTo), NULL) %>
                </select><span id="lbldateKaitouKigenDateTo_M">月</span>
                <select id="dateKaitouKigenDateTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateKaitouKigenDateTo), NULL) %>
                </select><span id="lbldateKaitouKigenDateTo_D">日</span>
                <span id="dateKaitouKigenDateTo_W"></span>
                <img id="imgKaitouKigenDateTo_Calender" name="imgKaitouKigenDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <% If apblnIsShiire Then %>
        <tr>
            <td class="cell_header">
              単価終了日一括置換
            </td>
            
            <td class="cell_field" colspan="3">
                <label for="blnTankaEndDayAllUpdate">
                    <input type="checkbox" id="blnTankaEndDayAllUpdate" value="1" />
                    単価変更無し一括回答の処理時に、単価終了日を一括で置換する
                </label>
            </td>
        </tr>
        <% End If %>
        <tr>
            <td class="cell_header">
                <span >
                    企業食材コード
                </span>
            </td>
            <td class="cell_field" colspan="3">
                <div id="idKigyoShokuzaiCodeText" class="left">
                    <input type="text" id="strKigyoShokuzaiCodeFrom" class="txtAlphabet" maxlength="13"
                     value="<% cwStr(apstrKigyoShokuzaiCodeFrom) %>" style="width:127px;" />
                </div>
                <div id="idKigyoShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strKigyoShokuzaiCode" class="txtCode" style="width:127px;"><% cwStr(apstrKigyoShokuzaiCode) %></textarea>
                    <input type="hidden" id="strKigyoShokuzaiCodeTemp" />
                    <span>　</span>
                </div>
                <div id="idKigyoShokuzaiCodeTextTo" class="left">
                　    ～　
                    <input type="text" id="strKigyoShokuzaiCodeTo" class="txtAlphabet" maxlength="13"
                     value="<% cwStr(apstrKigyoShokuzaiCodeTo) %>" style="width:127px;" disabled />
                </div>
                <div id="idKigyoShokuzaiCodeShiteiMethod" class="left">
                    <label for="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngKigyoShokuzaiCodeShiteiMethod"
                         id="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngKigyoShokuzaiCodeShiteiMethod"
                         id="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                         />複数指定
                    </label>
                    <label for="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        <input type="radio" name="lngKigyoShokuzaiCodeShiteiMethod"
                         id="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                         />前方一致
                    </label>
                    <label for="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngKigyoShokuzaiCodeShiteiMethod"
                         id="lngKigyoShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         <% cwStr(cfCompareToChecked(aplngKigyoShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                         />範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span >
                    企業食材名称
                </span>
            </td>
            <td class="cell_field" colspan="3">
                ＊
                <input type="text" id="strKigyoShokuzaiName" class="txtName" maxlength="50"
                 value="<% cwStr(apstrKigyoShokuzaiName) %>" />
                ＊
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
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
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
' 業者食材用
'--------------------------------------------------
%>
<form name="frmOpenTMF210" action="<%= LOAD_MAPPATH_2 %>/food/master/tmf210" target="WindowRegistTMF210" method="post">
    <input type="hidden" name="shoriMode" value="3">
    <input type="hidden" name="shokuzaiId">
    <input type="hidden" name="sessionId">
    <input type="hidden" name="workCreateDate">
    <input type="hidden" name="serverName">
    <input type="hidden" name="keyId">

    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------

If apblnIsShiire Then
    '企業検索レイヤー用
    Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)
Else
    '仕入先検索レイヤー用
    Call csCreateShiiresakiSearchLayerHtml_Param(True)
End If

End Sub

%>
