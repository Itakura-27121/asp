<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xblnSameShimebiFlg
    Dim xblnStaffKbnAllDisp
    xblnSameShimebiFlg  = False
    xblnStaffKbnAllDisp = False
    '従業員区分の表示制御
    If (aplngShimebi_Shain = 99 And aplngShimebi_PA = 99) Or (aplngGatsudoFlg_Shain = aplngGatsudoFlg_PA And aplngShimebi_Shain = aplngShimebi_PA) Then
        xblnSameShimebiFlg = True
    End If
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        If apblnIsTenpo Then
            If xblnSameShimebiFlg Then
                xblnStaffKbnAllDisp = True
            End If
        Else
            If apblnKigyoSelectDispFlg Or xblnSameShimebiFlg Then
                xblnStaffKbnAllDisp = True
            End If
        End If
    Else
        If aplngFcTenpoConfig = 0 Or xblnSameShimebiFlg Then
            xblnStaffKbnAllDisp = True    
        End If
    End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
    <table width="100%">
    <tr><td>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" width="*">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            対象月度
        </td>
        <td class="cell_field" colspan="3">
            <select id="dateGatsudo_Y" >
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrGatsudo_Shain), NULL) %>
            </select>年
            <select id="dateGatsudo_M" >
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrGatsudo_Shain), NULL) %>
            </select>月度

        </td>
    </tr>
    <% If apblnKigyoSelectDispFlg Then %>
    <tr>
        <td class="cell_header" width="120px">
            企業<% cwStr(cfIIf(aplngFcMode = G_CON_FC_MODE_SEE,"（Ｒ）","（Ｅ）")) %>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngKigyo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="<% cwStr(aplngKigyoSelectKbn) %>">
            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">            
        </td>
    </tr>
    <% End If %>
    <% If apblnIsTenpo Then %>
        <% Call csWriteHiddenHtml("lngTenpo", "", apstrTenpoIndex, agblnDebugMode) %>

    <% Else %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngTenpo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            <span class="BushoNarrowArea">
                <table>
                    <tr>
                        <td><img src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow" class="img_button"　width="30px" height="20px" style="display: none;"></td>
                    </tr>
                    <tr>
                        <td><img src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp" class="img_button"　width="30px" height="20px" style="display: none;"></td>
                    </tr>
                </table>
            </span>
            <span>部署名</span>
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngBusho" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="lngBusho_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngBusho_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngBusho_ValueType"     value="<% cwStr(G_CON_BUSHO_SELECT_VALUE_TYPE_CODE) %>">
            <% If aplngFcMode = G_CON_FC_MODE_SEE Then %>
            <input type="hidden" aspitignore="true" id="lngBusho_IdKigyoSelect" value="lngKigyo">
            <% End If %>
            <% If apblnOnlyKigyoBusho Then %>
            <input type="hidden" aspitignore="true" id="lngBusho_IdTenpoSelect" value="">
            <% Else %>
            <input type="hidden" aspitignore="true" id="lngBusho_IdTenpoSelect" value="lngTenpo">
            <% End If %>
            <input type="hidden" aspitignore="true" id="lngBusho_ShiborikomiKbn">
            <input type="hidden" aspitignore="true" id="lngBusho_IdBushoNarrowArea"       value ="idBushoNarrowArea">
            <input type="hidden" aspitignore="true" id="lngBusho_ImgNarrow"               value="imgNarrow">
            <input type="hidden" aspitignore="true" id="lngBusho_ImgAllDisp"              value="imgAllDisp">
            <input type="hidden" aspitignore="true" id="lngBusho_OnlyKigyoBusho"          value="<% = apblnOnlyKigyoBusho %>">
            <input type="hidden" aspitignore="true" id="lngBusho_FlagManageBusho"/>
            <span class="BushoNarrowArea" id ="idBushoNarrowArea">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            従業員区分
        </td>
        <td class="cell_field" colspan="3">
            <label for="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_SHAIN) %>">
                <input type="radio" name="rdoStaffKbn" id="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_SHAIN) %>" value="<% cwStr(P_CON_KBN_STAFF_SHAIN) %>" <% cwStr(cfIIf(xblnStaffKbnAllDisp,"","checked"))%>/>社員
            </label>
            <label for="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_PA) %>">
                <input type="radio" name="rdoStaffKbn" id="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_PA) %>" value="<% cwStr(P_CON_KBN_STAFF_PA) %>"/>PA
            </label>
            <% If xblnStaffKbnAllDisp Then %>
            <label for="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_ALL) %>">
                <input type="radio" name="rdoStaffKbn" id="rdoStaffKbn_<% cwStr(P_CON_KBN_STAFF_ALL) %>" value="<% cwStr(P_CON_KBN_STAFF_ALL) %>" checked/>全員
            </label>
            <% End If %>
        </td>
    </tr>
    <tr>
        <td id= "idSyainCd1" class="cell_header_search JugyoinSearchAreaOpener_Param" width="120px">
            従業員
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
            <%'従業員検索レイヤー用hidden項目 %>
            <input type="hidden" class="Id_Label"   value="lblStaffName">
            <input type="hidden" class="Id_Value"   value="lngStaffCode">
            <% If aplngFcMode = G_CON_FC_MODE_SEE Then %>
            <input type="hidden" class="Id_Kigyo"   value="lngKigyo">
            <% End If %>

            <input type="hidden" class="Id_Tenpo"   value="lngTenpo">
            <input type="hidden" class="Id_Busho"   value="lngBusho">
            <input type="hidden" class="LayerTop"   value="100">
            <input type="hidden" class="LayerLeft"  value="100">
        </td>
        <td id= "idSyainCd2" class="cell_field" colspan="3">
            <input type="text" id="lngStaffCode" name="lngStaffCode" class="txtNum8" maxlength="8"
             value="<% cwStr(aplngStaffCd) %>" />
            <label id="lblStaffName" name="lblStaffName" ></label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="100px">
            表示順
        </td>
        <td class="cell_field" width="*">
            <label for="rdoSortKbn_<% cwStr(P_CON_SORT_TENPO_BUSHO_STAFF) %>">
                <input type="radio" name="rdoSortKbn" id="rdoSortKbn_<% cwStr(P_CON_SORT_TENPO_BUSHO_STAFF) %>" value="<% cwStr(P_CON_SORT_TENPO_BUSHO_STAFF) %>"/><% cwStr(cfIIf(apblnIsTenpo,"部署、従業員","店舗、部署、従業員")) %>
            </label>
            <label for="rdoSortKbn_<% cwStr(P_CON_SORT_STAFF) %>">
                <input type="radio" name="rdoSortKbn" id="rdoSortKbn_<% cwStr(P_CON_SORT_STAFF) %>" value="<% cwStr(P_CON_SORT_STAFF) %>"/>従業員
            </label>
        </td>
    </tr>
    </table>
    </td></tr>
    <tr><td>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    </td></tr>
    </table>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrSystemDate) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

    <input type="hidden" id="idSearch_JyugyoinValueFieldId" value="lngStaffCode">
    <input type="hidden" id="idSearch_JyugyoinNameFieldId"  value="lblStaffName">
    <input type="hidden" id="idSearch_Jyugyoin_LayerTop"  value="10">
    <input type="hidden" id="idSearch_Jyugyoin_LayerLeft" value="10">

    <input type="hidden" id="idSelectKigyoName" name="strSelKigyoName"  value="" />
    <input type="hidden" id="idSelectTenpoName" name="strSelTenpoName" value="" />
    <input type="hidden" id="idSelectBushoName" name="strSelBushoName" value="" />

    <div id="divKintaiInfo">
        <% Call csWriteHiddenHtml("idGatsudoFlg_Shain", "", aplngGatsudoFlg_Shain, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idGatsudoFlg_PA", "", aplngGatsudoFlg_PA, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idShimebi_Shain", "", aplngShimebi_Shain, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idShimebi_PA", "", aplngShimebi_PA, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idGatsudo_Shain", "", apstrGatsudo_Shain, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idGatsudo_PA", "", apstrGatsudo_PA, agblnDebugMode) %>
        <% Call csWriteHiddenHtml("idKintaiLinkageFlg", "", apblnKintaiLinkageFlg, agblnDebugMode) %>
    </div>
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
' 勤怠基本マスタ変更履歴レイヤ
'--------------------------------------------------     
%>
<div id="divKintaiRirekiLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">勤怠基本マスタ変更履歴</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_KintaiRireki" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_KintaiRireki" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_KintaiRireki" style="margin-top: 10px;"></div>
</div>

<%
'--------------------------------------------------
' 従業員マスタ変更履歴レイヤ
'--------------------------------------------------
%>
<div id="divStaffRirekiLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">従業員マスタ変更履歴</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_StaffRireki" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_StaffRireki" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_StaffRireki" style="margin-top: 10px;"></div>
</div>

<%
'--------------------------------------------------
' 違算詳細レイヤ
'--------------------------------------------------
%>
<div id="divIsanLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div id="divIsanLayerTitle" class="divTitleBox3">違算詳細</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Isan" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Isan" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Isan" style="margin-top: 10px;">

    </div>
</div>

<%
'--------------------------------------------------
' 再計算実行履歴レイヤ
'--------------------------------------------------
%>
<div id="divReCalcRirekiLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">再計算実行履歴</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_ReCalcRireki" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_ReCalcRireki" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_ReCalcRireki" style="margin-top: 10px;">

    </div>
</div>

<%
'--------------------------------------------------
' マスタ変更履歴詳細レイヤ
'--------------------------------------------------     
%>
<div id="divRirekiDetailLayer" class="PopupWrapperSecond">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div id="divRirekiDetailLayerTitle" class="divTitleBox3">マスタ変更履歴詳細</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_RirekiDetail" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_RirekiDetail" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_RirekiDetail" style="margin-top: 10px;"></div>
</div>
<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call asCreateTenpoSearchLayerHtml_Param(True)
End If
'従業員検索レイヤ
If aplngFcMode = G_CON_FC_MODE_SEE Then
    Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "lngKigyo", apblnOnlyKigyoBusho)
Else
    Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "", apblnOnlyKigyoBusho)
End If

End Sub


%>
