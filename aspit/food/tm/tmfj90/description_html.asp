<!-- description_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Description()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Description()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    Dim xIdx
    Dim xSelectGyotai       '[M_在庫DL_検索条件_選択業態].[選択業態CD]
    Dim xSelectTenpo        '[M_在庫DL_検索条件_選択店舗].[選択店舗CD]

    
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmDescription" name="frmDescription">
<div id="divDescription" class="divKensakuJyoken" style="height:auto; width:820px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px">
        <col width="120px">
        <col width="100px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" colspan="1">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td class="cell_header">
            設定単位
        </td>
        <td class="cell_field" colspan="1">
            <input type="checkbox" id="chkKigyoKyotsu" name="nameUnit" value="1" <%=cfCompareToChecked(apintDefaultKigyoKyotsu,1)%>/>
            <label for="chkKigyoKyotsu">企業共通</label>&emsp; 
            <input type="checkbox" id="chkGyotaiKyotsu" name="nameUnit" value="1" <%=cfCompareToChecked(apintDefaultGyotaiKyotsu,1)%>/>
            <label for="chkGyotaiKyotsu">業態共通</label>&emsp; 
            <input type="checkbox" id="chkTenpoKobetsu" name="nameUnit" value="1" <%=cfCompareToChecked(apintDefaultTenpoKobetsu,1)%>/>
            <label for="chkTenpoKobetsu">店舗個別</label>&emsp; 
        </td>
    </tr>
    <tr>
        <td class="cell_header_search GyotaiSearchAreaOpener">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="idGyotaiSelector" name="selGyotai" class="sel_100per">
            </select>
            <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = xSelectGyotai %>">
            <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
            <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="">
        </td>
    </tr>
    <% If apblnIsTenpo Then %>
    <tr>
        <td class="cell_header">
            店舗名
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            通常、店舗ログイン時は店舗セレクトを使用しない
        </td>
    </tr>
    <% Else %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="intTenpo" name="selTenpo" class="sel_100per" size="5" multiple="multiple">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" id="intTenpo_IdGyotaiSelect" value="idGyotaiSelector">
            <input type="hidden" id="intTenpo_Name" value="">
            <input type="hidden" id="intTenpo_Num" value="">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header">
            設定
        </td>
        <td class="cell_field" colspan="3">
            <div id="intSetupRadio" class="left">
                <label for="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_FINISHED) %>">
                    <input type="radio" name="intSetupRadio"
                     id="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_FINISHED) %>"
                     value="<% cwStr(P_CON_SETUP_RADIO_FINISHED) %>"
                     
                     /><%cwStr(P_CON_SETUP_RADIONAME_FINISHED)%>
                </label>
                <label for="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_NOTSET) %>">
                    <input type="radio" name="intSetupRadio"
                     id="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_NOTSET) %>"
                     value="<% cwStr(P_CON_SETUP_RADIO_NOTSET) %>"
                     
                     /><%cwStr(P_CON_SETUP_RADIONAME_NOTSET)%>
                </label>
                <label for="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_ALL) %>">
                    <input type="radio" name="intSetupRadio"
                     id="intSetupRadio_<% cwStr(P_CON_SETUP_RADIO_ALL) %>"
                     value="<% cwStr(P_CON_SETUP_RADIO_ALL) %>"
                     checked
                     /><%cwStr(P_CON_SETUP_RADIONAME_ALL)%>
                </label>
            </div>
        </td>
    </tr>
    </table>
    <div style="width: 100%; text-align: right;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmDescription" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    
    <%'検索条件保持用hidden項目 検索ボタン実行時のみ上書きし、ページネーションでは上書しない（上書き処理はJSのCALL時） %>
    <input type="hidden" id="hidKigyoKyotsu" value="<%cwStr(apbolCheckKigyoKyotsu)%>" />
    <input type="hidden" id="hidGyotaiKyotsu" value="<%cwStr(apbolCheckGyotaiKyotsu)%>" />
    <input type="hidden" id="hidTenpoKobetsu" value="<%cwStr(apbolCheckTenpoKobetsu)%>" />
    <input type="hidden" id="hidGyotaiSelector" value="<%cwStr(apstrSelectedGyotai)%>" />
    <input type="hidden" id="hidTenpo" value="<%cwStr(apstrSelectedTenpo)%>" />
    <input type="hidden" id="hidGyotaiSelectorName" value="<%cwStr(apstrSelectedGyotaiName)%>" />
    <input type="hidden" id="hidTenpoName" value="<%cwStr(apstrSelectedTenpoName)%>" />
    <input type="hidden" id="hidSetupRadio" value="<%cwStr(apintSetupRadio)%>" />
    
    <%'データ登録（新規、複写、更新）表示用hidden項目。 %>
    <input type="hidden" id="hidRegistMode" value="<%cwStr(P_CON_REGIST_MODE_NEW)%>" />
    <input type="hidden" id="hidSelectedGyotai" value="<%cwStr(apSelectedGyotai)%>" />
    <input type="hidden" id="hidSelectedGyotaiName" value="<%cwStr(apSelectedGyotaiName)%>" />
    <input type="hidden" id="hidSelectedTenpo" value="<%cwStr(apSelectedTenpo)%>" />
    <input type="hidden" id="hidSelectedTenpoName" value="<%cwStr(apSelectedTenpoName)%>" />
    <input type="hidden" id="hidFromChangePatternAtCopyAndUpdate" value="0" />

    <%'メニュー検索用hidden項目。 %>
    <input type="hidden" id="hidSearchMenuCode" value="" />
    <input type="hidden" id="hidSearchMenuMode" value="<% = P_CON_SEARCH_MENU_MODE_BUTTON %>" />
    <input type="hidden" id="hidSelectedIndex" value="" />
    <input type="hidden" id="hidInputMenuCode" value="" />
    
</div>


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
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_DescriptionInsertLayer()

'--------------------------------------------------
' メニュー検索レイヤ
'--------------------------------------------------
Call asCreateHtml_MenuSearchLayer()

'--------------------------------------------------
' 業態検索レイヤ（独自）
'--------------------------------------------------
Call asCreateHtml_UniqueSearchLayerSecond()

'--------------------------------------------------
' 店舗検索レイヤ（独自）
'--------------------------------------------------
Call asCreateHtml_UniqueSearchLayerSecond()
%> 



</form>

<%

'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
    '業態検索レイヤ
    Call csCreateGyotaiSearchLayerHtml_Param(False)
End If

End Sub

%>

<%

Sub asCreateHtml_DescriptionInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionInsertLayer()
'*  機能概要    : 新規登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper" style="width:1100px" >
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left" id="idTitle_PopupSecond">明細グループ詳細設定</div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">

        <div id="divDescriptionCreateData" style="width:100%">
        <%'データ表示個所（Ajaxの結果をここに放り込む）%>
        </div>
    
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" id= "idInsert_Insert" name="imgInsert_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" id= "idDelete_Insert" name="imgDelete_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="削除" title="削除" />
        </div>
    </div>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_MenuSearchLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuSearchLayer()
'*  機能概要    : メニュー検索レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<div id="divMenuSearchLayer" class="PopupWrapper" style="width:797px" >
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left" id="idTitle_PopupSecond">メニュー選択</div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Search" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Search" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_MenuSearch" style="margin-top: 10px;">

        <div id="divMenuSearch_Search" style="width:100%">
        <%'検索条件表示個所%>
        <%
        Dim xIdx    'SELECTBOXのループ用Idx
        %>

        <table width="750px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center">
                検索条件
            </td>
        </tr>
        </table>
        </br>
        <table width="750px" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="100px">
            <col width="250px">
            <col width="100px">
            <col width="280px">
        </colgroup>
        <tr>
            <td class="cell_header">
                表示件数
            </td>
            <td class="cell_field"  colspan="3">
                <select id="idMenuSearch_SelDisplayCount" onfocus="this.prevValue=this.value;" >
                <% For xIdx = 0 To UBound(aparrMenuSearchMaxCount) %>
                    <option value="<% cwStr(aparrMenuSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(10, aparrMenuSearchMaxCount(xIdx))) %>><% cwStr(aparrMenuSearchMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
                <input type="hidden" id="idMenuSearch_SelDisplayCount_hidden" value="apintMenuSearch_SelDisplayCount" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                ﾒﾆｭｰｺｰﾄﾞ
            </td>
            <td class="cell_field"  colspan="3" >
                <input type="text" id="idMenuSearch_MenuCodeFrom" value="" style="width:120px; ime-mode: disabled; display:inline; " maxlength="14" />
                <textarea id="idMenuSearch_MenuCodeMulti" name="nameMenuSearch_MenuCodeMulti" style="ime-mode: disabled; display:none; width:120px;" rows="3" cols="16"></textarea>
                ～
                <input type="text" id="idMenuSearch_MenuCodeTo" value="" style="width:120px; ime-mode: disabled; display:inline;" maxlength="14" disabled />
                
                <input type="radio" name="nameMenuSearch_SearchMode" id="idMenuSearch_SearchMode_0" value="<% =P_CON_SEARCH_MODE_FROM %>"
                  onclick="asChangeMenucodeRadio()" checked
                />
                <label for="idMenuSearch_SearchMode_0">
                値指定
                </label>
                &nbsp;
                <input type="radio" name="nameMenuSearch_SearchMode" id="idMenuSearch_SearchMode_1" value="<% =P_CON_SEARCH_MODE_MULTI %>"
                  onclick="asChangeMenucodeRadio()"
                />
                <label for="idMenuSearch_SearchMode_1">
                複数指定
                </label>
                &nbsp;
                <input type="radio" name="nameMenuSearch_SearchMode" id="idMenuSearch_SearchMode_2" value="<% =P_CON_SEARCH_MODE_MATCHLEFT %>"
                  onclick="asChangeMenucodeRadio()"
                />
                <label for="idMenuSearch_SearchMode_2">
                前方一致
                </label>
                &nbsp;
                <input type="radio" name="nameMenuSearch_SearchMode" id="idMenuSearch_SearchMode_3" value="<% =P_CON_SEARCH_MODE_SCOPE %>"
                  onclick="asChangeMenucodeRadio()"
                />
                <label for="idMenuSearch_SearchMode_3">
                範囲指定
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                ﾒﾆｭｰ名称
            </td>
            <td class="cell_field">
                ＊
                <input type="text" id="idMenuSearch_MenuName" value="" style="width:200px;" maxlength="50" size="60px"  />
                ＊
            </td>
            <td class="cell_header">
                対象日
            </td>
            <td class="cell_field">
                <%
                    Dim apstrWorkCreateDate
                    apstrWorkCreateDate = cfSetDatetime()
                    Dim xDisplayFromDay_Y
                    Dim xDisplayFromDay_M
                    Dim xDisplayFromDay_D
                    Dim xDisplayFromDay_W
                    xDisplayFromDay_W = "　　"
                    xDisplayFromDay_Y = Mid(apstrWorkCreateDate, 1, 4)
                    xDisplayFromDay_M = Mid(apstrWorkCreateDate, 6, 2)
                    xDisplayFromDay_D = Mid(apstrWorkCreateDate, 9, 2)
                    xDisplayFromDay_W = "(" & WeekdayName(Weekday(apstrWorkCreateDate), True) & ")"
                    
                %>
                <select id="idMenuSearch_TargetDay_Y" aspitdate="true" class="selnum4" onclick="afGetMenuSearchYoubi();">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, xDisplayFromDay_Y, "") %>
                </select>年
                <select id="idMenuSearch_TargetDay_M" aspitdate="true" class="selnum2" onclick="afGetMenuSearchYoubi();">
                    <% Call csMakeNumberList(1, 12, 2, xDisplayFromDay_M, "") %>
                </select>月
                <select id="idMenuSearch_TargetDay_D" aspitdate="true" class="selnum2" onclick="afGetMenuSearchYoubi();">
                    <% Call csMakeNumberList(1, 31, 2, xDisplayFromDay_D, "") %>
                </select>日
                <span id="idMenuSearch_TargetDay_W"><% cwStr(xDisplayFromDay_W) %></span>
                <img name="idMenuSearch_TargetDay_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" onclick="asMenuDateClick()"/>
            </td>
        </tr>
        </table>
        
        </br>
        <img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
         onclick="asMenuSearch_Search(0);" />	
        <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button" 
        onclick="asMenuSearch_Clear();" />
        
        <input type="hidden" id="hidMenuSearchLayerResult"      value="0" />
        <input type="hidden" id="hidMenuSearchLayerLineCount"   value="10" />

        <%' 検索条件保持用のhidden %>
        <input type="hidden" id="hidMenuSearchCondition_CodeFrom"     value="" />
        <input type="hidden" id="hidMenuSearchCondition_CodeTo"       value="" />
        <input type="hidden" id="hidMenuSearchCondition_CodeMulti"    value="" />
        <input type="hidden" id="hidMenuSearchCondition_SearchMode_0" value="" />
        <input type="hidden" id="hidMenuSearchCondition_SearchMode_1" value="" />
        <input type="hidden" id="hidMenuSearchCondition_SearchMode_2" value="" />
        <input type="hidden" id="hidMenuSearchCondition_SearchMode_3" value="" />
        <input type="hidden" id="hidMenuSearchCondition_Name"         value="" />
        
        </div>
        
        </br>
        <%'レイヤ用メッセージ領域'%>
        <div id="idMessageBlock_Menu" class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
            <div id="spanMessage_Menu" class="forMessage" style="text-align:center;"></div>
        </div>
        
        <div id="divMenuSearch_Result" style="width:100%">
        <%'検索結果表示個所%>
        </div>
    
    </div>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_UniqueSearchLayerSecond()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UniqueSearchLayerSecond()
'*  機能概要    : 業態、店舗の独自レイヤ（二重レイヤ用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<div id="divUniqueSearchLayerSecond" class="PopupWrapperSecond common_search_background" style="width:400px; " >
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
    
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left" id="idTitle_PopupSecondGyotai">業態検索</div>
        <div class="left" id="idTitle_PopupSecondTenpo">店舗検索</div>
    </div>

    <%'レイヤメイン領域'%>

        <div id="divSub_UniqueSearchSecond_Condition" style="width:100%">
        <%'検索条件表示個所%>
            <div id="divUniqueSearchSecond" class="clearfix">
                <table style="width:100%; ">
                <colgroup>
                    <col width="80px">
                    <col width="*">
                </colgroup>
                <tr>
                    <td colspan="2" class="common_search_cell_header" id="idSubTitle_PopupSecond">業態検索</td>
                </tr>
                <tr>
                    <td class="common_search_cell_header">
                        表示件数
                    </td>
                    <td class="common_search_cell_field">
                        <select id="idUniqueSearchSecond_selDispMaxCnt" class="selNum2">
                            <option value="5">5</option>
                            <option value="10" selected>10</option>
                            <option value="15">15</option>
                            <option value="20">20</option>
                            <option value="25">25</option>
                        </select>件
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header">
                        コード
                    </td>
                    <td class="common_search_cell_field">
                        <input type="text" id="idUniqueSearchSecond_txtCodeFrom" maxlength="4" class="txtNum4">
                        ～
                        <input type="text" id="idUniqueSearchSecond_txtCodeTo" maxlength="4" class="txtNum4">
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header">
                        名称
                    </td>
                    <td class="common_search_cell_field">
                        ＊<input type="text" id="idUniqueSearcSecond_txtName" maxlength="30" style="width:200px;">＊
                    </td>
                </tr>
                </table>
            </div>
        </div>

        <%'レイヤ用メッセージ領域'%>
        <div id="idMessageBlock_Second" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
            <div id="spanMessage_Second" class="forMessage"></div>
        </div>
        
        <div id="divSub_UniqueSearchSecond_Result" style="width:100%; margin-top:10px;">
        <%'検索結果表示個所%>
        </div>
        
        <%'コマンドボタン部%>
        <div id="idUniqueSearchAreaSecond_CommandWrapper" style="width:100%; margin-top:10px;">
            <table width="100%">
            <tr>
                <td width="50%" align="center">
                    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idUniqueSearchSecond_btnClear" alt="クリア" title="クリア" onclick="asClear_UniqueSearchLayerSecond();" />
                </td>
                <td width="50%" align="center">
                    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idUniqueSearchSecond_btnSearch" alt="検索" title="検索" onclick="asSearch_UniqueSearchLayerSecond();" />
                </td>
            </tr>
            </table>
        </div>
        
        
        <%'hidden領域%>
        <%'業態、店舗のいずれを選択か保持%>
        <input type="hidden" id="hidUniqueSerchTypeGyotaiTenpo"      value="<% = P_CON_SEARCH_MODE_TENPO%>" />
        <%'検索条件を保持%>
        <input type="hidden" id="hidUniqueSerchMaxCount"     value="" />
        <input type="hidden" id="hidUniqueSerchCodeFrom"     value="" />
        <input type="hidden" id="hidUniqueSerchCodeTo"       value="" />
        <input type="hidden" id="hidUniqueSerchName"         value="" />
</div>

<%
End Sub
%>
