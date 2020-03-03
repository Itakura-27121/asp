<!-- meisai_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.1.28  項目説明追加、企業未承認の初期値変更 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 19.10.25 No.19_035  ios12,android9対応(s-978) 最終更新日と基準日の「年」セレクトについて幅指定を削除 by 小川
'*              : Rev 20.1.20  No.19_035 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
    Dim xIdx
    Dim apstrYear
    Dim apstrMonth
    Dim apstrDay
    Dim aplngIdx
    
    apstrYear       = Year(apstrStartUpDateTime)
    apstrMonth      = Month(apstrStartUpDateTime)
    apstrDay        = Day(apstrStartUpDateTime)
%>

<% If apblnConst_DebugMode = true Then%>

▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:600px; padding:10px;">
    <table>
    <colgroup>
        <col width="90px" />
        <col width="120px" />
        <col width="100px" />
        <col width="200px" />
    </colgroup>
    <tr>
        <td>利用者区分</td>
        <td>
            <% = afGetComTypeConstName() %>
        </td>
        <td>ログオン企業CD</td>
        <td>
            <% = aplngLogonKigyoCd %>
        </td>
    </tr>
    <tr>
        <td>FC区分</td>
        <td>
            <% = afGetFcModeName() %>
        </td>
        <td>ログオンユーザ</td>
        <td>
            <% = apstrLogonUserId %>
        </td>
    </tr>
    </table>
</div>

<% End If %>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:880px">
<form name="frmJyoken" id="idFrmJyoken" action="../tmf260/default.asp" method="POST" target="_self" onsubmit="return false">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="18%">
        <col width="*">
    </colgroup>
    <tr>
        <td class="common_search_cell_header" colspan="2" style="text-align: center">
            表示条件
        </td>
    </tr>
    <tr>
        <td class="common_search_cell_header">
            表示件数
        </td>
        <td class="cell_field">
            <select name="selList" id="idselList" style="width:50px;">
                <option value="5">5</option>
                <option value="10">10</option>
                <option value="15" selected>15</option>
                <option value="20">20</option>
                <option value="25">25</option>
                <option value="50">50</option>
                <option value="100">100</option>
            </select>
            &nbsp&nbsp 件
        </td>
    </tr>
    <tr>
        <td class="common_search_cell_header">
            表示順
        </td>
        <td class="cell_field">
            <input type="checkbox" name="chkOrder_Priority" id="chkOrder_Priority" value="1" checked><label for="chkOrder_Priority">&nbsp;優先順位順に表示する</label>
            &nbsp;&nbsp;&nbsp;
            <input type="radio" name="rdoOrder" id="rdoOrder_<%=P_CON_ORDER_CD %>" value="<%=P_CON_ORDER_CD %>" checked><label for="rdoOrder_<%=P_CON_ORDER_CD %>">大分類コード,中分類コード,食材コード</label>
            <input type="radio" name="rdoOrder" id="rdoOeder_<%=P_CON_ORDER_NAME %>" value="<%=P_CON_ORDER_NAME %>"><label for="rdoOeder_<%=P_CON_ORDER_NAME %>">食材カナ名称</label>
        </td>
    </tr>
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
    <colgroup>
        <col width="18%">
        <col width="*">
    </colgroup>
    <tr>
        <td class="common_search_cell_header" colspan="2" style="text-align: center">
            発注分類設定条件
        </td>
    </tr>
    
    <%'■ログインユーザが「仕入先」の場合 %>
    <% If apstrComType = CON_SIIRE Then %>
        <tr>
            <% If apstrComType = CON_SIIRE Then %>
                <td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
            <% Else %>
                <td class="cell_header_search KigyoSearchAreaOpener" nowrap>
            <% End If %>
                企業名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idKigyoSelector" name="selKigyo" style="width:300px">
                </select>
                <input type="hidden" id="idKigyoSelector_InitValue"     value="<% = 0 %>">
                <input type="hidden" id="idKigyoSelector_FlagNoSelect"  value="0">
                <input type="hidden" id="idKigyoSelector_ValueType"     value="0">
            </td>
        </tr>
    <% End If %>
    
    <%'■ログインユーザが「店舗」以外の場合 %>
    <% If Not apstrComType = CON_TENPO Then %>
        <tr>
            <td class="common_search_cell_header" >
                発注分類設定単位
            </td>
            <td class="cell_field">
                <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_GYOTAI %>" value="<%=P_CON_UNIT_GYOTAI %>" checked>
                    <label for="rdoUnit_<%=P_CON_UNIT_GYOTAI %>">業態</label>
                <input type="radio" name="rdoUnit" id="rdoUnit_<%=P_CON_UNIT_TENPO %>" value="<%=P_CON_UNIT_TENPO %>">
                    <label for="rdoUnit_<%=P_CON_UNIT_TENPO %>">店舗</label>
            </td>
        </tr>
        
        <%'設定単位＝"業態" %>
        <tr id="id_cell_Gyotai">
            <td class="common_search_cell_header GyotaiSearchAreaOpener" nowrap>
                業態名
                <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idGyotaiSelector" name="selGyotai" style="width:250px">
                </select>
                <input type="hidden" id="idGyotaiSelector_InitValue"          value="<% = 0 %>">
                <input type="hidden" id="idGyotaiSelector_FlagNoSelect"       value="0">
                <input type="hidden" id="idGyotaiSelector_IdKigyoSelect"    value="idKigyoSelector">
                <%'■ログインユーザが「仕入先」以外の場合 %>
                <% If Not apstrComType = CON_SIIRE Then %>
                    <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
                <%'■ログインユーザが「仕入先」の場合%>
                <% Else %>
                    <input type="hidden" id="idGyotaiSelector_ValueType" value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
                <%End If %>
            </td>
        </tr>
        
        
        <%'設定単位＝"店舗" %>
        <tr id="id_cell_Tenpo" style="display:none;">
            <% If apstrComType = CON_SIIRE Then %>
                <td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
            <% Else %>
                <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
            <% End If %>
                店舗名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idTenpoSelector" name="selTenpo" style="width:250px">
                </select>
                <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
                <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
                <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
                <%'■ログインユーザが「仕入先」以外の場合 %>
                <% If Not apstrComType = CON_SIIRE Then %>
                    <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                <%'■ログインユーザが「仕入先」の場合%>
                <% Else %>
                    <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
                <%End If %>
            </td>
        </tr>
        
    <%'■ログインユーザが「店舗」の場合 %>
    <% Else %>
        <tr>
            <td class="common_search_cell_header" >
                店舗名
            </td>
            <td class="cell_field">
                <label><%= Session("wk_BrcName") %></label>
            </td>
        </tr>
    <% End If %>
    
    <%'発注分類(業態) %>
    <tr id="idHacchuBunrui_Gyotai">
        <td class="common_search_cell_header">
            発注分類
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idHacchuBunruiGyotaiSelector" name="selHacchuBunrui" style="width:250px">
            </select>
            <input type="hidden" id="idHacchuBunruiGyotaiSelector_InitValue"     value="<% = 0 %>">
            <input type="hidden" id="idHacchuBunruiGyotaiSelector_FlagNoSelect"  value="0">
            <input type="hidden" id="idHacchuBunruiGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idHacchuBunruiGyotaiSelector_IdGyotaiSelect"value="idGyotaiSelector">
            <%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuBunruiGyotaiSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuBunruiGyotaiSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>
            <span id="idUseTime_Gyotai">
                <label>利用期間：</label>
                <label id="idPeriod_Gyotai_From"></label>
                <label id="idKikan_Gyotai"></label>
                <label id="idPeriod_Gyotai_To"></label>
            </span>
        </td>
    </tr>
    <%'発注分類(店舗) %>
    <tr id="idHacchuBunrui_Tenpo" style="display:none;">
        <td class="common_search_cell_header">
            発注分類
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idHacchuBunruiTenpoSelector" name="selHacchuBunrui" style="width:250px">
            </select>
            <input type="hidden" id="idHacchuBunruiTenpoSelector_InitValue"     value="<% = 0 %>">
            <input type="hidden" id="idHacchuBunruiTenpoSelector_FlagNoSelect"  value="0">
            <input type="hidden" id="idHacchuBunruiTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idHacchuBunruiTenpoSelector_IdTenpoSelect" value="idTenpoSelector">
            <%'■ログインユーザが「仕入先」以外の場合 %>
            <% If Not apstrComType = CON_SIIRE Then %>
                <input type="hidden" id="idHacchuBunruiTenpoSelector_ValueType" value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%'■ログインユーザが「仕入先」の場合%>
            <% Else %>
                <input type="hidden" id="idHacchuBunruiTenpoSelector_ValueType" value="<% = G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
            <%End If %>
            <span id="idUseTime_Tenpo">
                <label>利用期間：</label>
                <label id="idPeriod_Tenpo_From"></label>
                <label id="idKikan_Tenpo"></label>
                <label id="idPeriod_Tenpo_To"></label>
            </span>
        </td>
    </tr>
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px">
    <colgroup>
        <col width="18%">
        <col width="*">
        <col width="18%">
        <col width="*">
    </colgroup>
    <tr>
        <td class="common_search_cell_header" colspan="4" style="text-align: center">
            食材検索条件
        </td>
    </tr>
    
    <tr>
        <td class="common_search_cell_header">
            大分類名
            <input type="hidden" class="Id_SelectBox" value="idDaiBunruiSelector" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" id="idDaiBunruiSelector_InitValue"     value="<% = 0 %>">
            <input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"  value="1">
            <input type="hidden" id="idDaiBunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
        </td>
        
        <td class="common_search_cell_header">
            中分類名
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" id="idChuBunruiSelector_InitValue"     value="<% = 0 %>">
            <input type="hidden" id="idChuBunruiSelector_FlagNoSelect"  value="1">
            <input type="hidden" id="idChuBunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idChuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
            <input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"   value="idDaiBunruiSelector">
        </td>
    </tr>
    
    <!----------------------------------------------------------------------------------------------------------------->
    <%'■ログインユーザが「仕入先」以外の場合 %>
    <% If Not apstrComType = CON_SIIRE Then %>
        <!--店舗を選択した場合、店舗セレクトボックスと連動-->
        <tr id="idSelectShiire_Tenpo" >
            <td class="cell_header_search ShiiresakiSearchAreaOpener">
                仕入先名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector_Tenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <select id="idShiiresakiSelector_Tenpo" name="selShiiresaki" class="sel_100per" size="5" multiple onchange="asChangeShiiresaki();">
                </select>
                <input type="hidden" id="idShiiresakiSelector_Tenpo_InitValue"     value="<% = 0 %>">
                <input type="hidden" id="idShiiresakiSelector_Tenpo_FlagNoSelect"  value="1">
                <input type="hidden" id="idShiiresakiSelector_Tenpo_ValueType"     value="2">
                <input type="hidden" id="idShiiresakiSelector_Tenpo_IdKigyoSelect" value="idKigyoSelector">
                <input type="hidden" id="idShiiresakiSelector_Tenpo_IdTenpoSelect" value="idTenpoSelector">
                <input type="hidden" id="idShiiresakiSelector_Tenpo_FlagKeepSelected" value="0">
                <input type="hidden" id="idShiiresakiAllSelector_Tenpo_FlagRefineOnlyKigyo" value="1">
            </td>
        </tr>
        
        <!--業態を選択した場合、連動するセレクトボックス無し-->
        <tr id="idSelectShiire_Gyotai" style="display:none;">
            <td class="cell_header_search ShiiresakiSearchAreaOpener">
                仕入先名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector_Gyotai" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <select id="idShiiresakiSelector_Gyotai" name="selShiiresaki_Gyotai" class="sel_100per" size="5" multiple onchange="asChangeShiiresaki();">
                </select>
                <input type="hidden" id="idShiiresakiSelector_Gyotai_InitValue"     value="<% = 0 %>">
                <input type="hidden" id="idShiiresakiSelector_Gyotai_FlagNoSelect"  value="1">
                <input type="hidden" id="idShiiresakiSelector_Gyotai_ValueType"     value="2">
                <input type="hidden" id="idShiiresakiSelector_Gyotai_IdKigyoSelect" value="idKigyoSelector">
                <input type="hidden" id="idShiiresakiSelector_Gyotai_FlagKeepSelected" value="0">
                <input type="hidden" id="idShiiresakiAllSelector_Gyotai_FlagRefineOnlyKigyo" value="1">
            </td>
        </tr>
    <%End If %>
    <!----------------------------------------------------------------------------------------------------------------->
    
    <tr>
        <td class="common_search_cell_header">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBKoushinbi')">最終更新日</span>
        </td>
        <td class="cell_field" colspan="3">
            <%'IE以外の場合はflexが有効、IEの場合はfloatが有効 (Chrome時の要素上寄せを防ぐ) %>
            <div style="display:flex;justify-content:space-between;align-items:center;">
                <div class="left">
                    <!-- 年 -->
                    <%'管理者 %>
                    <% If apstrComType_sub = CON_ASPIT Then %>
                        <input type="text" id="idLastUpdateYear" name="selLastUpdateYear" value='<%=apstrYear%>' onchange="afGetYoubi_U();"
                         style="text-align:right; width:38px; ime-mode: disabled; vertical-align:middle;" maxlength="4"
                         /> 年
                    <% Else %>
                
                    <%'管理者以外 %>
                        <select id="idLastUpdateYear" name="selLastUpdateYear" onchange="afGetYoubi_U();">
                            <option value="0"></option>
                            <% Call csMakeNumberListStep(apstrYear - 2, apstrYear, 1, 4, Cstr(apstrYear), Null, false) %>
                        </select> 年
                    <% End If %>
                
                    <!--月-->
                    <select id="idLastUpdateMonth" name="selLastUpdateMonth" class="selNum2" onchange="afGetYoubi_U();">
                        <option value="0"></option>
                        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth, 2), Null, false) %>
                    </select> 月
                
                    <!--日-->
                    <select id="idLastUpdateDay" name="selLastUpdateDay" class="selNum2" onchange="afGetYoubi_U();">
                        <option value="0"></option>
                        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay, 2), Null, false) %>
                    </select> 日
                
                    <!--曜日-->
                    <font id="idLastUpdateYoubi"></font>&nbsp;
                
                    <!-- カレンダー -->
                    <img id="idCalenderLastUpdate" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
                     onclick="csSetCalender('idLastUpdateYear', 'idLastUpdateMonth', 'idLastUpdateDay', '最終更新日', '', afGetYoubi_U, '<%= Cint(apstrYear) - 1 %>','<%= Cint(apstrYear)%>', 200, 100);">
                </div>
                <div class="right">
                    <input type="button" value="指定無し" style="cursor: pointer;" name=btnSearchblank onclick="asClearLastUpdateDate();">
                </div>
            </div>
        </td>
    </tr>
    
    <tr>
        <td class="common_search_cell_header">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBKijunbi')">基準日</span>
        </td>
        <td class="cell_field" colspan="3">
        <div class="left">
            <!-- 年 -->
            <%'管理者 %>
            <% If apstrComType_sub = CON_ASPIT Then %>
                <input type="text" id="idRecordYear" name="selRecordYear" value='<%=apstrYear%>' onchange="afGetYoubi_R();"
                 style="text-align:right; width:38px; ime-mode: disabled; vertical-align:middle;" maxlength="4"
                 /> 年
            <% Else %>
            
            <%'管理者以外 %>
            <select id="idRecordYear" name="selRecordYear" onchange="afGetYoubi_R();">
            <% Call csMakeNumberListStep(apstrYear - 2, apstrYear + 2, 1, 4, Cstr(apstrYear), Null, false) %>
            </select> 年
            <% End If %>
            
            <!--月-->
            <select id="idRecordMonth" name="selRecordMonth" class="selNum2" onchange="afGetYoubi_R();">
                <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth, 2), Null, false) %>
            </select> 月
            
            <!--日-->
            <select id="idRecordDay" name="idRecordDay" class="selNum2" onchange="afGetYoubi_R();">
                <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay, 2), Null, false) %>
            </select> 日
            
            <!--曜日-->
            <font id="idRecordYoubi"></font>&nbsp;
            
            <!-- カレンダー -->
            <img id="idCalenderRecord" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
             onclick="csSetCalender('idRecordYear', 'idRecordMonth', 'idRecordDay', '基準日', '', afGetYoubi_R, '<%= apstrYear - 2%>', '<%= apstrYear + 1%>', 200, 100);">
        </div>
        </td>
    </tr>
    <tr>
        <td class="common_search_cell_header">
            <label>取扱食材</label>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="rdoFood" id="rdoFood_<%=P_CON_FOOD_NOW %>" value="<%=P_CON_FOOD_NOW %>" checked>
                <label for="rdoFood_<%=P_CON_FOOD_NOW %>">取引中</label>
            <input type="radio" name="rdoFood" id="rdoFood_<%=P_CON_FOOD_ALL %>" value="<%=P_CON_FOOD_ALL %>">
                <label for="rdoFood_<%=P_CON_FOOD_ALL %>">全て</label>
            <input type="radio" name="rdoFood" id="rdoFood_<%=P_CON_FOOD_FIN %>" value="<%=P_CON_FOOD_FIN %>">
                <label for="rdoFood_<%=P_CON_FOOD_FIN %>">取引終了</label>
        </td>
    </tr>
    <tr>
        <td class="common_search_cell_header">
            <label>食材コード</label>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <textarea name="FoodCode" id="idFoodCode_Multi" rows="3" style="display:none; width:140px; ime-mode:disabled;"></textarea>
            <input type="hidden" id="hidFoodCode_Multi" value="">
            
            <input type="text" id="idFoodCode_From" name="FoodCode_From" style="width:171px; ime-mode:disabled;" Maxlength=13>
            <label>～</label>
            <input type="text" id="idFoodCode_To" name="FoodCode_To" style="width:171px; ime-mode:disabled;" Maxlength=13>
            
            <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_VALUE %>" value="<%=P_CON_FOODRANGE_VALUE %>" checked>
                <label for="rdoFoodRange_<%=P_CON_FOODRANGE_VALUE %>">値指定</label>
            <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_MULTI %>" value="<%=P_CON_FOODRANGE_MULTI %>">
                <label for="rdoFoodRange_<%=P_CON_FOODRANGE_MULTI %>">複数指定</label>
            <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_FRONTMATCH %>" value="<%=P_CON_FOODRANGE_FRONTMATCH %>">
                <label for="rdoFoodRange_<%=P_CON_FOODRANGE_FRONTMATCH %>">前方一致</label>
            <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_FANGE %>" value="<%=P_CON_FOODRANGE_FANGE %>">
                <label for="rdoFoodRange_<%=P_CON_FOODRANGE_FANGE %>">範囲指定</label>
        </td>
    </tr>
    <tr>
        <td class="common_search_cell_header">
            <label>食材名</label>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <label>&nbsp＊&nbsp</label>
            <input type="text" id="idFoodName" name="FoodName" style="width:340px" Maxlength=50>
            <label>&nbsp＊&nbsp</label>
        </td>
    </tr>
    
    <% If apblnGyomuShowFlg = True Then %>
    <tr>
        <td class="common_search_cell_header">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBTouroku')">登録状況</span>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_ALL %>" value="<%=P_CON_STATUS_ALL %>" checked>
                <label for="rdoStatus_<%=P_CON_STATUS_ALL %>">全て</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>" value="<%=P_CON_STATUS_CONFIGURED %>">
                <label for="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>">設定済</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_ORDER_NO %>" value="<%=P_CON_STATUS_ORDER_NO %>">
                <label for="rdoStatus_<%=P_CON_STATUS_ORDER_NO %>">発注未設定</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_STOCK_NO %>" value="<%=P_CON_STATUS_STOCK_NO %>">
                <label for="rdoStatus_<%=P_CON_STATUS_STOCK_NO %>">在庫未設定</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_NONE %>" value="<%=P_CON_STATUS_NONE %>">
                <label for="rdoStatus_<%=P_CON_STATUS_NONE %>">未設定</label>
        </td>
    </tr>
    <% Else %>
    <tr>
        <td class="common_search_cell_header">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBTouroku_sub')">登録状況</span>
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_ALL %>" value="<%=P_CON_STATUS_ALL %>" checked>
                <label for="rdoStatus_<%=P_CON_STATUS_ALL %>">全て</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>" value="<%=P_CON_STATUS_CONFIGURED %>">
                <label for="rdoStatus_<%=P_CON_STATUS_CONFIGURED %>">設定済</label>
            <input type="radio" name="rdoStatus" id="rdoStatus_<%=P_CON_STATUS_NONE %>" value="<%=P_CON_STATUS_NONE %>">
                <label for="rdoStatus_<%=P_CON_STATUS_NONE %>">未設定</label>
        </td>
    </tr>
    <% End If %>
    
    <%'■ログインユーザが「仕入先」の場合 %>
    <% If apstrComType = CON_SIIRE Then %>
        <tr>
            <td class="common_search_cell_header">
                <label>企業未承認</label>
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <input type="radio" name="rdoUnapproved" id="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>" value="<%=P_CON_UNAPPROVED_INCLUDE_NOT %>">
                    <label for="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE_NOT %>">含まない</label>
                <input type="radio" name="rdoUnapproved" id="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE %>" value="<%=P_CON_UNAPPROVED_INCLUDE %>" checked>
                    <label for="rdoUnapproved_<%=P_CON_UNAPPROVED_INCLUDE %>">含む</label>
            </td>
        </tr>
    <% End If %>
    </table>
    
    <!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
    <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" style="margin-top:5px">
    
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
    <input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
    
    
    <input type="hidden" id="idSelect_Common_MstReferType"          name="Common_MstReferType"              value="<%= apintMstReferType %>">
    <!--<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"   name="Common_FlagMaintenanceOnly"       value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">-->
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd"     name="Select_Common_LogonShiiresakiCd"  value="<%= aplngLogonKigyoCd %>">
    
    
    <%'個別画面用hidden項目 %>
    <input type="hidden" id="idhidHacchuBunruiGyotai"  value="">
    <input type="hidden" id="idhidHacchuBunruiTenpo"   value="">
    <input type="hidden" id="idhidShiiresaki_Tenpo"    value="">
    <input type="hidden" id="hidIntUpdate"             value="">  <!-- ワーク更新　0...しない/1...する-->
    <input type="hidden" id="hidIntUpdate_M"           value="">  <!-- マスタ更新　0...しない/1...する-->
    <input type="hidden" id="hidChange_Flg"            value="">  <!-- ワーク変更フラグ　0...変更なし/1...変更有り-->
    <input type="hidden" id="hidSentaku_Flg"           value="1"> <!-- 明細選択フラグ 1...全件/2...選択分/3...未選択分 -->
    <input type="hidden" id="hidCommentFlg"            value="false"> <!-- 一回でも検索を実行したかどうか -->
</form>
<br><br>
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
<!--【prototype】▼明細表示部DIV▼-->
<div id="divMeisai" style="height:auto;">
</div>

<!---->
<div id="divPeriod" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idEndDateLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="common_search_div_title clearfix nodisp">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">店舗別食材取扱終了設定</div>
	</div>
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">店舗別食材取扱終了設定</div>
		</div>
	</div>
	<div id="idEndDateLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
%>


<%
'--------------------------------------------------
' 色設定レイヤー
'--------------------------------------------------
%>
<div id="idColorSetLayer" class="PopupWrapper" style="width: 760px;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div class="divTitleBox3"><% = P_CON_COLOR_LAYER %></div>
        </div>
    </div><br>
    
    <table width="700px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:5px; margin-bottom:50px; margin-top:50px">
    <colgroup>
        <col width="18%">
        <col width="*">
    </colgroup>
    <tr>
        <td class="common_search_cell_header" style="text-align: center">
            表示色
        </td>
        <td class="cell_field">
            <input type="radio" name="rdoColor" id="idColorS_<%= P_CON_COLOR_NONE %>"   value="<%= P_CON_COLOR_NONE %>"  checked onclick="asChangeColor(0);">
                <label for="idColorS_<%= P_CON_COLOR_NONE %>">選択無し</label>
            
            <!--　表示色テーブルの分だけ追加 -->
            <% For xIdx = 0 To ubound(ColorTbl,2) %>
            <input type="radio" name="rdoColor" id="idColorS_<%= ColorTbl(0,xIdx) %>" value="<%= ColorTbl(0,xIdx) %>" style="margin-left:10px;" onclick="asChangeColor('<%= ColorTbl(1,xIdx) %>');">
                <label id="idColorL_<%= ColorTbl(0,xIdx) %>" for="idColorS_<%= ColorTbl(0,xIdx) %>"
                 style="background-color:<%= ColorTbl(1,xIdx) %>; border:1px black solid;">&nbsp&nbsp&nbsp&nbsp</label>
                <input type="hidden" value="<%= ColorTbl(0,xIdx) %>" />
            <% Next %>
            
        </td>
    </tr>
    </table>
    
    <b>&nbsp 発注入力画面の表示イメージ</b>
    <table width="700px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:5px;">
    <colgroup>
        <col width="35%">
        <col width="*">
        <col width="35%">
    </colgroup>
    <tr>
        <td class="cell_ImageHeader_none" id="idImage_Header1" style="text-align: center">
            <U>食材名【規格】</U>
        </td>
        <td class="cell_ImageHeader_none" id="idImage_Header2" style="text-align: center">
            <U>納品日</U>
        </td>
        <td class="cell_ImageHeader_none" id="idImage_Header3" style="text-align: center">
            <U>配送パターン</U>
        </td>
    </tr>
    <tr>
        <td class="cell_ImageField_none" id="idImage_Field1" style="text-align: left">
            <Font color="#0000FF"><U>食材名【規格】</U></FONT>
        </td>
        <td class="cell_ImageField_none" id="idImage_Field2" style="text-align: left">
            YYYY/MM/DD
        </td>
        <td class="cell_ImageField_none" id="idImage_Field3" style="text-align: left">
            基本配送
        </td>
    </tr>
    </table><br>
    
    <!--登録ボタン-->
    <img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" name="imgColorSet" alt="登録" class="img_right img_button">
    
    <input type="hidden" id="hidLayerSetColor">
</div>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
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
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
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
