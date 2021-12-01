<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_html.asp
'*  機能概要    : 明細検索画面のHTML
'*  備考        : ★注意事項★
'*              : 通常のmeisai_html.aspと異なり、検索画面に加えて明細部と
'*              : シフト時間設定レイヤも出力する
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.14 №15_035 店舗ごとに部署作成・時間表記対応 部署連動対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'************************************************************************


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.14 №15_035 店舗ごとに部署作成・時間表記対応 部署連動対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14 by 吉村
'************************************************************************
    Dim xdateCopyFromGatsudo            '対象期間(月度)／複写元(月度)'
    Dim xdateCopyFromDate               '対象期間(年月日)／複写元(年月日)'
    Dim xblnIsZenshu                    '複写元の開始日が前週か否か'
    
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY Then
        '複写
        xdateCopyFromGatsudo = apdateCopyBaseGatsudo
        xdateCopyFromDate    = apdateCopyBaseDate
    Else
        xdateCopyFromGatsudo = apdateTargetGatsudo
        xdateCopyFromDate    = apdateTargetDate
    End If
    If apintExecKubun = P_CON_EXEC_KUBUN_COPY And apintTargetKikanKubun = P_CON_KIKAN_KUBUN_GATSUDO Then
        xblnIsZenshu = (apdateCopyBaseDate = apdateGatsudo_Zenshu)
    Else
        xblnIsZenshu = True
    End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame <% cwStr(cfIIf(apintPageMove > 0, "nodisp", "")) %>" style="height:auto; width:700px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_field cell_center">
            <label for="intExecKubun_<%=P_CON_EXEC_KUBUN_NORMAL%>">
                <input type="radio" name="intExecKubun"
                 id="intExecKubun_<%=P_CON_EXEC_KUBUN_NORMAL%>"
                 value="<%=P_CON_EXEC_KUBUN_NORMAL%>"
                 <% = cfCompareToChecked(apintExecKubun, P_CON_EXEC_KUBUN_NORMAL) %>
                 >シフトを作成する
            </label>
            <label for="intExecKubun_<%=P_CON_EXEC_KUBUN_REFER%>">
                <input type="radio" name="intExecKubun"
                 id="intExecKubun_<%=P_CON_EXEC_KUBUN_REFER%>"
                 value="<%=P_CON_EXEC_KUBUN_REFER%>"
                 <% = cfCompareToChecked(apintExecKubun, P_CON_EXEC_KUBUN_REFER) %>
                 >シフトを作成する（申請/予定をセット）
            </label>
            <label for="intExecKubun_<%=P_CON_EXEC_KUBUN_COPY%>">
                <input type="radio" name="intExecKubun"
                 id="intExecKubun_<%=P_CON_EXEC_KUBUN_COPY%>"
                 value="<%=P_CON_EXEC_KUBUN_COPY%>"
                 <% = cfCompareToChecked(apintExecKubun, P_CON_EXEC_KUBUN_COPY) %>
                 >シフトを作成する（複写）
            </label>
        </td>
    </tr>
    </table>

    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
    <tr>
        <td class="cell_header cell_center" colspan="4">
            絞込条件
        </td>
    </tr>
    <tr>
        <td id="cellHeaderTargetKikan" class="cell_header" rowspan="2">
            対象期間
        </td>
        <td class="cell_field" colspan="3">
            <label for="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_GATSUDO%>">
                <input type="radio" name="intTargetKikanKubun"
                 id="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_GATSUDO%>"
                 value="<%=P_CON_KIKAN_KUBUN_GATSUDO%>"
                 <% = cfCompareToChecked(apintTargetKikanKubun, P_CON_KIKAN_KUBUN_GATSUDO) %>
                 >月度指定
            </label>
            <label for="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE_7DAY%>">
                <input type="radio" name="intTargetKikanKubun"
                 id="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE_7DAY%>"
                 value="<%=P_CON_KIKAN_KUBUN_RANGE_7DAY%>"
                 <% = cfCompareToChecked(apintTargetKikanKubun, P_CON_KIKAN_KUBUN_RANGE_7DAY) %>
                 >期間指定（１週間）
            </label>
            <label for="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE_14DAY%>">
                <input type="radio" name="intTargetKikanKubun"
                 id="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE_14DAY%>"
                 value="<%=P_CON_KIKAN_KUBUN_RANGE_14DAY%>"
                 <% = cfCompareToChecked(apintTargetKikanKubun, P_CON_KIKAN_KUBUN_RANGE_14DAY) %>
                 >期間指定（２週間）
            </label>
            <label for="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE%>">
                <input type="radio" name="intTargetKikanKubun"
                 id="intTargetKikanKubun_<%=P_CON_KIKAN_KUBUN_RANGE%>"
                 value="<%=P_CON_KIKAN_KUBUN_RANGE%>"
                 <% = cfCompareToChecked(apintTargetKikanKubun, P_CON_KIKAN_KUBUN_RANGE) %>
                 >範囲指定
            </label>
            <input type="hidden" id="default_dateTargetGatsudo_Y" value="<% cwStr(cfYear(apdateTargetGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_dateTargetGatsudo_M" value="<% cwStr(cfMonth(apdateTargetGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_dateTargetDate_Y" value="<% cwStr(cfYear(apdateTargetDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateTargetDate_M" value="<% cwStr(cfMonth(apdateTargetDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateTargetDate_D" value="<% cwStr(cfDay(apdateTargetDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyFromGatsudo_Y" value="<% cwStr(cfYear(apdateCopyBaseGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyFromGatsudo_M" value="<% cwStr(cfMonth(apdateCopyBaseGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_blnIsZenshu" value="<% cwStr(cfIIf(xblnIsZenshu, "true", "false")) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyToGatsudo_Y" value="<% cwStr(cfYear(apdateCopyToGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyToGatsudo_M" value="<% cwStr(cfMonth(apdateCopyToGatsudo)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyFromDate_Y" value="<% cwStr(cfYear(apdateCopyBaseDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyFromDate_M" value="<% cwStr(cfMonth(apdateCopyBaseDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyFromDate_D" value="<% cwStr(cfDay(apdateCopyBaseDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyToDate_Y" value="<% cwStr(cfYear(apdateCopyToDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyToDate_M" value="<% cwStr(cfMonth(apdateCopyToDate)) %>" aspitignore="true">
            <input type="hidden" id="default_dateCopyToDate_D" value="<% cwStr(cfDay(apdateCopyToDate)) %>" aspitignore="true">
        </td>
    </tr>
    <tr>
        <td class="cell_header TargetKikanArea_Copy nodisp">
            複写元年月日
        </td>
        <td class="cell_field" colspan="3">
            <span class="TargetKikanArea TargetKikanArea_<%=P_CON_KIKAN_KUBUN_GATSUDO%>">
                <select id="dateCopyFromGatsudo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(xdateCopyFromGatsudo), NULL) %>
                </select>年
                <select id="dateCopyFromGatsudo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(xdateCopyFromGatsudo), NULL) %>
                </select>月度
                <input type="hidden" id="dateCopyFromGatsudo_D" value="1" aspitdate="true">
                <span class="TargetKikanArea_Copy nodisp">
                    （複写元の開始日
                    <label for="strCopyFromDateKubun_Zenshu">
                        <input type="radio" name="strCopyFromDateKubun"
                         id="strCopyFromDateKubun_Zenshu"
                         value="<% cwStr(apdateGatsudo_Zenshu) %>"
                         <% cwStr(cfCompareToChecked(xblnIsZenshu, True)) %>
                         ><span id="lblCopyFromDateKubun_Zenshu"></span>
                    </label>
                    <label for="strCopyFromDateKubun_Toushu">
                        <input type="radio" name="strCopyFromDateKubun"
                         id="strCopyFromDateKubun_Toushu"
                         value="<% cwStr(apdateGatsudo_Toushu) %>"
                         <% cwStr(cfCompareToChecked(xblnIsZenshu, False)) %>
                         ><span id="lblCopyFromDateKubun_Toushu"></span>
                    </label>
                    ）
                </span>
            </span>
            <span class="TargetKikanArea TargetKikanArea_<%=P_CON_KIKAN_KUBUN_RANGE%>">
                <select id="dateCopyFromDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(xdateCopyFromDate), NULL) %>
                </select>年
                <select id="dateCopyFromDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(xdateCopyFromDate), NULL) %>
                </select>月
                <select id="dateCopyFromDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(xdateCopyFromDate), NULL) %>
                </select>日
                <span id="dateCopyFromDate_W">　</span>
                <img name="imgCopyFromDate_Calender" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                　から　
                <select id="strCopyFromDays" class="nodisp">
                    <% Call csMakeNumberList(1, 31, 2, cfZeroFill(apintTargetDays, 2), NULL) %>
                </select><span id="lblCopyFromDays" class="nodisp"></span>日間
                <span id="idTargetKikanToArea" class="TargetKikanArea nodisp">[<span id="idTargetKikanTo"></span>]</span>
            </span>
        </td>
    </tr>
    <tr class="TargetKikanArea_Copy nodisp">
        <td class="cell_header">
            複写先年月日
        </td>
        <td class="cell_field" colspan="3">
            <span class="TargetKikanArea TargetKikanArea_<%=P_CON_KIKAN_KUBUN_GATSUDO%>">
                <select id="dateCopyToGatsudo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateCopyToGatsudo), NULL) %>
                </select>年
                <select id="dateCopyToGatsudo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateCopyToGatsudo), NULL) %>
                </select>月度
                <input type="hidden" id="dateCopyToGatsudo_D" value="1" aspitdate="true">
                （複写先開始日 <span id="idCopyToDate"></span>）
            </span>
            <span class="TargetKikanArea TargetKikanArea_<%=P_CON_KIKAN_KUBUN_RANGE%>">
                <select id="dateCopyToDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateCopyToDate), NULL) %>
                </select>年
                <select id="dateCopyToDate_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateCopyToDate), NULL) %>
                </select>月
                <select id="dateCopyToDate_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateCopyToDate), NULL) %>
                </select>日
                <span id="dateCopyToDate_W">　</span>
                <img name="imgCopyToDate_Calender" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                <span id="idCopyToDateToArea" class="TargetKikanArea nodisp">　～　<span id="idCopyToDateTo"></span></span>
            </span>
        </td>
    </tr>
    <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
    <tr>
        <td class="cell_header">
            企業名
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngKigyo" class="sel_100per">
            </select>
            <input type="hidden" id="lngKigyo_InitValue"    value="<% = aplngKigyo %>" aspitignore="true">
            <input type="hidden" id="lngKigyo_FlagNoSelect" value="0" aspitignore="true">
        </td>
    </tr>
    <% End If %>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
            店舗名
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" aspitignore="true">
            <input type="hidden" class="LayerTop" value="" aspitignore="true">
            <input type="hidden" class="LayerLeft" value="350" aspitignore="true">
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="intTenpo" class="sel_100per">
            </select>
            <input type="hidden" id="intTenpo_InitValue"     value="<% = apintTenpo %>" aspitignore="true">
            <input type="hidden" id="intTenpo_FlagNoSelect"  value="0" aspitignore="true">
            <input type="hidden" id="intTenpo_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>" aspitignore="true">
            <input type="hidden" id="intTenpo_IdKigyoSelect" value="lngKigyo" aspitignore="true">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header">
            部署名
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="intBusho" class="sel_100per">
            </select>
            <input type="hidden" id="intBusho_InitValue"     value="<% = apintBusho %>" aspitignore="true">
            <input type="hidden" id="intBusho_FlagNoSelect"  value="1" aspitignore="true">
            <input type="hidden" id="intBusho_ValueType"     value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_CODE %>" aspitignore="true">
            <input type="hidden" id="intBusho_IdKigyoSelect" value="lngKigyo" aspitignore="true">
            <% If apblnOnlyKigyoBusho Then %>
            <input type="hidden" id="intBusho_IdTenpoSelect"  value="" aspitignore="true">
            <% Else %>
            <input type="hidden" id="intBusho_IdTenpoSelect"  value="intTenpo" aspitignore="true">
            <% End If %>
            <input type="hidden" id="intBusho_FlagManageBusho" name="intBusho_FlagManageBusho" aspitignore="true">
            <input type="hidden" id="intBusho_ShiborikomiKbn" value="1" aspitignore="true">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            従業員区分
        </td>
        <td class="cell_field" width="200px">
            <label for="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_SHAIN%>">
                <input type="radio" name="intJugyoinKubun"
                 id="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_SHAIN%>"
                 value="<%=P_CON_JUGYOIN_KUBUN_SHAIN%>"
                 <% = cfCompareToChecked(apintJugyoinKubun, P_CON_JUGYOIN_KUBUN_SHAIN) %>
                 >社員
            </label>
            <label for="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_PA%>">
                <input type="radio" name="intJugyoinKubun"
                 id="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_PA%>"
                 value="<%=P_CON_JUGYOIN_KUBUN_PA%>"
                 <% = cfCompareToChecked(apintJugyoinKubun, P_CON_JUGYOIN_KUBUN_PA) %>
                 >ＰＡ
            </label>
            <label for="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_ALL%>">
                <input type="radio" name="intJugyoinKubun"
                 id="intJugyoinKubun_<%=P_CON_JUGYOIN_KUBUN_ALL%>"
                 value="<%=P_CON_JUGYOIN_KUBUN_ALL%>"
                 <% = cfCompareToChecked(apintJugyoinKubun, P_CON_JUGYOIN_KUBUN_ALL) %>
                 >全員
            </label>
        </td>
        <td class="cell_header_search JugyoinSearchAreaOpener_Param" width="100px">
            従業員
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_Label" value="strJugyoinLabel" aspitignore="true">
            <input type="hidden" class="Id_Value" value="strJugyoinCd" aspitignore="true">
            <input type="hidden" class="Id_Kigyo" value="lngKigyo" aspitignore="true" />
            <input type="hidden" class="Id_Tenpo" value="intTenpo" aspitignore="true" />
            <input type="hidden" class="Id_Busho" value="intBusho" aspitignore="true" />
            <input type="hidden" class="LayerTop" value="" aspitignore="true" />
            <input type="hidden" class="LayerLeft" value="350" aspitignore="true" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <input id="strJugyoinCd" type="text" maxlength="8" class="txtNum8" value="<% = apstrJugyoinCd %>">
            <span id="strJugyoinLabel"></span>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            年齢
        </td>
        <td class="cell_field" colspan="3">
            <label for="intAgeKubun_<%=P_CON_AGE_KUBUN_UNDER_18%>">
                <input type="radio" name="intAgeKubun"
                 id="intAgeKubun_<%=P_CON_AGE_KUBUN_UNDER_18%>"
                 value="<%=P_CON_AGE_KUBUN_UNDER_18%>"
                 <% = cfCompareToChecked(apintAgeKubun, P_CON_AGE_KUBUN_UNDER_18) %>
                 >18歳未満
            </label>
            <label for="intAgeKubun_<%=P_CON_AGE_KUBUN_18_OR_OLDER%>">
                <input type="radio" name="intAgeKubun"
                 id="intAgeKubun_<%=P_CON_AGE_KUBUN_18_OR_OLDER%>"
                 value="<%=P_CON_AGE_KUBUN_18_OR_OLDER%>"
                 <% = cfCompareToChecked(apintAgeKubun, P_CON_AGE_KUBUN_18_OR_OLDER) %>
                 >18歳以上
            </label>
            <label for="intAgeKubun_<%=P_CON_AGE_KUBUN_ALL%>">
                <input type="radio" name="intAgeKubun"
                 id="intAgeKubun_<%=P_CON_AGE_KUBUN_ALL%>"
                 value="<%=P_CON_AGE_KUBUN_ALL%>"
                 <% = cfCompareToChecked(apintAgeKubun, P_CON_AGE_KUBUN_ALL) %>
                 >全員(不明含む)
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" rowspan="3">
            管理区分
        </td>
        <td class="cell_field" colspan="3">
            <select id="intKanrikubun1" class="sel_100per">
            </select>
            <input type="hidden" id="intKanrikubun1_InitValue"     value="<% = apintKanrikubun1 %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun1_FlagNoSelect"  value="1" aspitignore="true">
            <input type="hidden" id="intKanrikubun1_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun1_IdKigyoSelect" value="idKigyoSelector" aspitignore="true">
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="3">
            <select id="intKanrikubun2" class="sel_100per">
            </select>
            <input type="hidden" id="intKanrikubun2_InitValue"     value="<% = apintKanrikubun2 %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun2_FlagNoSelect"  value="1" aspitignore="true">
            <input type="hidden" id="intKanrikubun2_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun2_IdKigyoSelect" value="idKigyoSelector" aspitignore="true">
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="3">
            <select id="intKanrikubun3" class="sel_100per">
            </select>
            <input type="hidden" id="intKanrikubun3_InitValue"     value="<% = apintKanrikubun3 %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun3_FlagNoSelect"  value="1" aspitignore="true">
            <input type="hidden" id="intKanrikubun3_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE %>" aspitignore="true">
            <input type="hidden" id="intKanrikubun3_IdKigyoSelect" value="idKigyoSelector" aspitignore="true">
        </td>
    </tr>
    </table>

    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 3px;">
    <tr>
        <td class="cell_header cell_center" colspan="3">
            入力・表示設定
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            入力方法
        </td>
        <td class="cell_field">
            <label for="intInputMethod_<%=P_CON_INPUT_METHOD_SHIFT_PATTERN%>">
                <input type="radio" name="intInputMethod"
                 id="intInputMethod_<%=P_CON_INPUT_METHOD_SHIFT_PATTERN%>"
                 value="<%=P_CON_INPUT_METHOD_SHIFT_PATTERN%>"
                 <% = cfCompareToChecked(apintInputMethod, P_CON_INPUT_METHOD_SHIFT_PATTERN) %>
                 >シフトパターン 
            </label>
            <label for="intInputMethod_<%=P_CON_INPUT_METHOD_TIME_HHMM%>">
                <input type="radio" name="intInputMethod"
                 id="intInputMethod_<%=P_CON_INPUT_METHOD_TIME_HHMM%>"
                 value="<%=P_CON_INPUT_METHOD_TIME_HHMM%>"
                 <% = cfCompareToChecked(apintInputMethod, P_CON_INPUT_METHOD_TIME_HHMM) %>
                 >時間入力 
            </label>
            （入力方向切換：
            <label for="intInputDirection_<%=P_CON_INPUT_DIRECTION_VERTICAL%>">
                <input type="radio" name="intInputDirection"
                 id="intInputDirection_<%=P_CON_INPUT_DIRECTION_VERTICAL%>"
                 value="<%=P_CON_INPUT_DIRECTION_VERTICAL%>"
                 <% = cfCompareToChecked(apintInputDirection, P_CON_INPUT_DIRECTION_VERTICAL) %>
                 >日毎
            </label>
            <label for="intInputDirection_<%=P_CON_INPUT_DIRECTION_HORIZONTAL%>">
                <input type="radio" name="intInputDirection"
                 id="intInputDirection_<%=P_CON_INPUT_DIRECTION_HORIZONTAL%>"
                 value="<%=P_CON_INPUT_DIRECTION_HORIZONTAL%>"
                 <% = cfCompareToChecked(apintInputDirection, P_CON_INPUT_DIRECTION_HORIZONTAL) %>
                 >従業員毎
            </label>
            ）
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            休憩時間の入力
        </td>
        <td class="cell_field">
            <label for="intInputRestTime_<%=P_CON_INPUT_REST_TIME_NONE%>">
                <input type="radio" name="intInputRestTime"
                 id="intInputRestTime_<%=P_CON_INPUT_REST_TIME_NONE%>"
                 value="<%=P_CON_INPUT_REST_TIME_NONE%>"
                 <% = cfCompareToChecked(apintInputRestTime, P_CON_INPUT_REST_TIME_NONE) %>
                 >しない 
            </label>
            <label for="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO1%>">
                <input type="radio" name="intInputRestTime"
                 id="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO1%>"
                 value="<%=P_CON_INPUT_REST_TIME_1TO1%>"
                 <% = cfCompareToChecked(apintInputRestTime, P_CON_INPUT_REST_TIME_1TO1) %>
                 >休憩１まで 
            </label>
            <label for="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO2%>">
                <input type="radio" name="intInputRestTime"
                 id="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO2%>"
                 value="<%=P_CON_INPUT_REST_TIME_1TO2%>"
                 <% = cfCompareToChecked(apintInputRestTime, P_CON_INPUT_REST_TIME_1TO2) %>
                 >休憩２まで 
            </label>
            <label for="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO3%>">
                <input type="radio" name="intInputRestTime"
                 id="intInputRestTime_<%=P_CON_INPUT_REST_TIME_1TO3%>"
                 value="<%=P_CON_INPUT_REST_TIME_1TO3%>"
                 <% = cfCompareToChecked(apintInputRestTime, P_CON_INPUT_REST_TIME_1TO3) %>
                 >休憩３まで 
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" rowspan="4" width="30px">
            合計
        </td>
        <td class="cell_header cell_header_sub" width="78px">
            総計表示
        </td>
        <td class="cell_field">
            <label for="blnShowTotalInfo">
                <input type="checkbox" id="blnShowTotalInfo" value="1" <% = cfIIf(apblnShowTotalInfo, "checked", "") %>
                 >総労働時間、シフト人件費、シフト人件費率情報を表示する
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header_sub cell_header" rowspan="2">
            日計表示
        </td>
        <td class="cell_field">
            <label for="blnShowDailySum">
                <input type="checkbox" id="blnShowDailySum" value="1" <% = cfIIf(apblnShowDailySum, "checked", "") %>
                 >日ごとのシフト人数の情報を初期表示する
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_field">
            <span style="margin-right:15px;">シフト人数情報の表示</span>
            <label for="blnShowSumNumber">
                <input type="checkbox" id="blnShowSumNumber" value="1" <% = cfIIf(apblnShowSumNumber, "checked", "") %>
                 >合計シフト人数
            </label>
            <label for="blnShowRequiredNumber">
                <input type="checkbox" id="blnShowRequiredNumber" value="1" <% = cfIIf(apblnShowRequiredNumber, "checked", "") %>
                 >必要合計人数
            </label>
            <label for="blnShowSumHour">
                <input type="checkbox" id="blnShowSumHour" value="1" <% = cfIIf(apblnShowSumHour, "checked", "") %>
                 >合計シフト時間（ｈ）
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_header_sub">
            自動計算
        </td>
        <td class="cell_field">
            <label for="blnCalculateTiming">
                <input type="checkbox" id="blnCalculateTiming" value="1" <% = cfIIf(apblnCalculateTiming, "checked", "") %>
                 >労働時間を入力時に計算する（入力時に計算しない場合は『再計算』ボタンにて計算される）
            </label>
        </td>
    </tr>
    <tr class="TargetKikanArea_Copy nodisp">
        <td class="cell_header" colspan="2">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DispTypeCopyTo')">
                複写先表示内容
            </span>
        </td>
        <td class="cell_field">
            <label for="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_MOTO%>">
                <input type="radio" name="intDispTypeCopyTo"
                 id="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_MOTO%>"
                 value="<%=P_CON_DISP_TYPE_COPYTO_MOTO%>"
                 <% = cfCompareToChecked(apintDispTypeCopyTo, P_CON_DISP_TYPE_COPYTO_MOTO) %>
                 >複写元表示情報で表示する 
            </label>
            <br>
            <label for="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_SAKI%>">
                <input type="radio" name="intDispTypeCopyTo"
                 id="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_SAKI%>"
                 value="<%=P_CON_DISP_TYPE_COPYTO_SAKI%>"
                 <% = cfCompareToChecked(apintDispTypeCopyTo, P_CON_DISP_TYPE_COPYTO_SAKI) %>
                 >複写先情報を優先して表示する
            </label>
            <br>
            <label for="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_APPLY_REST%>">
                <input type="radio" name="intDispTypeCopyTo"
                 id="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_APPLY_REST%>"
                 value="<%=P_CON_DISP_TYPE_COPYTO_APPLY_REST%>"
                 <% = cfCompareToChecked(apintDispTypeCopyTo, P_CON_DISP_TYPE_COPYTO_APPLY_REST) %>
                 >複写先申請情報（休暇のみ）を優先して表示する
            </label>
            <br>
            <label for="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_APPLY%>">
                <input type="radio" name="intDispTypeCopyTo"
                 id="intDispTypeCopyTo_<%=P_CON_DISP_TYPE_COPYTO_APPLY%>"
                 value="<%=P_CON_DISP_TYPE_COPYTO_APPLY%>"
                 <% = cfCompareToChecked(apintDispTypeCopyTo, P_CON_DISP_TYPE_COPYTO_APPLY) %>
                 >複写先申請情報を優先して表示する
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            表示順
        </td>
        <td class="cell_field">
            <label for="intSortOrder_<%=P_CON_SORT_ORDER_PATTERN%>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<%=P_CON_SORT_ORDER_PATTERN%>"
                 value="<%=P_CON_SORT_ORDER_PATTERN%>"
                 <% = cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_PATTERN) %>
                 >シフトパターン順
            </label>
            <label for="intSortOrder_<%=P_CON_SORT_ORDER_INPUT%>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<%=P_CON_SORT_ORDER_INPUT%>"
                 value="<%=P_CON_SORT_ORDER_INPUT%>"
                 <% = cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_INPUT) %>
                 >入力順
            </label>
            <label for="intSortOrder_<%=P_CON_SORT_ORDER_BUSHO%>">
                <input type="radio" name="intSortOrder"
                 id="intSortOrder_<%=P_CON_SORT_ORDER_BUSHO%>"
                 value="<%=P_CON_SORT_ORDER_BUSHO%>"
                 <% = cfCompareToChecked(apintSortOrder, P_CON_SORT_ORDER_BUSHO) %>
                 >部署順
            </label>
        </td>
    </tr>
    </table>
    <div style="width: 100%; height: 30px">
        <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <input type="hidden" id="intShimeDay" value="<% = apintShimeDay %>">
    <input type="hidden" id="intGatsudoFlg" value="<% = apintGatsudoFlg %>">
    <input type="hidden" id="intShimeDay_PA" value="<% = apintShimeDay_PA %>">
    <input type="hidden" id="intGatsudoFlg_PA" value="<% = apintGatsudoFlg_PA %>">
    <input type="hidden" id="strShiftBeginTime" value="<% = apstrShiftBeginTime %>">
    <input type="hidden" id="intTimeDisp" value="<% = apintTimeDisp %>">
    <input type="hidden" id="intFlagManageBusho" value="<% = apintFlagManageBusho %>">

    <% If apblnIsTenpo Then %>
    <input type="hidden" id="intTenpo" value="0" />
    <% End If %>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
    <input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</div>
</form>

<%
'--------------------------------------------------
' 画面遷移フォーム
'--------------------------------------------------
%>
<form action="../../te/tef06<% cwStr(apintFcMode) %>/default.asp" method="post" name="frmMovePageTEF060" onsubmit="return false">
    <input type="hidden" name="hidPageMove"   value="1">
    <input type="hidden" name="intExecKubun"  value="1">
    <input type="hidden" name="radKensakuJyouken">
    <input type="hidden" name="hidselDate">
    <input type="hidden" name="intTargetDays">
    <input type="hidden" name="selKigyo">
    <input type="hidden" name="selTenpo">
    <input type="hidden" name="selBusyo">
    <input type="hidden" name="intJugyoinKubun">
    <input type="hidden" name="txtSyainCd">
    <input type="hidden" name="intAgeKubun">
    <input type="hidden" name="intKanrikubun1">
    <input type="hidden" name="intKanrikubun2">
    <input type="hidden" name="intKanrikubun3">
    <input type="hidden" name="hidSort">
    <input type="hidden" name="hidBackUrl"    value="<% cwStr(Request.ServerVariables("PATH_INFO")) %>">
    <input type="hidden" name="hidBackInfo"   value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">
    <%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
    %>
</form>
<form action="<% cwStr(Request("hidBackUrl")) %>" method="post" name="frmBackToPrePage" onsubmit="return false">
    <input type="hidden" name="hidPageMove" value="2">
    <input type="hidden" name="hidBackInfo" value="<% cwStr(Request("hidBackInfo")) %>">
    <%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
    %>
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
<div id="divMeisai" class="nodisp" style="width:990px;height:auto;">
    <% Call asCreateHtml_MeisaiSearch() %>
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idShiftOfDayLayer" class="PopupWrapper">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser nodisp">
    <div class="divTitleBox1 nodisp">
        <div class="divTitleBox2">
            <div class="divTitleBox3">シフト時間設定</div>
        </div>
    </div>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">シフト時間設定</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる">
    </div>
    <div id="idShiftOfDayLayerMeisai" style="margin-top: 10px;">
        <% Call asCreateHtml_ShiftOfDayLayerMeisai() %>
    </div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'従業員検索レイヤー用
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "lngKigyo", apblnOnlyKigyoBusho)
%>

<%
End Sub


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
%>
<div class="clarfix" style="width: 880px; height: auto; margin-top: 10px;">
    <div class="clearfix" style="position:relative; width: 100%; height: 30px">
        <img src="<% = G_CON_IMG_BTN_COLOR_DISCRIPTION %>" name="imgColorDescription" class="img_button left"
         alt="色説明" title="色説明"
         onclick="cfShowDescription(this, 'TEF210_ColorDescription')" />
        <img src="<% = P_CON_IMG_BTN_SHOW_MEISAI_DESCRIPTION %>" name="imgShowMeisaiDescription" class="img_button left"
         alt="明細表示内容説明" title="明細表示内容説明" style="margin-left: 10px;"
         onclick="cfShowDescription(this, 'TEF210_MeisaiDescription')" />
        <img src="<% = G_CON_IMG_BTN_SAIKEISAN %>" name="imgReCaluculation" class="img_button left"
         alt="再計算" title="再計算" style="margin-left: 10px;" />
        <img src="<% = P_CON_IMG_BTN_REFLECT_ALL_APPLY %>" name="imgReflectAllApply" class="img_button left"
         alt="申請（休暇）一括反映" title="申請（休暇）一括反映" style="margin-left: 10px;" />
        <img src="<% = P_CON_IMG_BTN_PREVIEW_TERM_SHIFT_REPORT %>" name="imgPreviewMonthShiftReport" class="img_button left"
         alt="期間シフト表を出力" title="期間シフト表を出力" style="margin-left: 10px;" />
        <img src="<% = P_CON_IMG_BTN_PREVIEW_APPLY_SHIFT_LIST %>" name="imgPreviewApplyShiftList" class="img_button left"
         alt="シフト申請一覧を出力" title="シフト申請一覧を出力" style="margin-left: 10px;" />
        <img src="<% = G_CON_IMG_BTN_ALL_DISPLAY %>" name="imgDisplayAll" id="imgDisplayAll" class="img_button" style="position:absolute; left: 5px; top: 40px;"
         alt="全項目表示" title="全項目表示" />
    </div>
    <div id="idEditableTypeArea" class="clearfix nodisp" style="height:30px; margin-top: 5px; margin-left: 5px">
        <div class="left" style="margin-top: 5px;">
            画面表示
            　
            <label for="intEditableType_<%=P_CON_EDITABLE_TYPE_CHECK%>">
                <input type="radio" name="intEditableType"
                 id="intEditableType_<%=P_CON_EDITABLE_TYPE_CHECK%>"
                 value="<%=P_CON_EDITABLE_TYPE_CHECK%>"
                 <% = cfCompareToChecked(apintEditableType, P_CON_EDITABLE_TYPE_CHECK) %>
                 >チェックのみ
            </label>
            <label for="intEditableType_<%=P_CON_EDITABLE_TYPE_LINK%>">
                <input type="radio" name="intEditableType"
                 id="intEditableType_<%=P_CON_EDITABLE_TYPE_LINK%>"
                 value="<%=P_CON_EDITABLE_TYPE_LINK%>"
                 <% = cfCompareToChecked(apintEditableType, P_CON_EDITABLE_TYPE_LINK) %>
                 >リンクのみ
            </label>
            <label for="intEditableType_<%=P_CON_EDITABLE_TYPE_CHECK_LINK%>">
                <input type="radio" name="intEditableType"
                 id="intEditableType_<%=P_CON_EDITABLE_TYPE_CHECK_LINK%>"
                 value="<%=P_CON_EDITABLE_TYPE_CHECK_LINK%>"
                 <% = cfCompareToChecked(apintEditableType, P_CON_EDITABLE_TYPE_CHECK_LINK) %>
                 >チェック＋リンク
            </label>
        </div>
        <table class="tbl_radius tbl_shadow tbl_border left" id="tblShiftType" style="margin-left: 15px;">
        <tr>
            <td class="cell_header cell_center" style="width: 90px;">
                明細反映情報
            </td>
            <td class="cell_field clearfix">
                <select id="intShiftPattern" class="right" style="width: 230px;">
                </select>
            </td>
        </tr>
        </table>
    </div>
</div>
<div class="clarfix" id="divResult_MeisaiSearch" style="margin-top: 10px;">
<%
If apintPageMove > 0 Then
    '画面遷移時は検索を実行
    Call asCreateResultHTML_MeisaiSearch()
End If
%>
</div>

<%
End Sub


Sub asCreateHtml_ShiftOfDayLayerMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShiftOfDayLayerMeisai()
'*  機能概要    : シフト時間設定レイヤ用明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
<table style="width:100%;">
<tr>
    <td style="vertical-align:top;" width="380px">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="120px">
                日付
            </td>
            <td class="cell_field" id="idDateText_ShiftOfDay" nowrap width="240px">
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                氏名
            </td>
            <td class="cell_field" id="idShainName_ShiftOfDay" nowrap>
            </td>
        </tr>
        </table>
    </td>
    <td>&nbsp;</td>
    <td class="tdInputArea_ShiftOfDay" width="380px">&nbsp;</td>
</tr>
<tr>
    <td style="vertical-align:top;" width="380px">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 0px;">
        <tr>
            <td class="cell_header cell_center" colspan="2" >
                初期表示情報
            </td>
        </tr>
        <tr>
            <td class="cell_header"  width="120px">
                勤務区分
            </td>
            <td class="cell_field" id="idRegisteredWorkKubun_ShiftOfDay" nowrap width="240px">
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフトパターン
            </td>
            <td class="cell_field" id="idRegisteredShiftPattern_ShiftOfDay" nowrap>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフト時間
            </td>
            <td class="cell_field" id="idRegisteredWorkTime_ShiftOfDay" nowrap>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフト休憩時間
            </td>
            <td class="cell_field" id="idRegisteredRestTime_ShiftOfDay" nowrap>
            </td>
        </tr>
        <tr id="idRegisteredOuenRow_ShiftOfDay">
            <td class="cell_header">
                応援シフト
            </td>
            <td id="idRegisteredOuenArea_ShiftOfDay" style="padding: 0px; border-width:0px;">
            </td>
        </tr>
        </table>
        <div style="width: 100%; margin: 5px 0px;">
            <img src="<% = P_CON_IMG_BTN_INITIALIZE_SHIFT_OF_DAY %>" name="imgInitialize_ShiftOfDay" class="img_button right"
             alt="初期表示の情報に戻す" title="初期表示の情報に戻す" />
        </div>
        <table width="100%" id="tblApply_ShiftOfDay" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" colspan="2">
                申請情報
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                勤務区分
            </td>
            <td class="cell_field" id="idApplyWorkKubun_ShiftOfDay" nowrap width="240px">
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフト時間
            </td>
            <td class="cell_field" id="idApplyWorkTime_ShiftOfDay" nowrap>
            </td>
        </tr>
        </table>
    </td>
    <td>&nbsp;</td>
    <td class="tdInputArea_ShiftOfDay" style="vertical-align:top;" width="380px">
        <div style="width: 100%">
            <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset_ShiftOfDay" class="img_button right"
             alt="入力リセット" title="入力リセット" />
        </div>
        <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 5px;">
        <tr>
            <td class="cell_header" width="120px">
                勤務区分
            </td>
            <td class="cell_field" nowrap width="240px">
                <select id="intWorkKubun_ShiftOfDay" class="sel_100per">
                </select>
                <span id="lblWorkKubun_ShiftOfDay"></span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフトパターン
            </td>
            <td class="cell_field" nowrap>
                <select id="intShiftPattern_ShiftOfDay" class="sel_100per">
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフト時間
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strWorkTime_F_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                 onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                 onblur="asRoundWorkTime_ShiftOfDay(this)">
                 ～ 
                <input type="text" id="strWorkTime_T_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                 onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                 onblur="asRoundWorkTime_ShiftOfDay(this)">
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                シフト休憩時間
            </td>
            <td class="cell_field" nowrap>
                <table width="100%">
                <tr>
                    <td nowrap>
                        <input type="text" id="strRestTime1_F_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                         ～ 
                        <input type="text" id="strRestTime1_T_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                    </td>
                </tr>
                <tr>
                    <td nowrap>
                        <input type="text" id="strRestTime2_F_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                         ～ 
                        <input type="text" id="strRestTime2_T_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                    </td>
                </tr>
                <tr>
                    <td nowrap>
                        <input type="text" id="strRestTime3_F_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                         ～ 
                        <input type="text" id="strRestTime3_T_ShiftOfDay" class="txtNum5 txt_center" maxlength="5" value=""
                         onkeyup="if(window.event.keyCode==13){asRoundWorkTime_ShiftOfDay(this);}"
                         onblur="asRoundWorkTime_ShiftOfDay(this)">
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
        <div style="width: 100%">
            <img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" name="imgSetting_ShiftOfDay" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="設定" title="設定" />
        </div>
    </td>
</tr>
</table>
<%
End Sub
%>
