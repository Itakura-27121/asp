<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
    Dim xIdx
    Dim xintDefaultTenpoIndex
    Dim xintDefaultChikuCd
    Dim xintDefaultGyotaiCd
    
    '「選択なし」が含まれる場合
    If Left(apintKensakuTenpo, 1) = "0" Then
        xintDefaultTenpoIndex = 0
        xintDefaultChikuCd = 0
        xintDefaultGyotaiCd = 0
    Else
        xintDefaultTenpoIndex = replace(apintKensakuTenpo,"a",",")
        xintDefaultChikuCd = replace(apintKensakuChiku,"a",",")
        xintDefaultGyotaiCd = replace(apintKensakuGyotai,"a",",")
    End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame nodisp"  style="width:700px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px">
        <col width="*">
    </colgroup>
    <tr id="idSearchContentDisp">
        <td class="HideSearchCondition common_search_cell_header">
            検索内容
        </td>
        <td class="cell_field" style="padding: 3px;">
            <label for="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>">
                <input type="radio" name="intSearchContent"
                 id="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>"
                 value="<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>"
                 <% cwStr(cfCompareToChecked(apintSearchContent, P_CON_SEARCH_CONTENT_ITIRAN)) %>
                 />状況一覧
            </label>
            <label for="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>">
                <input type="radio" name="intSearchContent"
                 id="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"
                 value="<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"
                 <% cwStr(cfCompareToChecked(apintSearchContent, P_CON_SEARCH_CONTENT_JISSEKI)) %>
                 />実績項目集計
            </label>
            <label for="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>">
                <input type="radio" name="intSearchContent"
                 id="intSearchContent_<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"
                 value="<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"
                 <% cwStr(cfCompareToChecked(apintSearchContent, P_CON_SEARCH_CONTENT_COMMENT_ITIRAN)) %>
                 />コメント一覧
            </label>
        </td>
    </tr>

    <tr id="idSearchConditionDisp">
        <td class="HideSearchCondition common_search_cell_header">
            検索条件
        </td>
        <td class="cell_field" style="padding: 3px;">
            <label for="intSearchCondition_<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>">
                <input type="radio" name="intSearchCondition"
                 id="intSearchCondition_<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>"
                 value="<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>"
                 <% cwStr(cfCompareToChecked(apintSearchCondition, P_CON_SEARCH_CONDITION_URIAGE)) %>
                 />売上日
            </label>
            <label for="intSearchCondition_<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>">
                <input type="radio" name="intSearchCondition"
                 id="intSearchCondition_<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>"
                 value="<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>"
                 <% cwStr(cfCompareToChecked(apintSearchCondition, P_CON_SEARCH_CONDITION_TENPO)) %>
                 />店舗
            </label>
        </td>
    </tr>
    <tr id="idTaishoKikanSelect">
        <td class="HideSearchCondition common_search_cell_header" rowspan="2">
            対象期間
        </td>
        <td class="cell_field" style="padding: 3px;">
            <div id="idTaishoKikan" class="left">
                <label for="intTaishoKikan_<% cwStr(P_CON_TAISHO_KIKAN_VALUE) %>">
                    <input type="radio" name="intTaishoKikan"
                     id="intTaishoKikan_<% cwStr(P_CON_TAISHO_KIKAN_VALUE) %>"
                     value="<% cwStr(P_CON_TAISHO_KIKAN_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintTaishoKikan, P_CON_TAISHO_KIKAN_VALUE)) %>
                     />単日指定
                </label>
                <label for="intTaishoKikan_<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>">
                    <input type="radio" name="intTaishoKikan"
                     id="intTaishoKikan_<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>"
                     value="<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintTaishoKikan, P_CON_TAISHO_KIKAN_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr id="idTaishoKikan">
        <td class="cell_field">
            <% If apblnIsAspit Then%>
                <input type="text" id="dateTaishoKikanFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateTaishoKikanFrom)%>">
            <% Else%>
                <select id="dateTaishoKikanFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoKikanFrom), NULL) %>
                </select>
            <% End If%>
            年
            <select id="dateTaishoKikanFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoKikanFrom), NULL) %>
            </select>月
            <select id="dateTaishoKikanFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoKikanFrom), NULL) %>
            </select>日
            <span id="dateTaishoKikanFrom_W">　</span>
            <img name="imgTaishoKikanFrom_Calender" id="idTaishoKikanFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		    <img name="imgTaishoKikanFrom_Calender_Dis" id="idTaishoKikanFrom_Calender_Dis" src="<% cwStr(G_CON_IMG_CALENDER_DIS)%>" class="imgCalender" style="display:none">
            <span id="idTaishoKikanTo">
            　    ～　
                <% If apblnIsAspit Then%>
                    <input type="text" id="dateTaishoKikanTo_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateTaishoKikanTo)%>">
                <% Else%>
                    <select id="dateTaishoKikanTo_Y" aspitdate="true">
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoKikanTo), NULL) %>
                    </select>
                <% End If%>
                年
                <select id="dateTaishoKikanTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoKikanTo), NULL) %>
                </select>月
                <select id="dateTaishoKikanTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoKikanTo), NULL) %>
                </select>日
                <span id="dateTaishoKikanTo_W">　</span>
                
                <img name="imgTaishoKikanTo_Calender" id="idTaishoKikanTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		        <img name="imgTaishoKikanTo_Calender_Dis" id="idTaishoKikanTo_Calender_Dis" src="<% cwStr(G_CON_IMG_CALENDER_DIS)%>" class="imgCalender" style="display:none">
            </span>
        </td>
    </tr>
    <tr id="idOutPutKbn" class="nodisp">
        <td class="HideSearchCondition common_search_cell_header">
            出力区分
        </td>
        <td class="cell_field" style="padding: 3px;">
            <label for="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_CHIKU) %>">
                <input type="radio" name="intOutPutKbn"
                 id="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_CHIKU) %>"
                 value="<% cwStr(P_CON_OUTPUT_KUBUN_CHIKU) %>"
                 <% cwStr(cfCompareToChecked(apintOutPutKbn, P_CON_OUTPUT_KUBUN_CHIKU)) %>
                 />地区別
            </label>
            <label for="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_GYOTAI) %>">
                <input type="radio" name="intOutPutKbn"
                 id="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_GYOTAI) %>"
                 value="<% cwStr(P_CON_OUTPUT_KUBUN_GYOTAI) %>"
                 <% cwStr(cfCompareToChecked(apintOutPutKbn, P_CON_OUTPUT_KUBUN_GYOTAI)) %>
                 />業態別
            </label>
            <label for="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>">
                <input type="radio" name="intOutPutKbn"
                 id="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>"
                 value="<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>"
                 <% cwStr(cfCompareToChecked(apintOutPutKbn, P_CON_OUTPUT_KUBUN_TENPO)) %>
                 />店舗別
            </label>
            <label for="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_KEI) %>">
                <input type="radio" name="intOutPutKbn"
                 id="intOutPutKbn_<% cwStr(P_CON_OUTPUT_KUBUN_KEI) %>"
                 value="<% cwStr(P_CON_OUTPUT_KUBUN_KEI) %>"
                 <% cwStr(cfCompareToChecked(apintOutPutKbn, P_CON_OUTPUT_KUBUN_KEI)) %>
                 />総合計
            </label>
        </td>
    </tr>
    <% If apblnSelectDispFlg Then %>
        <tr id="idChiku" class="nodisp">
            <td class="HideSearchCondition cell_header_search Chiku_tafb30_SearchAreaOpenerSecond" rowspan="2" id="idSearchGlassChiku">
                地区名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="intChiku" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="intChiku"  class="sel_100per" size="5" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="intChiku_InitValue"     value="<% cwStr(xintDefaultChikuCd) %>">
                <input type="hidden" aspitignore="true" id="intChiku_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="intChiku_ValueType"     value="<% cwStr(G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU) %>">
                <input type="hidden" aspitignore="true" id="intChiku_IdKigyoSelect" value="lngKigyo">
            </td>
        </tr>
        <tr id="idChikuSelect" class="nodisp">
           <td class="cell_field" style="padding: 3px;">
                <label for="intChikuSelect_<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_MEISAI) %>">
                    <input type="radio" name="intChikuSelect"
                     id="intChikuSelect_<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_MEISAI) %>"
                     value="<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_MEISAI) %>"
                     <% cwStr(cfCompareToChecked(apintChikuSelect, P_CON_OUTPUT_CHIKU_SELECT_MEISAI)) %>
                     />店舗明細
                </label>
                <label for="intChikuSelect_<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_KEI) %>">
                    <input type="radio" name="intChikuSelect"
                     id="intChikuSelect_<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_KEI) %>"
                     value="<% cwStr(P_CON_OUTPUT_CHIKU_SELECT_KEI) %>"
                     <% cwStr(cfCompareToChecked(apintChikuSelect, P_CON_OUTPUT_CHIKU_SELECT_KEI)) %>
                     />地区計
                </label>
            </td>
        </tr>
        <tr id="idGyotai" class="nodisp">
            <td class="HideSearchCondition cell_header_search Gyotai_tafb30_SearchAreaOpenerSecond" rowspan="2" id="idSearchGlassGyotai">
                業態名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="intGyotai" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="intGyotai"  class="sel_100per" size="5" multiple>
                </select>
                <input type="hidden" aspitignore="true" id="intGyotai_InitValue"     value="<% cwStr(xintDefaultGyotaiCd) %>">
                <input type="hidden" aspitignore="true" id="intGyotai_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="intGyotai_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI) %>">
                <input type="hidden" aspitignore="true" id="intGyotai_IdKigyoSelect" value="lngKigyo">
            </td>
        </tr>    
        <tr id="idGyotaiSelect" class="nodisp">
           <td class="cell_field" style="padding: 3px;">
                <label for="intGyotaiSelect_<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_MEISAI) %>">
                    <input type="radio" name="intGyotaiSelect"
                     id="intGyotaiSelect_<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_MEISAI) %>"
                     value="<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_MEISAI) %>"
                     <% cwStr(cfCompareToChecked(apintGyotaiSelect, P_CON_OUTPUT_GYOTAI_SELECT_MEISAI)) %>
                     />店舗明細
                </label>
                <label for="intGyotaiSelect_<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_KEI) %>">
                    <input type="radio" name="intGyotaiSelect"
                     id="intGyotaiSelect_<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_KEI) %>"
                     value="<% cwStr(P_CON_OUTPUT_GYOTAI_SELECT_KEI) %>"
                     <% cwStr(cfCompareToChecked(apintGyotaiSelect, P_CON_OUTPUT_GYOTAI_SELECT_KEI)) %>
                     />業態計
                </label>
            </td>
        </tr>
        <tr id="idTenpo" class="nodisp">
            <td class="HideSearchCondition cell_header_search Tenpo_tafb30_SearchAreaOpenerSecond" id="idSearchGlassTenpo">
                店舗名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="intTenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="intTenpo"  class="sel_100per" size="5" multiple disabled>
                </select>
                <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="<% cwStr(xintDefaultTenpoIndex) %>">
                <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            </td>
        </tr>
    <% Else %>
        <input type="hidden" id="intTenpo" value="<%= apintLogonTenpoCd%>">
        <input type="hidden" id="intChiku" value="0">
        <input type="hidden" name="intChikuSelect" value="0">
        <input type="hidden" id="intGyotai" value="0">
        <input type="hidden" name="intGyotaiSelect" value="0">
    <% End If %>
    <tr id="idCommentState" class="nodisp">
        <td class="HideSearchCondition common_search_cell_header">
            コメント状態
        </td>
        <td class="cell_field" style="padding: 3px;">
            <label for="intCommentState_<% cwStr(P_CON_COMMENT_NO_KAKUNIN) %>">
                <input type="radio" name="intCommentState"
                 id="intCommentState_<% cwStr(P_CON_COMMENT_NO_KAKUNIN) %>"
                 value="<% cwStr(P_CON_COMMENT_NO_KAKUNIN) %>"
                 <% cwStr(cfCompareToChecked(apintCommentState, P_CON_COMMENT_NO_KAKUNIN)) %>
                 />未確認のみ
            </label>
            <label for="intCommentState_<% cwStr(P_CON_COMMENT_NO_KAITOU) %>">
                <input type="radio" name="intCommentState"
                 id="intCommentState_<% cwStr(P_CON_COMMENT_NO_KAITOU) %>"
                 value="<% cwStr(P_CON_COMMENT_NO_KAITOU) %>"
                 <% cwStr(cfCompareToChecked(apintCommentState, P_CON_COMMENT_NO_KAITOU)) %>
                 />未回答のみ
            </label>
            <label for="intCommentState_<% cwStr(P_CON_COMMENT_ALL) %>">
                <input type="radio" name="intCommentState"
                 id="intCommentState_<% cwStr(P_CON_COMMENT_ALL) %>"
                 value="<% cwStr(P_CON_COMMENT_ALL) %>"
                 <% cwStr(cfCompareToChecked(apintCommentState, P_CON_COMMENT_ALL)) %>
                 />全て
            </label>
        </td>
    </tr>
    <tr id="idShowContent" class="nodisp">
        <td class="HideSearchCondition common_search_cell_header">
            表示内容
        </td>
        <td class="cell_field">
            <label for="blnIsShowContent">
                <input type="checkbox" id="blnIsShowContent" value="1" <% cwStr(cfIIf(apblnIsShowContent, "checked", "")) %> />
                集計値のみ
            </label>
        </td>
    </tr>
    <tr id="idCommentInput" class="nodisp">
        <td class="HideSearchCondition common_search_cell_header">
            コメント入力
        </td>
        <td class="cell_field" style="padding: 3px;">
            <label for="intCommentInput_<% cwStr(P_CON_COMMENT_EXIST) %>">
                <input type="radio" name="intCommentInput"
                 id="intCommentInput_<% cwStr(P_CON_COMMENT_EXIST) %>"
                 value="<% cwStr(P_CON_COMMENT_EXIST) %>"
                 <% cwStr(cfCompareToChecked(apintCommentInput, P_CON_COMMENT_EXIST)) %>
                 />有
            </label>
            <label for="intCommentInput_<% cwStr(P_CON_COMMENT_NO_EXIST) %>">
                <input type="radio" name="intCommentInput"
                 id="intCommentInput_<% cwStr(P_CON_COMMENT_NO_EXIST) %>"
                 value="<% cwStr(P_CON_COMMENT_NO_EXIST) %>"
                 <% cwStr(cfCompareToChecked(apintCommentInput, P_CON_COMMENT_NO_EXIST)) %>
                 />無
            </label>
            <label for="intCommentInput_<% cwStr(P_CON_COMMENT_INPUT_ALL) %>">
                <input type="radio" name="intCommentInput"
                 id="intCommentInput_<% cwStr(P_CON_COMMENT_INPUT_ALL) %>"
                 value="<% cwStr(P_CON_COMMENT_INPUT_ALL) %>"
                 <% cwStr(cfCompareToChecked(apintCommentInput, P_CON_COMMENT_INPUT_ALL)) %>
                 />全て
            </label>
        </td>
    </tr>
    </table>
    <div style="width: 100%;height:40px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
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
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <%'セレクトボックス表示フラグ%>
    <input type="hidden" id="hidSelectDispFlg"                  value="<% cwStr(apblnSelectDispFlg) %>" />
    <%'画面遷移戻り時使用%>
    <input type="hidden" id="hidMoveFromWindow"/>
    <input type="hidden" id="hidMoveSelUriageDate"              value="<% cwStr(apstrSelUriageDate) %>" />
    <input type="hidden" id="hidMoveSelTenpoIdx"                value="<% cwStr(apintSelTenpoCd) %>" />
    <%'セレクトボックス店舗%>
    <input type="hidden" id="hidAllTenpo"/>
    <input type="hidden" id="hidAllGyotai"/>
    <input type="hidden" id="hidAllChiku"/>
</div>
</form>

<%
'--------------------------------------------------
' 画面遷移フォーム
'--------------------------------------------------
%>
<form action="../../ta/tafb3<% cwStr(apintFcMode) %>/default.asp" method="post" name="frmMovePageTEFB30" onsubmit="return false">
    <input type="hidden" name="hidMoveFrom">
    <input type="hidden" name="hidUriageDate">
    <input type="hidden" name="hidTenpoIdx">
    <input type="hidden" name="hidTenpoCD">
    <input type="hidden" name="hidDispPosition">
    <input type="hidden" name="hidTaishoKikanFrom">
    <input type="hidden" name="hidTaishoKikanTo">
    <input type="hidden" name="hidSelTenpoCd">
    <input type="hidden" name="hidSelTenpoName">
    <input type="hidden" name="hidHeitenFlg">
    <input type="hidden" name="hidSelChikuCd">
    <input type="hidden" name="hidSelGyotaiCd">
    <%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
    %>
</form>

<form action="../../tb/tbf050/default.asp" method="post" name="frmMovePageTBF050" onsubmit="return false">
    <input type="hidden" name="hidMoveFrom"    value="<% SESSION("PROCID") %>">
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
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If apblnSelectDispFlg Then
    '地区検索レイヤー用
    Call csCreateChiku_tafb30_SearchLayerHtml_Param(True)
    '業態検索レイヤー用
    Call csCreateGyotai_tafb30_SearchLayerHtml_Param(True)
    '店舗検索レイヤー用
    Call csCreateTenpo_tafb30_SearchLayerHtml_Param(True)
End If

End Sub
%>

