<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header2" width="120px">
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
        <td class="cell_header_search KigyoKensakuSearchAreaOpenerSecond" width="120px">
            企業名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" id="idKigyoKensakuSearch" width="40px" height="20px" style="vertical-align: middle;" >
            <input type="hidden" class="Id_SelectBox" value="lngKigyoKensaku" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngKigyoKensaku" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyoKensaku_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngKigyoKensaku_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="lngKigyoKensaku_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngKigyoKensaku_KigyoSearch"  value="idKigyoKensakuSearch">
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoKensakuSearchAreaOpenerSecond" width="120px" id="idTenpoKensakuSearch">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" id="imgTenpoKensakuSearch" width="40px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpoKensaku" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngTenpoKensaku" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpoKensaku_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpoKensaku_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngTenpoKensaku_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpoKensaku_IdKigyoSelect" value="lngKigyoKensaku">
            <input type="hidden" aspitignore="true" id="lngTenpoKensaku_TenpoSearch"  value="idTenpoKensakuSearch">
        </td>
    </tr>
    <tr>
        <td class="cell_header2" width="120px">
            ID
        </td>
        <td class="cell_field" colspan="3">
            <div id="idCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strCodeFrom" class="txtAlphabet txtNum8" maxlength="32"
                 value="<% cwStr(apstrCodeFrom) %>" />
            </div>
            <div id="idCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strCode" class="txtCode"><% cwStr(apstrCode) %></textarea>
                <input type="hidden" id="strCodeTemp" />
            </div>
            <div id="idCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strCodeTo" class="txtAlphabet txtNum8" maxlength="32"
                 value="<% cwStr(apstrCodeTo) %>" disabled />
            </div>
            <div id="idCodeShiteiMethod" class="left">
                <label for="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngCodeShiteiMethod"
                     id="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngCodeShiteiMethod"
                     id="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngCodeShiteiMethod"
                     id="lngCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header2" width="120px">
            エラー発生日
        </td>
        <td class="cell_field" colspan="3">
            <input type="text" id="dateErrorDateFrom_Y" aspitdate="true" value="<%cwStr(cfYear(apdateErrorDateFrom)) %>" size="4">年
            <select id="dateErrorDateFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateErrorDateFrom), "") %>
            </select>月
            <select id="dateErrorDateFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateErrorDateFrom), "") %>
            </select>日
            <span id="dateErrorDateFrom_W">　</span>
            <img name="imgErrorDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　～　
            <input type="text" id="dateErrorDateTo_Y" aspitdate="true" value="<%cwStr(cfYear(apdateErrorDateTo)) %>" size="4">年
            <select id="dateErrorDateTo_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateErrorDateTo), NULL) %>
            </select>月
            <select id="dateErrorDateTo_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateErrorDateTo), NULL) %>
            </select>日
            <span id="dateErrorDateTo_W">　</span>
            <img name="imgErrorDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>

    <tr>
        <td class="cell_header2" width="120px">
            処理ステータス
        </td>
        <td class="cell_field" colspan="3">
            <div id="idProcessStatus" class="left">

                <label for="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_ALL) %>">
                    <input type="radio" name="lngProcessStatus"
                        id="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_ALL) %>"
                        value="<% cwStr(P_CON_PROCESS_STATUS_ALL) %>"
                        <% cwStr(cfCompareToChecked(aplngProcessStatus, P_CON_PROCESS_STATUS_ALL)) %>
                        "/>全て
                </label>
                <label for="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_NOT_PROCESS) %>">
                    <input type="radio" name="lngProcessStatus"
                        id="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_NOT_PROCESS) %>"
                        value="<% cwStr(P_CON_PROCESS_STATUS_NOT_PROCESS) %>"
                        <% cwStr(cfCompareToChecked(aplngProcessStatus, P_CON_PROCESS_STATUS_NOT_PROCESS)) %>
                        />未処理
                </label>
                <label for="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_WAIT_PROCESS) %>">
                    <input type="radio" name="lngProcessStatus"
                        id="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_WAIT_PROCESS) %>"
                        value="<% cwStr(P_CON_PROCESS_STATUS_WAIT_PROCESS) %>"
                        <% cwStr(cfCompareToChecked(aplngProcessStatus, P_CON_PROCESS_STATUS_WAIT_PROCESS)) %>
                        />処理待ち
                </label>
                <label for="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_SUCCESS_PROCESS) %>">
                    <input type="radio" name="lngProcessStatus"
                        id="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_SUCCESS_PROCESS) %>"
                        value="<% cwStr(P_CON_PROCESS_STATUS_SUCCESS_PROCESS) %>"
                        <% cwStr(cfCompareToChecked(aplngProcessStatus, P_CON_PROCESS_STATUS_SUCCESS_PROCESS)) %>
                        />正常処理
                </label>
                <label for="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_ERROR_PROCESS) %>">
                    <input type="radio" name="lngProcessStatus"
                        id="lngProcessStatus_<% cwStr(P_CON_PROCESS_STATUS_ERROR_PROCESS) %>"
                        value="<% cwStr(P_CON_PROCESS_STATUS_ERROR_PROCESS) %>"
                        <% cwStr(cfCompareToChecked(aplngProcessStatus, P_CON_PROCESS_STATUS_ERROR_PROCESS)) %>
                        />異常終了
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header2" width="120px">
            出力順
        </td>
        <td class="cell_field" colspan="3">
            <div id="idOutputOrder" class="left">

                <label for="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_POS) %>">
                    <input type="radio" name="lngOutputOrder"
                        id="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_POS) %>"
                        value="<% cwStr(P_CON_OUTPUT_ORDER_POS) %>"
                        <% cwStr(cfCompareToChecked(aplngOutputOrder, P_CON_OUTPUT_ORDER_POS)) %>
                        "/>POS種別順
                </label>
                <label for="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_KIGYO_TENPO) %>">
                    <input type="radio" name="lngOutputOrder"
                        id="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_KIGYO_TENPO) %>"
                        value="<% cwStr(P_CON_OUTPUT_ORDER_KIGYO_TENPO) %>"
                        <% cwStr(cfCompareToChecked(aplngOutputOrder, P_CON_OUTPUT_ORDER_KIGYO_TENPO)) %>
                        />企業CD、店舗CD
                </label>
                <label for="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_ERROR_DATE) %>">
                    <input type="radio" name="lngOutputOrder"
                        id="lngOutputOrder_<% cwStr(P_CON_OUTPUT_ORDER_ERROR_DATE) %>"
                        value="<% cwStr(P_CON_OUTPUT_ORDER_ERROR_DATE) %>"
                        <% cwStr(cfCompareToChecked(aplngOutputOrder, P_CON_OUTPUT_ORDER_ERROR_DATE)) %>
                        />エラー発生日時
                </label>
            </div>
        </td>
    </tr>

    </table>
        <span style="color:red;">※企業店舗を選択した場合、企業店舗を判定できていないデータは抽出対象外となります</span>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" id="imgReset" class="img_button right" style="margin-top: 10px;"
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

<%'ファイルダウンロード用フォーム%>
<form name="frmDownload" action="../tafb80/kensakuAjax_DownloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="strLogName" id="hidDownload_LogName" value="<% = agstrLogName %>" />
    <input type="hidden" name="strID" id="hidDownload_ID" />
    <input type="hidden" name="strWorkCreateDate" id="hidDownload_WorkCreateDate" />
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
'企業検索レイヤー用(検索条件部)
Call csCreateKigyoKensakuSearchLayerHtml_Param(True)
'店舗検索レイヤー用(検索条件部)
Call csCreateTenpoKensakuSearchLayerHtml_Param(True)

'企業検索レイヤー用(指定部)
Call csCreateKigyoSearchLayerHtml_Param(True)
'店舗検索レイヤー用(指定部)
Call csCreateTenpoSearchLayerHtml_Param(True)
'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuAssignLayer()

End Sub



Sub asCreateHtml_KensakuAssignLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuAssignLayer()
'*  機能概要    : 企業店舗指定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
<div id="divAssignLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser" id="imgCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">企業店舗指定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Assign" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Assign" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Assign" style="margin-top: 10px;">
    <form id="frmAssign" name="frmAssign">
        <table width="70%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header_search KigyoSearchAreaOpenerSecond" width="100px">
                企業
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" id="imgKigyoSearch" width="40px" height="20px" style="vertical-align: middle;" >
                <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="lngKigyo" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
                <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
                <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
                <input type="hidden" aspitignore="true" id="lngKigyo_KigyoSearch"  value="idKigyoSearch">
            </td>
        </tr>
        </table>
        <br />
        <table width="70%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="100px" id="idTenpoSearch">
                店舗
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" id="imgTenpoSearch" width="40px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="lngTenpo" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="lngKigyo">
                <input type="hidden" aspitignore="true" id="lngTenpo_TenpoSearch"  value="idTenpoSearch">
            </td>
        </tr>
        </table>

        <div style="width: 100%">
            <input type="hidden" aspitignore="true" id="hidProcessID">
            <input type="hidden" aspitignore="true" id="hidIdx">
        <br /><br />
            <span style="color:red;">※選択した企業、店舗は再取込指示実行時に更新が行われます</span>
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" name="imgAssign_TempSave" class="img_button right" style="margin: 10px 10px 0px 0px;"
             onclick="asTempSave();" alt="一時保存" title="一時保存" />
        </div>
    </form>
    </div>
</div>

<%
End Sub
%>
