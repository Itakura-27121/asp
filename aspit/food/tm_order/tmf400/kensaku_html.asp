<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 24.4.9   V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 横尾
'************************************************************************
    Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:810px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            仕入先コード
        </td>
        <td class="cell_field">
            <div id="idShiiresakiCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strShiiresakiCodeFrom" class="txtAlphabet txtNum8" maxlength="8"
                 value="" />
            </div>
            <div id="idShiiresakiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strShiiresakiCodeTo" class="txtAlphabet txtNum8" maxlength="8"
                 value="" disabled />
            </div>
            <div id="idShiiresakiCodeShiteiMethod" class="left">
                <label for="intShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intShiiresakiCodeShiteiMethod"
                     id="intShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="intShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intShiiresakiCodeShiteiMethod"
                     id="intShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            自社仕入先コード
        </td>
        <td class="cell_field">
            <div id="idMyShiiresakiCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strJishaShiiresakiCodeFrom" class="txtAlphabet txtNum8" maxlength="8"
                 value="" />
            </div>
            <div id="idJishaShiiresakiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strJishaShiiresakiCodeTo" class="txtAlphabet txtNum8" maxlength="8"
                 value="" disabled />
            </div>
            <div id="idJishaShiiresakiCodeShiteiMethod" class="left">
                <label for="intJishaShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intJishaShiiresakiCodeShiteiMethod"
                     id="intJishaShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintJishaShiiresakiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="intJishaShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intJishaShiiresakiCodeShiteiMethod"
                     id="intJishaShiiresakiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintJishaShiiresakiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            仕入先名
        </td>
        <td class="cell_field">
            <div id="idShiiresakiNameText" class="left">
                <input type="text" id="strShiiresakiName" style="width:340px;" maxlength="50"
                 value="" />
            </div>
            <div id="idShiiresakiNameShiteiMethod" class="left" style="margin-left:15px;">
                <label for="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>">
                    <input type="radio" name="intShiiresakiNameShiteiMethod"
                     id="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiNameMethod, G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)) %>
                     />部分一致
                </label>
                <label for="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>">
                    <input type="radio" name="intShiiresakiNameShiteiMethod"
                     id="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiNameMethod, G_CON_NAME_SHITEI_METHOD_EXACT_MATCH)) %>
                     />完全一致
                </label>
                <label for="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>">
                    <input type="radio" name="intShiiresakiNameShiteiMethod"
                     id="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiNameMethod, G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH)) %>
                     />前方一致
                </label>
                <label for="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>">
                    <input type="radio" name="intShiiresakiNameShiteiMethod"
                     id="intShiiresakiNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                     <% cwStr(cfCompareToChecked(apintShiiresakiNameMethod, G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH)) %>
                     />後方一致
                </label>
            </div>
        </td>
    </tr>
  <tr>
        <td class="cell_header" width="120px">
             設定有無
        </td>
        <td class="cell_field">
            <div id="idSettingShiteiMethod" class="left">
                <label for="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_EXISTS) %>">
                    <input type="radio" name="intSettingShiteiMethod"
                     id="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_EXISTS) %>"
                     value="<% cwStr(P_CON_SETTING_EXISTS) %>"
                     <% cwStr(cfCompareToChecked(apintSettingMethod, P_CON_SETTING_EXISTS)) %>
                     />設定済
                </label>
                <label for="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_NONE) %>">
                    <input type="radio" name="intSettingShiteiMethod"
                     id="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_NONE) %>"
                     value="<% cwStr(P_CON_SETTING_NONE) %>"
                     <% cwStr(cfCompareToChecked(apintSettingMethod, P_CON_SETTING_NONE)) %>
                     />未設定
                </label>
                <label for="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_ALLSETTING) %>">
                    <input type="radio" name="intSettingShiteiMethod"
                     id="intSettingShiteiMethod_<% cwStr(P_CON_SETTING_ALLSETTING) %>"
                     value="<% cwStr(P_CON_SETTING_ALLSETTING) %>"
                     <% cwStr(cfCompareToChecked(apintSettingMethod, P_CON_SETTING_ALLSETTING)) %>
                     />全て
                </label>
            </div>
        </td>
    </tr>
   <tr>
        <td class="cell_header" width="120px">
            表示順
        </td>
        <td class="cell_field">
            <div id="idHyojijunShiteiMethod" class="left">
                <label for="intHyojijunShiteiMethod_<% cwStr(P_CON_HYOJIJUN_SHIIRESAKI) %>">
                    <input type="radio" name="intHyojijunShiteiMethod"
                     id="intHyojijunShiteiMethod_<% cwStr(P_CON_HYOJIJUN_SHIIRESAKI) %>"
                     value="<% cwStr(P_CON_HYOJIJUN_SHIIRESAKI) %>"
                     <% cwStr(cfCompareToChecked(apintHyojijunMethod, P_CON_HYOJIJUN_SHIIRESAKI)) %>
                     />仕入先CD順
                </label>
                <label for="intHyojijunShiteiMethod_<% cwStr(P_CON_HYOJIJUN_JISHA_SHIIRESAKI) %>">
                    <input type="radio" name="intHyojijunShiteiMethod"
                     id="intHyojijunShiteiMethod_<% cwStr(P_CON_HYOJIJUN_JISHA_SHIIRESAKI) %>"
                     value="<% cwStr(P_CON_HYOJIJUN_JISHA_SHIIRESAKI) %>"
                     <% cwStr(cfCompareToChecked(apintHyojijunMethod, P_CON_HYOJIJUN_JISHA_SHIIRESAKI)) %>
                     />自社仕入先CD順
                </label>
            </div>
            <div style="margin-left:270px;">
                <label for="blnPrecedence">
                    <input type="checkbox" id="blnPrecedence" value="1" <% cwStr(cfIIf(apblnPrecedence, "checked", "")) %> />
                    設定済を優先とする
                </label>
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
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmSetting" />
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
' 設定登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuSettingLayer()

'--------------------------------------------------
' 食材検索レイヤ
'--------------------------------------------------
Call asCreateHtml_ShokuzaiKensakuLayer()

'--------------------------------------------------
' 店舗検索レイヤ
'--------------------------------------------------
 Call csCreateTenpoSearchLayerHtml_Param(True)


End Sub



Sub asCreateHtml_KensakuSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuSettingLayer()
'*  機能概要    : 企業仕入先設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>
<div id="divSettingLayer" class="PopupWrapper" style="width:820px;">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">企業仕入先設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Setting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 10px 0px;text-align:center;">
        <div id="spanMessage_Setting" class="forMessage"></div>
        <img src="<% cwStr(G_CON_IMG_BTN_SHOKUZAI_SHONIN_ROUTE_SETTING) %>" id="imgShokuzaiShoninRouteSetting_NewMasterRegist" name="imgShokuzaiShoninRouteSetting_NewMasterRegist" 
          class="img_button nodisp" style="padding-top:10px;" alt="食材承認ルート設定画面へ" title="食材承認ルート設定画面へ" />
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Setting" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub


Sub asCreateHtml_ShokuzaiKensakuLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuSettingLayer()
'*  機能概要    : 食材検索レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
<div id="divShokuzaiKensakuLayer" class="PopupWrapperSecond">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">食材検索</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_ShokuzaiKensaku" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_ShokuzaiKensaku" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_ShokuzaiKensaku" style="margin-top: 10px;">
    </div>
</div>
<%
End Sub

%>
