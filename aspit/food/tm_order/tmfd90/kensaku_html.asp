<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）by 村山
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div style="color: red;margin-left:20px;">
    ※「基本設定」で設定・変更した仕入先情報は全企業に反映します。<br />
        　ただし、各企業個別の設定画面で請求元情報を編集した場合はそちらが優先されます。
</div>

<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:810px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" style="width: 120px">
            表示件数
        </td>
        <td class="cell_field">
            <select id="lngMeisaiDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>

    <tr>
        <td class="cell_header">
            <span>
                企業コード
            </span>
        </td>
        <td class="cell_field" colspan="3">
            <div id="idKigyoCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strKigyoCodeFrom" class="txtAlphabet txtNum8" maxlength="8"
                 value="<% cwStr(apstrKigyoCodeFrom) %>" />
            </div>
            <div id="idKigyoCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strKigyoCodeTo" class="txtAlphabet txtNum8" maxlength="8"
                 value="<% cwStr(apstrKigyoCodeTo) %>" disabled />
            </div>
            <div id="idKigyoCodeShiteiMethod" class="left">
                <label for="lngKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngKigyoCodeShiteiMethod"
                     id="lngKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoCodeShiteiMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>

                <label for="lngKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngKigyoCodeShiteiMethod"
                     id="lngKigyoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoCodeShiteiMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            <span>
               企業名
            </span>
        </td>
        <td class="cell_field">
            <div id="idKigyoNameText" class="left">
                <input type="text" id="strKigyoName" style="width:340px;" maxlength="50"
                 value="" />
            </div>
            <div id="idKigyoNameShiteiMethod" class="right" style="margin-left:15px;">
                <label for="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>">
                    <input type="radio" name="intKigyoNameShiteiMethod"
                     id="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoNameShiteiMethod, G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)) %>
                     />部分一致
                </label>
                <label for="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>">
                    <input type="radio" name="intKigyoNameShiteiMethod"
                     id="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoNameShiteiMethod, G_CON_NAME_SHITEI_METHOD_EXACT_MATCH)) %>
                     />完全一致
                </label>
                <label for="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>">
                    <input type="radio" name="intKigyoNameShiteiMethod"
                     id="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoNameShiteiMethod, G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH)) %>
                     />前方一致
                </label>
                <label for="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>">
                    <input type="radio" name="intKigyoNameShiteiMethod"
                     id="intKigyoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                     value="<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                     <% cwStr(cfCompareToChecked(aplngKigyoNameShiteiMethod, G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH)) %>
                     />後方一致
                </label>
            </div>

        </td>
    </tr>
    <tr>
        <td class="cell_header">
             設定有無
        </td>
        <td class="cell_field">
            <div id="idSettingShiteiMethod" class="left">
                <label for="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_EXISTS) %>">
                    <input type="radio" name="lngSettingShiteiMethod"
                     id="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_EXISTS) %>"
                     value="<% cwStr(P_CON_SETTING_EXISTS) %>"
                     <% cwStr(cfCompareToChecked(aplngSettingMethod, P_CON_SETTING_EXISTS)) %>
                     />設定済
                </label>
                <label for="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_NONE) %>">
                    <input type="radio" name="lngSettingShiteiMethod"
                     id="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_NONE) %>"
                     value="<% cwStr(P_CON_SETTING_NONE) %>"
                     <% cwStr(cfCompareToChecked(aplngSettingMethod, P_CON_SETTING_NONE)) %>
                     />未設定
                </label>
                <label for="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_ALLSETTING) %>">
                    <input type="radio" name="lngSettingShiteiMethod"
                     id="lngSettingShiteiMethod_<% cwStr(P_CON_SETTING_ALLSETTING) %>"
                     value="<% cwStr(P_CON_SETTING_ALLSETTING) %>"
                     <% cwStr(cfCompareToChecked(aplngSettingMethod, P_CON_SETTING_ALLSETTING)) %>
                     />全て
                </label>
            </div>
            <div>
                <label for="blnPrecedence">
                    <input type="checkbox" id="blnPrecedence" name="blnPrecedence" value="1" <% cwStr(cfIIf(apblnPrecedence, "checked", "")) %> />
                    設定済を前方に表示する
                </label>
            </div>
        </td>
    </tr>


    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_MeisaiSearch" class="img_button right" style="margin-top: 10px;"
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
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(True)
'銀行検索レイヤ用
Call csCreateLayerHtml_BankSearch()
'銀行支店検索レイヤ用
Call csCreateLayerHtml_BankBranchSearch()

'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuInsertLayer()

'--------------------------------------------------
' 基本設定レイヤ
'--------------------------------------------------
Call asCreateHtml_BaseSettingLayer()

'--------------------------------------------------
' 取引設定レイヤ
'--------------------------------------------------
Call asCreateHtml_KigyoSettingLayer()

'--------------------------------------------------
' 営業所情報設定レイヤ
'--------------------------------------------------
Call asCreateHtml_EigyoshoInfoSettingLayer()

'--------------------------------------------------
' 営業所設定レイヤ
'--------------------------------------------------
Call asCreateHtml_EigyoshoSettingLayer()

'--------------------------------------------------
' 自社管理コード設定レイヤ
'--------------------------------------------------
Call asCreateHtml_JishaKanriCodeSettingLayer()

'--------------------------------------------------
' 自社管理コードダウンロード用フォーム
'--------------------------------------------------
Call asCreateHtml_JishaKanriCodeDownloadForm()

'--------------------------------------------------
' 自社管理コードアップロードレイヤ
'--------------------------------------------------
Call asCreateHtml_JishaKanriCodeUploadSettingLayer()

End Sub

Sub asCreateHtml_BaseSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BaseSettingLayer()
'*  機能概要    : 基本設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<div id="divBaseSettingLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">基本設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_BaseSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_BaseSetting" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divBase_Setting" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub

Sub asCreateHtml_KigyoSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoSettingLayer()
'*  機能概要    : 取引設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<div id="divKigyoSettingLayer_main" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <img src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" alt="戻る" title="戻る" class="img_right img_button displayNone" name="imgCmdBack_JishaKanri">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">取引設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_KigyoSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_KigyoSetting" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Setting" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub

Sub asCreateHtml_EigyoshoInfoSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_EigyoshoInfoSettingLayer()
'*  機能概要    : 営業所情報設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<div id="divEigyoshoInfoSettingLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond" style="margin-right: 775px;">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">営業所情報設定</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divEigyoshoInfo_Setting" style="margin-top: 10px;">
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_EigyoshoInfoSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_EigyoshoInfoSetting" class="forMessage"></div>
    </div>
</div>

<%
End Sub

Sub asCreateHtml_EigyoshoSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_EigyoshoSettingLayer()
'*  機能概要    : 営業所設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<div id="divEigyoshoSettingLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">営業所設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_EigyoshoSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_EigyoshoSetting" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divEigyosho_Setting" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub

Sub asCreateHtml_JishaKanriCodeSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeSettingLayer()
'*  機能概要    : 自社管理コード設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
<div id="divJishaKanriCodeSettingLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">自社管理コード設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_JishaKanriCodeSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_JishaKanriCodeSetting" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divJishaKanriCode_Setting" style="margin-top: 10px;"></div>
</div>

<%
End Sub


Sub asCreateHtml_KensakuInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuInsertLayer()
'*  機能概要    : 新規登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">新規登録レイヤ</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
    <form id="frmInsert" name="frmInsert">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="120px">
                <span>
                    コード
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="lngPrototypeCode_Insert" class="txtAlphabet txtNum8" maxlength="8"
                 value="" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span>
                    名称
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strPrototypeName_Insert" class="txtName" maxlength="30"
                 value="" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                区分
            </td>
            <td class="cell_field" nowrap>
                <span id="lngPrototypeKubun_Insert">
                <label for="lngPrototypeKubun_Insert_0">
                    <input type="radio" name="lngPrototypeKubun_Insert" id="lngPrototypeKubun_Insert_0" value="0"
                     checked
                     />0
                </label>
                <label for="lngPrototypeKubun_Insert_1">
                    <input type="radio" name="lngPrototypeKubun_Insert" id="lngPrototypeKubun_Insert_1" value="1"
                     />1
                </label>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                数量
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="lngPrototypeAmount_Insert" class="txtNum8" maxlength="8"
                 value="0" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                倍率
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="curPrototypeRate_Insert" class="txtNum8" maxlength="8"
                 value="1" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                ファイル名
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strPrototypeFileName_Insert" style="width: 215px;" maxlength="100"
                 value="" />
            </td>
        </tr>
        </table>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="入力リセット" title="入力リセット" />
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgInsert_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
    </form>
    </div>
</div>

<%
End Sub

Sub asCreateHtml_JishaKanriCodeDownloadForm()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeSettingLayer()
'*  機能概要    : 自社管理コードダウンロード用のレイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>

<% 'CSVファイルダウンロード用フォーム' %>
<form name="frmJishaKanriCodeCsvDownload" id="frmJishaKanriCodeCsvDownload" action="./default.asp" method="POST" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriModeCSV" name="hidShoriModeCSV" value="<% cwStr(P_CON_SHORI_MODE_CSV_DOWNLOAD) %>">
	<input type="hidden" name="hidShiireCd_download" id="hidShiireCd_download" value="<% =aplngLogonShiiresakiCd %>" />
	<input type="hidden" name="hidKigyoCd_download" id="hidKigyoCd_download" value="" />
	<input type="hidden" name="hidTenpoCd_download" id="hidTenpoCd_download" value="" />
	<input type="hidden" name="hidBumonCd_download" id="hidBumonCd_download" value="" />
	<input type="hidden" name="hidLogName"	  id="hidLogName"	 value="<% cwStr(agstrLogName) %>" />
</form>

<%
End Sub

Sub asCreateHtml_JishaKanriCodeUploadSettingLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeUploadSettingLayer()
'*  機能概要    : 自社管理コードアップロードレイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
<div id="divJishaKanriCodeUploadLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">自社管理コードアップロード</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_JishaKanriCodeUploadLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_JishaKanriCodeUploadLayer" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divJishaKanriCode_UploadLayer" style="margin-top: 10px;"></div>
</div>

<%
End Sub
%>