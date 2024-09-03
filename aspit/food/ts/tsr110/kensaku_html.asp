<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<%'画面リロード用フォーム%>
<form name="frmReload" action="./kensaku_html.asp" method="POST" target="_self" onsubmit="return false">
	<!--ダウンロード条件用hidden項目-->
	<input type="hidden" id="hidMonthCnt" name="hidMonthCnt" value>
	<input type="hidden" id="hidWorkCreateDate" name="hidWorkCreateDate" value>
    <input type="hidden" id="hidJissekiKingaku" name="hidJissekiKingaku" value>
    <input type="hidden" id="hidJissekiSuryo" name="hidJissekiSuryo" value>
    <input type="hidden" id="hidJissekiHeikinTanka" name="hidJissekiHeikinTanka" value>
    <input type="hidden" id="hidblnHyojiTanka_Honbu" name="hidblnHyojiTanka_Honbu" value>
    <input type="hidden" id="hidblnHyojiTanka_Tenpo" name="hidblnHyojiTanka_Tenpo" value>
</form>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            仕入日
        </td>
        <td class="cell_field" colspan="3">
            <% If apblnIsAspit Then %>
                <input class="txtNum5" id="dateShiireDateFrom_Y" type="text" maxlength="4" value="<% = cfYear(apdateShiireDateFrom) %>">
            <% Else %>
                <select id="dateShiireDateFrom_Y" >
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiireDateFrom), NULL) %>
                </select>
            <% End If %>
            <span style="vertical-align:sub;">年</span>
            <select id="dateShiireDateFrom_M" >
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiireDateFrom), NULL) %>
            </select>
            <span style="vertical-align:sub;">月</span>
            　～　
            <% If apblnIsAspit Then %>
                <input class="txtNum5" id="dateShiireDateTo_Y" type="text" maxlength="4" value="<% = cfYear(apdateShiireDateTo) %>">
            <% Else %>
                <select id="dateShiireDateTo_Y">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShiireDateTo), NULL) %>
                </select>
            <% End If %>
            <span style="vertical-align:sub;">年</span>
            <select id="dateShiireDateTo_M">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShiireDateTo), NULL) %>
            </select>
            <span style="vertical-align:sub;">月まで　（最大期間13カ月）</span>
        </td>
    </tr>
    <tr>
        <% If Not apblnIsTenpo Then %>
            <td class="cell_header"  width="120px">
                出力単位
            </td>
            <td class="cell_field" width="280px">
                <label for="lngSyutsuryokuTanni_<% cwStr(P_CON_SYUTSURYOKU_CHIKUBETSU) %>">
                    <input type="radio" name="lngSyutsuryokuTanni"
                        id="lngSyutsuryokuTanni_<% cwStr(P_CON_SYUTSURYOKU_CHIKUBETSU) %>"
                        value="<% cwStr(P_CON_SYUTSURYOKU_CHIKUBETSU) %>"
                        <% cwStr(cfCompareToChecked(aplngSyutsuryokuTanni, P_CON_SYUTSURYOKU_CHIKUBETSU)) %>
                        />地区別
                </label>
                <label for="lngSyutsuryokuTanni_<% cwStr(P_CON_SYUTSURYOKU_GYOTAIBETSU) %>">
                    <input type="radio" name="lngSyutsuryokuTanni"
                        id="lngSyutsuryokuTanni_<% cwStr(P_CON_SYUTSURYOKU_GYOTAIBETSU) %>"
                        value="<% cwStr(P_CON_SYUTSURYOKU_GYOTAIBETSU) %>"
                        <% cwStr(cfCompareToChecked(aplngSyutsuryokuTanni, P_CON_SYUTSURYOKU_GYOTAIBETSU)) %>
                        />業態別
                </label>
            </td>
        <% End If %>
        <% If (Not apblnIsTenpo) Or apblnIsBumonExist Then %>
            <td class="cell_header"  width="100px">
                明細単位
            </td>
            <td class="cell_field" <% cwStr(cfIIf( apblnIsTenpo,"colspan=3","")) %>>
                    <label for="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_TENPO) %>">
                        <input type="radio" name="lngMeisaiTanni"
                            id="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_TENPO) %>"
                            value="<% cwStr(P_CON_MEISAI_TENPO) %>"
                            <% cwStr(cfCompareToChecked(aplngMeisaiTanni, P_CON_MEISAI_TENPO)) %>
                            /><% cwStr(cfIIf(apblnIsBumonExist,"店舗","有")) %>
                    </label>
                <% If apblnIsBumonExist Then %>
                    <label for="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_BUMON) %>">
                        <input type="radio" name="lngMeisaiTanni"
                            id="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_BUMON) %>"
                            value="<% cwStr(P_CON_MEISAI_BUMON) %>"
                            <% cwStr(cfCompareToChecked(aplngMeisaiTanni, P_CON_MEISAI_BUMON)) %>
                            />部門
                    </label>
                    <label for="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_TENPOBUMON) %>">
                        <input type="radio" name="lngMeisaiTanni"
                            id="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_TENPOBUMON) %>"
                            value="<% cwStr(P_CON_MEISAI_TENPOBUMON) %>"
                            <% cwStr(cfCompareToChecked(aplngMeisaiTanni, P_CON_MEISAI_TENPOBUMON)) %>
                            />店舗/部門
                    </label>
                <% End If %>
                <% If Not apblnIsTenpo Then %>
                    <label for="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_NASHI) %>">
                        <input type="radio" name="lngMeisaiTanni"
                            id="lngMeisaiTanni_<% cwStr(P_CON_MEISAI_NASHI) %>"
                            value="<% cwStr(P_CON_MEISAI_NASHI) %>"
                            <% cwStr(cfCompareToChecked(aplngMeisaiTanni, P_CON_MEISAI_NASHI)) %>
                            />無
                    </label>
                <% End If %>
            </td>
        <% End If %>
    </tr>
    <% If Not apblnIsTenpo Then %>
        <tr>
            <td class="cell_header">
                <span id="lblChikuOrGyotaiKei">地区計</span>
            </td>
            <td class="cell_field">
                <label for="lngChikuKei_<% cwStr(P_CON_CHIKUKEI_ARI) %>">
                    <input type="radio" name="lngChikuKei"
                        id="lngChikuKei_<% cwStr(P_CON_CHIKUKEI_ARI) %>"
                        value="<% cwStr(P_CON_CHIKUKEI_ARI) %>"
                        <% cwStr(cfCompareToChecked(aplngChikuKei, P_CON_CHIKUKEI_ARI)) %>
                        />有
                </label>
                <label for="lngChikuKei_<% cwStr(P_CON_CHIKUKEI_NASHI) %>">
                    <input type="radio" name="lngChikuKei"
                        id="lngChikuKei_<% cwStr(P_CON_CHIKUKEI_NASHI) %>"
                        value="<% cwStr(P_CON_CHIKUKEI_NASHI) %>"
                        <% cwStr(cfCompareToChecked(aplngChikuKei, P_CON_CHIKUKEI_NASHI)) %>
                        />無
                </label>
            </td>
            <td class="cell_header">
                総合計
            </td>
            <td class="cell_field">
                <label for="lngSouGoukei_<% cwStr(P_CON_SOUGOUKEI_ARI) %>">
                    <input type="radio" name="lngSouGoukei"
                        id="lngSouGoukei_<% cwStr(P_CON_SOUGOUKEI_ARI) %>"
                        value="<% cwStr(P_CON_SOUGOUKEI_ARI) %>"
                        <% cwStr(cfCompareToChecked(aplngSouGoukei, P_CON_SOUGOUKEI_ARI)) %>
                        />有
                </label>
                <label for="lngSouGoukei_<% cwStr(P_CON_SOUGOUKEI_NASHI) %>">
                    <input type="radio" name="lngSouGoukei"
                        id="lngSouGoukei_<% cwStr(P_CON_SOUGOUKEI_NASHI) %>"
                        value="<% cwStr(P_CON_SOUGOUKEI_NASHI) %>"
                        <% cwStr(cfCompareToChecked(aplngSouGoukei, P_CON_SOUGOUKEI_NASHI)) %>
                        />無
                </label>
            </td>
        </tr>
    <% End If %>
    <tr>
        <td class="cell_header">
            実績種別
        </td>
        <td class="cell_field" colspan="3">
            <label for="blnIsCheck_JissekiSyubetsuKingaku">
                <input type="checkbox" id="blnIsCheck_JissekiSyubetsuKingaku" name="chkJissekiSyubetsu" value="1" <% cwStr(cfCompareToChecked(apblnJisseki_Kingaku, True)) %> />
                金額
            </label>
            <label for="blnIsCheck_JissekiSyubetsuSuryo">
                <input type="checkbox" id="blnIsCheck_JissekiSyubetsuSuryo" name="chkJissekiSyubetsu" value="1" <% cwStr(cfCompareToChecked(apblnJisseki_Suryo, True)) %> />
                数量
            </label>
            <label for="blnIsCheck_JissekiSyubetsuHeikinTanka">
                <input type="checkbox" id="blnIsCheck_JissekiSyubetsuHeikinTanka" name="chkJissekiSyubetsu" value="1" <% cwStr(cfCompareToChecked(apblnJisseki_HeikinTanka, True)) %> />
                平均単価
            </label>
        </td>
    </tr>
    <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
    <tr>
        <td class="cell_header" width="120px">
            企業名(<% cwStr(cfIIf(aplngFcMode = G_CON_FC_MODE_SEE,"R","E")) %>)
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngKigyo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header_search ShiiresakiSearchAreaOpenerSecond">
            仕入先
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngShiiresaki" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngShiiresaki" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngShiiresaki_InitValue"        value="0">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagNoSelect"     value="1">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_ValueType"        value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_IdKigyoSelect"    value="lngKigyo">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_IdTenpoSelect"    value="arrMultiTenpo">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagKeepSelected" value="0">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_FlagRefineOnlyKigyo"      value="<% cwStr(cfIIf(Not apblnIsTenpo, 1, 0)) %>"">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_ExcludeAutoKenpinKubun"   value="0">
            <input type="hidden" aspitignore="true" id="lngShiiresaki_ReferTorihikiSetting"     value="0">
        </td>
    </tr>
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="arrMultiTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 5px;" colspan="3">
            <select id="arrMultiTenpo" class="sel_100per" multiple size="5">
            </select>
            <input type="hidden" aspitignore="true" id="arrMultiTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="arrMultiTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="arrMultiTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="arrMultiTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header_search DaiBunruiSearchAreaOpenerSecond">
            食材大分類
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="arrMultiDaiBunrui" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="arrMultiDaiBunrui" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_InitValue"        value="0">
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_FlagNoSelect"     value="2">
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_ValueType"        value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_IdKigyoSelect"    value="lngKigyo">
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_IdTenpoSelect"    value="arrMultiTenpo">
            <input type="hidden" aspitignore="true" id="arrMultiDaiBunrui_FlagKeepSelected" value="1">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            食材コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strShokuzaiCodeFrom" class="txtAlphabet txtNum13" maxlength="13"
                 value="<% cwStr(apstrShokuzaiCodeFrom) %>" />
            </div>
            <div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strShokuzaiCode" class="txtCode"><% cwStr(apstrShokuzaiCode) %></textarea>
                <input type="hidden" id="strShokuzaiCodeTemp" />
            </div>
            <div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strShokuzaiCodeTo" class="txtAlphabet txtNum13" maxlength="13"
                 value="<% cwStr(apstrShokuzaiCodeTo) %>" disabled />
            </div>
            <div id="idShokuzaiCodeShiteiMethod" class="left">
                <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                     id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                     id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                     id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngShokuzaiCodeShiteiMethod"
                     id="lngShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            食材名称
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strShokuzaiName" class="txtName" maxlength="30"
             value="<% cwStr(apstrShokuzaiName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TSR110_Kouseihi')">
                構成比
            </span>
        </td>
        <td class="cell_field" width="200px"  colspan="3">
            <label for="lngKouseihi_<% cwStr(P_CON_KOUSEIHI_TENPO_TANNI) %>">
                <input type="radio" name="lngKouseihi"
                    id="lngKouseihi_<% cwStr(P_CON_KOUSEIHI_TENPO_TANNI) %>"
                    value="<% cwStr(P_CON_KOUSEIHI_TENPO_TANNI) %>"
                    <% cwStr(cfCompareToChecked(aplngKouseihi, P_CON_KOUSEIHI_TENPO_TANNI)) %>
                    />店舗単位で算出
            </label>
            <label for="lngKouseihi_<% cwStr(P_CON_KOUSEIHI_KENSAKU_HANNI) %>">
                <input type="radio" name="lngKouseihi"
                    id="lngKouseihi_<% cwStr(P_CON_KOUSEIHI_KENSAKU_HANNI) %>"
                    value="<% cwStr(P_CON_KOUSEIHI_KENSAKU_HANNI) %>"
                    <% cwStr(cfCompareToChecked(aplngKouseihi, P_CON_KOUSEIHI_KENSAKU_HANNI)) %>
                    />検索範囲内で算出
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            表示順
        </td>
        <td class="cell_field" width="*" colspan="3">
            <label for="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_TENPO) %>">
                <input type="radio" name="lngHyojijun"
                    id="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_TENPO) %>"
                    value="<% cwStr(P_CON_MEISAI_TANNI_TENPO) %>"
                    <% cwStr(cfCompareToChecked(aplngHyojijun, P_CON_MEISAI_TANNI_TENPO)) %>
                    />食材CD順
            </label>
            <label for="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_BUMON) %>">
                <input type="radio" name="lngHyojijun"
                    id="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_BUMON) %>"
                    value="<% cwStr(P_CON_MEISAI_TANNI_BUMON) %>"
                    <% cwStr(cfCompareToChecked(aplngHyojijun, P_CON_MEISAI_TANNI_BUMON)) %>
                    />金額順
            </label>
            <label for="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_TENPOBUMON) %>">
                <input type="radio" name="lngHyojijun"
                    id="lngHyojijun_<% cwStr(P_CON_MEISAI_TANNI_TENPOBUMON) %>"
                    value="<% cwStr(P_CON_MEISAI_TANNI_TENPOBUMON) %>"
                    <% cwStr(cfCompareToChecked(aplngHyojijun, P_CON_MEISAI_TANNI_TENPOBUMON)) %>
                    />数量順
            </label>
        </td>
    </tr>
    <%Call asCreateHtml_HyojiTanka()%>
    </table>
    <div style="width: 100%; height:35px;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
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
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

'仕入先検索レイヤー
Call csCreateShiiresakiSearchLayerHtml_Param(True)
'食材大分類検索レイヤー
Call csCreateDaiBunruiSearchLayerHtml_Param(True)

End Sub
%>

<%
Sub asCreateHtml_HyojiTanka()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HyojiTanka()
'*  機能概要    : 検索条件に表示単価を表示する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************

select case apstrComType
    '本部の場合
    case CON_HONBU
        apblnHyojiTanka_Flag = True
    'svrの場合
    case CON_SV
        If (apblnIsSvrExist) Then
            If apHyojiTankaDBResult.RecordTbl(0,0) and apHyojiTankaDBResult.RecordTbl(1,0) Then
                apblnHyojiTanka_Flag = True
            ElseIf apHyojiTankaDBResult.RecordTbl(0,0) Then
                apblnHyojiTanka_Honbu = True
                apblnHyojiTanka_Tenpo = False
            Else 
                apblnHyojiTanka_Honbu = False
                apblnHyojiTanka_Tenpo = True
            End If
        Else
            apblnHyojiTanka_Honbu = False
            apblnHyojiTanka_Tenpo = True
        End If
    case else
        apblnHyojiTanka_Honbu = False
        apblnHyojiTanka_Tenpo = False

End Select
%>
<%If apblnHyojiTanka_Flag Then%>
<tr>
    <td class="cell_header" width="120px">
        表示単価
    </td>
    <td class="cell_field" width="*" colspan="3">
        <label for="blnIsCheck_HyojiTankaHonbu">
            <input type="checkbox" id="blnIsCheck_HyojiTankaHonbu" name="chkHyojiTanka" <% cwStr(cfCompareToChecked(apblnHyojiTanka_Honbu, True)) %> />
                本部単価
        </label>
        <label for="blnIsCheck_HyojiTankaTenpo">
            <input type="checkbox" id="blnIsCheck_HyojiTankaTenpo" name="chkHyojiTanka" <% cwStr(cfCompareToChecked(apblnHyojiTanka_Tenpo, True)) %> />
            店舗単価
        </label>
    </td>
</tr>

<%Else%>
<input type="hidden" id="hidblnHyojiTanka_Honbu" value="<% cwStr(cfIIf(apblnHyojiTanka_Honbu,1,0)) %>" />
<input type="hidden" id="hidblnHyojiTanka_Tenpo" value="<% cwStr(cfIIf(apblnHyojiTanka_Tenpo,1,0)) %>" />
<%End If%>
<input type="hidden" id="hidblnHyojiTanka_Flag" value="<% cwStr(apblnHyojiTanka_Flag) %>" />
<%
    End Sub
%>
