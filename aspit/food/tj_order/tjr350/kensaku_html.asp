<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xIdx

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:720px">
    <div id="divSabunSearchMessage" class="forMessage" style="text-align:center;margin-top:10px;margin-bottom:15px;display:none;">
    </div>
    <input type="hidden" id="hidSabunRirekiId" value="0" />
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            <% cwStr(aplbltextNohinYoteiDate) %>
        </td>
        <td class="cell_field" colspan="3">
            <% If apblnIsAspit Then %>
                <input class="txtNum5" id="dateNouhinYoteiDateFrom_Y" type="text" maxlength="4" value="<% = cfYear(apdateNouhinYoteiDateFrom) %>">
            <% Else %>
                <select id="dateNouhinYoteiDateFrom_Y" name="dateNouhinYoteiDateFrom" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinYoteiDateFrom), NULL) %>
                </select>
            <% End If %>年
            <select id="dateNouhinYoteiDateFrom_M" name="dateNouhinYoteiDateFrom" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinYoteiDateFrom), NULL) %>
            </select>月
            <select id="dateNouhinYoteiDateFrom_D" name="dateNouhinYoteiDateFrom" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinYoteiDateFrom), NULL) %>
            </select>日
            <span id="dateNouhinYoteiDateFrom_W">　</span>
            <img id="imgNouhinYoteiDateFrom_Calender" name="imgNouhinYoteiDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            <img id="imgNouhinYoteiDateFrom_Calender_dis" name="imgNouhinYoteiDateFrom_Calender_dis" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
            <input type="hidden" id="dateNouhinYoteiDateTo_Y" aspitdate="true"/>
            <input type="hidden" id="dateNouhinYoteiDateTo_M" aspitdate="true"/>
            <input type="hidden" id="dateNouhinYoteiDateTo_D" aspitdate="true"/>
            <span id="spanNouhinYoteiDateTo_YMD"></span>
            <span id="dateNouhinYoteiDateTo_W">　</span>
        </td>
    </tr>
	<% If apblnEigyoshoResultFlg Then %>
	<tr>
		<td id="tdEigyoshoSearchArea" class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
			営業所名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idEigyoshoSelector" class="sel_100per">
			</select>
			<input type="hidden" aspitignore="true" id="idEigyoshoSelector_9999AllAnd0None"  value="1">
		</td>
	</tr>
	<%End If %>
    <tr>
        <td id="tdKigyoSearchArea" class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki">
            企業
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngKigyo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngKigyo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">

            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngKigyo_IdEigyoshoSelect"  value="idEigyoshoSelector">
        </td>
    </tr>
    <tr id="trDispJoken">
        <td class="cell_header">
            表示条件
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_TENPO) %>">
                <input type="radio" name="lngDispJoken"
                    id="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_TENPO) %>"
                    value="<% cwStr(P_CON_DISP_JOKEN_TENPO) %>"
                    <% cwStr(cfCompareToChecked(aplngDispJoken, P_CON_DISP_JOKEN_TENPO)) %>
                    />店舗別
            </label>
            <label for="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_SHOKUZAI) %>">
                <input type="radio" name="lngDispJoken"
                    id="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_SHOKUZAI) %>"
                    value="<% cwStr(P_CON_DISP_JOKEN_SHOKUZAI) %>"
                    <% cwStr(cfCompareToChecked(aplngDispJoken, P_CON_DISP_JOKEN_SHOKUZAI)) %>
                    />食材別
            </label>
            <label for="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_BUNRUI) %>">
                <input type="radio" name="lngDispJoken"
                    id="lngDispJoken_<% cwStr(P_CON_DISP_JOKEN_BUNRUI) %>"
                    value="<% cwStr(P_CON_DISP_JOKEN_BUNRUI) %>"
                    <% cwStr(cfCompareToChecked(aplngDispJoken, P_CON_DISP_JOKEN_BUNRUI)) %>
                    />分類別
            </label>
        </td>
    </tr>
    <tr id="trOutputKubun" style="display:none;">
        <td class="cell_header">
            出力区分
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngOutputKubun_<% cwStr(P_CON_OUTPUT_KUBUN_KIGYO) %>">
                <input type="radio" name="lngOutputKubun"
                    id="lngOutputKubun_<% cwStr(P_CON_OUTPUT_KUBUN_KIGYO) %>"
                    value="<% cwStr(P_CON_OUTPUT_KUBUN_KIGYO) %>"
                    <% cwStr(cfCompareToChecked(aplngOutputKubun, P_CON_OUTPUT_KUBUN_KIGYO)) %>
                    />企業単位
            </label>
            <label for="lngOutputKubun_<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>">
                <input type="radio" name="lngOutputKubun"
                    id="lngOutputKubun_<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>"
                    value="<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>"
                    <% cwStr(cfCompareToChecked(aplngOutputKubun, P_CON_OUTPUT_KUBUN_TENPO)) %>
                    />店舗単位
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示単位
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngDispTanni_<% cwStr(P_CON_DISP_TANNI_TANKA) %>">
                <input type="radio" name="lngDispTanni"
                    id="lngDispTanni_<% cwStr(P_CON_DISP_TANNI_TANKA) %>"
                    value="<% cwStr(P_CON_DISP_TANNI_TANKA) %>"
                    <% cwStr(cfCompareToChecked(aplngDispTanni, P_CON_DISP_TANNI_TANKA)) %>
                    />単価単位
            </label>
            <label for="lngDispTanni_<% cwStr(P_CON_DISP_TANNI_HACCHU) %>">
                <input type="radio" name="lngDispTanni"
                    id="lngDispTanni_<% cwStr(P_CON_DISP_TANNI_HACCHU) %>"
                    value="<% cwStr(P_CON_DISP_TANNI_HACCHU) %>"
                    <% cwStr(cfCompareToChecked(aplngDispTanni, P_CON_DISP_TANNI_HACCHU)) %>
                    />発注単位
            </label>
        </td>
    </tr>
    <tr id="trSabunOutput" style="display:none;">
        <td class="cell_header">
            差分出力
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngSabunOutput_<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>">
                <input type="radio" name="lngSabunOutput"
                    id="lngSabunOutput_<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>"
                    value="<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>"
                    <% cwStr(cfCompareToChecked(aplngSabunOutput, P_CON_SABUN_OUTPUT_ALL)) %>
                    />納品日別
            </label>
            <label for="lngSabunOutput_<% cwStr(P_CON_SABUN_OUTPUT_SABUN_ONLY) %>">
                <input type="radio" name="lngSabunOutput"
                    id="lngSabunOutput_<% cwStr(P_CON_SABUN_OUTPUT_SABUN_ONLY) %>"
                    value="<% cwStr(P_CON_SABUN_OUTPUT_SABUN_ONLY) %>"
                    <% cwStr(cfCompareToChecked(aplngSabunOutput, P_CON_SABUN_OUTPUT_SABUN_ONLY)) %>
                    />食材別
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            <table width="100%">
                <tr>
                    <td style="width:33%;">

                    </td>
                    <td class="cell_center" style="color:white;">
                        詳細条件
                    </td>
                    <td style="width:33%;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_OPEN) %>" alt="検索オプションを開く" id="imgBtnSearchDetail" name="imgBtnSearchDetail" class="img_button img_right" style="display:inline"/>
                    </td>
                </tr>
            </table>
        </td>
    </tr>
    </table>
    <table width="100%" id="tblSearchOption" class="tbl_radius tbl_shadow tbl_border nodisp">
    <tr>
        <td class="cell_header" width="120px">
            業者食材コード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idGyoshaShokuzaiCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strGyoshaShokuzaiCodeFrom" class="txtAlphabet txtNum13 txt_left" maxlength="13"
                 value="<% cwStr(apstrGyoshaShokuzaiCodeFrom) %>" />
            </div>
            <div id="idGyoshaShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strGyoshaShokuzaiCode" class="txtCode"><% cwStr(apstrGyoshaShokuzaiCode) %></textarea>
                <input type="hidden" id="strGyoshaShokuzaiCodeTemp" />
            </div>
            <div id="idGyoshaShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strGyoshaShokuzaiCodeTo" class="txtAlphabet txtNum13 txt_left" maxlength="13"
                 value="<% cwStr(apstrGyoshaShokuzaiCodeTo) %>" disabled />
            </div>
            <div id="idGyoshaShokuzaiCodeShiteiMethod" class="left">
                <label for="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngGyoshaShokuzaiCodeShiteiMethod"
                     id="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngGyoshaShokuzaiCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngGyoshaShokuzaiCodeShiteiMethod"
                     id="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngGyoshaShokuzaiCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngGyoshaShokuzaiCodeShiteiMethod"
                     id="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngGyoshaShokuzaiCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngGyoshaShokuzaiCodeShiteiMethod"
                     id="lngGyoshaShokuzaiCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngGyoshaShokuzaiCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            名称
        </td>
        <td class="cell_field" colspan="3">
            <input type="text" id="strGyoshaShokuzaiName" class="txtName" maxlength="30"
             value="<% cwStr(apstrGyoshaShokuzaiName) %>" />
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            配送ルートグループ
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngHaisouRouteGroupCode" class="sel_100per">
            </select>
			<input type="hidden" aspitignore="true" id="lngHaisouRouteGroupCode_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngHaisouRouteGroupCode_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="lngHaisouRouteGroupCode_IdEigyoshoSelect"  value="idEigyoshoSelector">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            配送ルート
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngHaisouRouteCode" class="sel_100per">
            </select>
			<input type="hidden" aspitignore="true" id="lngHaisouRouteCode_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngHaisouRouteCode_FlagNoSelect"  value="2">
    		<input type="hidden" aspitignore="true" id="lngHaisouRouteCode_IdEigyoshoSelect"  value="idEigyoshoSelector">
			<input type="hidden" aspitignore="true" id="lngHaisouRouteCode_DataType"  value="TJR350">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            仕分グループ
        </td>
        <td class="cell_field" colspan="3">
            <select id="lngShiwakeGroupCode" class="sel_100per">
            </select>
			<input type="hidden" aspitignore="true" id="lngShiwakeGroupCode_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngShiwakeGroupCode_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="lngShiwakeGroupCode_IdEigyoshoSelect"  value="idEigyoshoSelector">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            配送パターン
        </td>
        <td class="cell_field" colspan="2"  style="border:none;">
            <select id="lngHaisouPatternCode" class="sel_100per">
            </select>
		    <input type="hidden" id="lngHaisouPatternCode_InitValue"     value="<% cwStr(-999) %>">
		    <input type="hidden" id="lngHaisouPatternCode_FlagNoSelect"  value="<% cwStr(2) %>" >
		    <input type="hidden" id="lngHaisouPatternCode_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>" >
		    <input type="hidden" id="lngHaisouPatternCode_CouplingType"     value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>" >
		    <input type="hidden" id="lngHaisouPatternCode_IdKigyoSelect" value="lngKigyo" >
		    <input type="hidden" id="lngHaisouPatternCode_SpecialValueType" value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
		    <input type="hidden" id="lngHaisouPatternCode_ReferHacchuControl"  value="1" /> 
        </td>
        <td  class="cell_field" style="width:250px;border:none;">
            <label for="intKaiPageHaisouPattern_<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_OFF) %>">
				<input type="radio" name="intKaiPageHaisouPattern"
				 id="intKaiPageHaisouPattern_<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_OFF) %>"
				 value="<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_OFF) %>"
				 <% = cfCompareToChecked(aplngKaiPageHaisouPattern, P_CON_KAI_PAGE_HAISOU_PATTERN_OFF) %>
				 />配送パターンごとに改ページしない
			</label>
			<br />
			<label for="intKaiPageHaisouPattern_<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_ON) %>">
				<input type="radio" name="intKaiPageHaisouPattern"
				 id="intKaiPageHaisouPattern_<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_ON) %>"
				 value="<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_ON) %>"
				 <% = cfCompareToChecked(aplngKaiPageHaisouPattern, P_CON_KAI_PAGE_HAISOU_PATTERN_ON) %>
				 />配送パターンごとに改ページする
			</label>
        </td>
    </tr>
    </table>
    <div style="color:red;text-align:center;margin-top:10px;">
    絞り込みにより表示されなかった食材は「未確認」となります。<br />
    詳細条件を変更し、「未確認」の食材が表示対象となった場合、「差分」扱いとなります。
    </div>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>

    <%'営業所セレクトボックス表示フラグ用hidden項目%>
    <input type="hidden" id="blnEigyoshoResultFlg"      value="<%= cfIIf(apblnEigyoshoResultFlg, 1, 0) %>" />
    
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

<%'ファイルダウンロード用フォーム%>
<form name="frmDownload_DownloadExecuteHistoryLayer" action="../tjr350/kensakuAjax_SearchExecute_DownloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="strLogName" id="hidDownloadExecuteHistoryLayer_LogName" value="<% = agstrLogName %>" />
    <input type="hidden" name="strShoriId" id="hidDownloadExecuteHistoryLayer_ShoriId" />
</form>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
'営業所検索レイヤー用
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(False)

'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(True)

'--------------------------------------------------
' 実行履歴レイヤ
'--------------------------------------------------
Call asCreateHtml_SearchExecuteHistoryLayer()
    
'--------------------------------------------------
' 履歴確認/条件変更レイヤ
'--------------------------------------------------
Call asCreateHtml_SearchExecuteHistory_JokenChangeLayer()

'--------------------------------------------------
' エラーメッセージレイヤ
'--------------------------------------------------
Call asCreateHtml_SearchExecuteErrorLayer()

End Sub



Sub asCreateHtml_SearchExecuteHistoryLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchExecuteHistoryLayer()
'*  機能概要    : 実行履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<div id="divSearchExecuteHistoryLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">検索実行履歴</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_SearchExecuteHistory" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_SearchExecuteHistory" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_SearchExecuteHistory" style="margin-top: 20px;">
    </div>
</div>

<%
End Sub


Sub asCreateHtml_SearchExecuteHistory_JokenChangeLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchExecuteHistory_JokenChangeLayer()
'*  機能概要    : 実行履歴レイヤの「履歴確認/条件変更」HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<div id="divSearchExecuteHistory_JokenChangeLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">履歴確認/条件変更</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_SearchExecuteHistory_JokenChange" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_SearchExecuteHistory_JokenChange" class="forMessage" style="text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_SearchExecuteHistory_JokenChange" style="margin-top: 20px;">
    </div>
</div>

<%
End Sub



Sub asCreateHtml_SearchExecuteErrorLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchExecuteErrorLayer()
'*  機能概要    : 実行履歴レイヤ(エラー用)のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<div id="divSearchExecuteErrorLayer" class="PopupWrapperSecond">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_SearchExecuteError" class="messageBlock" style="width:100%; padding: 45px 0px 5px 0px;">
        <div id="spanMessage_SearchExecuteError" class="forMessage" style="text-align:center;padding:0px 50px 0px 50px;"></div>
    </div>
</div>

<%
End Sub
%>
