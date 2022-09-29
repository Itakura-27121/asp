<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayerConfig.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadLayerConfig.asp
'*  機能概要    : 売上・小口現金仕訳設定 明細レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
'TODO: 後で考える
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<form id="frmShiwakeConfig_LayerConfig">
    <div class="common_search_div_title">
        <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
        <div style="float: left;">売上・小口現金仕訳設定（明細）</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
        <div style="clear:both;"></div>
    </div>
    <div id="divShiwakeConfig_LayerConfigGridContainer">
        <div id="divShiwakeConfig_LayerConfigDescription">
            <div style="text-align: center">
                <input type="button" id="btnShiwakeConfig_LayerConfigDescription" onclick="toggleDescription()" value="項目説明">
            </div>
            <div id="divShiwakeConfig_LayerConfigDescriptionContent" style="display: none;">
                <div>
                    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
                    <thead>
                        <tr>
                            <td class="cell_header cell_center">項目</td>
                            <td class="cell_header cell_center">内容</td>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td class="cell_field cell_left">
                                明細区分
                            </td>
                            <td class="cell_field cell_left">
                                設定を行う明細の種類を選択します<br>
                                ・現金、クレジット、金券、クーポン釣有、クーポン釣無、掛売、その他の支払種別<br>
                                ・小口現金科目<br>
                                ・現金過不足<br>
                                が選択可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                金券、クーポン釣<br>有無の取得先
                            </td>
                            <td class="cell_field cell_left">
                                金券、クーポン釣有、クーポン釣無の情報取得先を選択します<br>
                                ・支払明細<br>
                                ・チケット<br>
                                が選択可能<br>
                                支払明細…売上区分マスタ、売上支払明細<br>
                                チケット…チケットマスタ、チケット売上
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                設定項目
                            </td>
                            <td class="cell_field cell_left">
                                選択した明細区分により表示される項目が変わります<br>
                                現金、クレジット、掛売、その他の支払種別：現金、掛売、その他…売上区分マスタの売上区分が現金、クレジット、掛売、その他の登録内容<br>
                                金券、クーポン釣有、クーポン釣無の支払種別…金券、クーポン釣有無の取得先の選択内容により表示内容変わります<br>
                                小口現金科目…小口現金科目マスタの登録内容<br>
                                現金過不足…現金過不足（売上日報の過不足）
                            </td>
                        </tr>
                    </tbody>
                    </table>
                    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
                    <thead>
                        <tr>
                            <td class="cell_header cell_center" colspan="2">借方</td>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td class="cell_field cell_left">
                                科目
                            </td>
                            <td class="cell_field cell_left">
                                選択された設定項目により、表示される項目が変わります<br>
                                小口現金科目の場合、設定項目で選択した小口現金科目の名称がラベル表示となります<br>
                                それ以外の場合、小口現金科目がリスト表示されます
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                補助科目
                            </td>
                            <td class="cell_field cell_left">
                                補助科目を選択します<br>
                                空<br>
                                自由入力<br>
                                店舗名称<br>
                                店舗名称＋自由入力<br>
                                が選択可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                補助科目<br>自由入力
                            </td>
                            <td class="cell_field cell_left">
                                借方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                                全角20文字入力可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                部門
                            </td>
                            <td class="cell_field cell_left">
                                空<br>
                                店舗名称<br>
                                が選択可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                課区
                            </td>
                            <td class="cell_field cell_left">
                                明細区分が小口現金科目の場合に選択可能となります<br>
                                小口現金科目がリスト表示されます
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                税区分
                            </td>
                            <td class="cell_field cell_left">
                                明細区分が小口現金科目の場合に選択可能となります<br>
                                空<br>
                                対象外<br>
                                10%<br>
                                8%(軽)
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                税区分<br>名称
                            </td>
                            <td class="cell_field cell_left">
                                税区分が10%または8%(軽)選択時入力可能となります<br>
                                全角10文字入力可能<br><br><br>
                            </td>
                        </tr>
                    </tbody>
                    </table>
                    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
                    <thead>
                        <tr>
                            <td class="cell_header cell_center" colspan="2">貸方</td>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td class="cell_field cell_left">
                                科目
                            </td>
                            <td class="cell_field cell_left">
                                小口現金科目がリスト表示されます<br><br><br><br><br><br>
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                補助科目
                            </td>
                            <td class="cell_field cell_left">
                                補助科目を選択します<br>
                                空<br>
                                自由入力<br>
                                店舗名称<br>
                                店舗名称＋自由入力<br>
                                が選択可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                補助科目<br>自由入力
                            </td>
                            <td class="cell_field cell_left">
                                貸方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                                全角20文字入力可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                部門
                            </td>
                            <td class="cell_field cell_left">
                                空<br>
                                店舗名称<br>
                                が選択可能
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                課区
                            </td>
                            <td class="cell_field cell_left">
                                明細区分が小口現金科目の場合に選択可能となります<br>
                                小口現金科目がリスト表示されます
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                税区分
                            </td>
                            <td class="cell_field cell_left">
                                明細区分が小口現金科目の場合に選択可能となります<br>
                                空<br>
                                対象外<br>
                                10%<br>
                                8%(軽)
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field cell_left">
                                税区分<br>名称
                            </td>
                            <td class="cell_field cell_left">
                                税区分が10%または8%(軽)選択時入力可能となります<br>
                                全角10文字入力可能<br>
                                ※明細区分が現金の場合、課税10% or 課税8%(軽)が表示されます
                            </td>
                        </tr>
                    </tbody>
                    </table>
                </div>
            </div>
        </div>
        <div id="divShiwakeConfig_LayerConfigBaseSetting">
            <table>
            <tr><td class="cell_header cell_left">天神店</td></tr>
            </table>
            <table class="tbl_shadow tbl_border">
            <tbody>
                <tr>
                    <td class="cell_header cell_left">
                        明細区分
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option>現金</option>
                            <option>クレジット</option>
                            <option>金券</option>
                            <option>クーポン釣有</option>
                            <option>クーポン釣無</option>
                            <option>掛売</option>
                            <option>その他支払種別</option>
                            <option>小口現金科目</option>
                            <option>現金過不足</option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        金券、クーポン釣<br>有無の取得先
                    </td>
                    <td class="cell_field cell_left">
                        <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>">
                            <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>"
                             value="<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>" checked disabled />支払明細
                        </label>
                        <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>">
                            <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>"
                             value="<% cwStr(P_CON_DATA_SOURCE_TICKET) %>" disabled />チケット
                        </label>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        設定項目
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option>名称1</option>
                            <option>名称2</option>
                            <option>名称3</option>
                        </select>
                    </td>
                </tr>
            </tbody>
            </table>
        </div>
        <div id="divShiwakeConfig_LayerConfigDebitArea">
            <table>
            <tr><td class="cell_header cell_center">借方</td></tr>
            </table>
            <table class="tbl_shadow tbl_border">
            <tbody>
                <tr>
                    <td class="cell_header cell_left">
                        科目
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        補助科目
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        補助科目<br>自由入力
                    </td>
                    <td class="cell_field cell_left">
                        <input type="text" class="txt_100per" />
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        部門
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        課区
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        税区分
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        税区分名称
                    </td>
                    <td class="cell_field cell_left">
                        <input type="text" class="txt_100per" />
                    </td>
                </tr>
            </tbody>
            </table>
        </div>
        <div id="divShiwakeConfig_LayerConfigCreditArea">
            <table>
            <tr><td class="cell_header cell_center">貸方</td></tr>
            </table>
            <table class="tbl_shadow tbl_border">
            <tbody>
                <tr>
                    <td class="cell_header cell_left">
                        科目
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        補助科目
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        補助科目<br>自由入力
                    </td>
                    <td class="cell_field cell_left">
                        <input type="text" class="txt_100per" />
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        部門
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        課区
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        税区分
                    </td>
                    <td class="cell_field cell_left">
                        <select class="sel_100per">
                            <option></option>
                        </select>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header cell_left">
                        税区分名称
                    </td>
                    <td class="cell_field cell_left">
                        <input type="text" class="txt_100per" />
                    </td>
                </tr>
            </tbody>
            </table>
        </div>
        <div id="divShiwakeConfig_LayerConfigButtonArea">
            <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgShiwakeConfig_Save" alt="保存" class="img_button" onclick="onClickShiwakeConfig_Save();" />
        </div>
    </div>
</form>
<%
End Sub
%>
