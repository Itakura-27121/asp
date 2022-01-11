<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Dim xIdx

'--------------------------------------------------
' 公開処理用メッセージ部
'--------------------------------------------------
%>
<div id="idExposeMessageBlock" class="nodisp messageBlock" style="margin-top:40px; margin-bottom:20px;">
    <div class="forMessage" id="spanExposeMessage" style="width:900px; text-align:center;"></div>
</div>

<div id="divExposeMessage" class="nodisp messageBlock" >
    <marquee scrollamount="10">
	    <span class="forMessage">～ 店舗用公開データの作成中です。処理が完了するまでしばらくお待ちください。～</span>
    </marquee>
</div>

<%
'--------------------------------------------------
' ヘッダ部
'--------------------------------------------------
%>

<div id="idMenuHeader" style="width:900px;display:none;">
    <table class="tbl_radius tbl_shadow">
        <tr>
            <td class="cell_header cell_center" colspan="2">
                公開ステータス
            </td>
            <td class="cell_field cell_center" colspan="2" nowrap>
                <%cwStr(afGetExposeStatusSentence(aplngExposeStatus)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_center" style="width:50px;">
                新区分
            </td>
            <td class="cell_header cell_center" style="width:50px;">
                開始日
            </td>
            <%If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then %>
                <td class="cell_header cell_center" style="width:70px;">
                    業態コード
                </td>
                <td class="cell_header cell_center" style="width:150px;">
                    業態名称
                </td>
                <td class="cell_header cell_center" style="width:70px;">
                    ﾒﾆｭｰｺｰﾄﾞ
                </td>
                <td class="cell_header cell_center" style="width:200px;">
                    ﾒﾆｭｰ名称
                </td>
            <%Else %>
                <td class="cell_header cell_center" style="width:70px;">
                    食材コード
                </td>
                <td class="cell_header cell_center" style="width:200px;">
                    食材名称
                </td>
            <%End If%>
        </tr>
        <tr>
            <td class="cell_field cell_center" nowrap>
                <%If aplngNewOldKubun = P_CON_NEW_OLD_KUBUN_NEW Then %>
                    新
                <%End If %>
            </td>
            <td class="cell_field cell_center" nowrap>
                <%If apstrMenuStartDate <> "0000/00/00" Then %>
                    <%cwStr(apstrMenuStartDate) %>
                <%End If %>
            </td>
            <%If aplngChouriKouteiKubun = P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI Then %>
                <td class="cell_field cell_right" nowrap>
                    <%cwStr(aplngGyotaiCode) %>
                </td>
                <td class="cell_field cell_left" nowrap>
                    <%cwStr(apstrGyotaiName) %>
                </td>
            <%End If%>
            <td class="cell_field cell_left" nowrap>
                <%cwStr(apstrMenuCd) %>
            </td>
            <td class="cell_field cell_left" nowrap>
                <%cwStr(apstrMenuName) %>
            </td>
        </tr>


    </table>
</div>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" style="height:auto; width:650px;margin-top:20px;display:none;">
    <table class="tbl_shadow tbl_border" style="width:380px;">
        <tr>
            <td class="cell_header cell_center" style="cursor:pointer;" id="idTenpoKensakuToggle">
                店舗検索
                <img src="<% cwStr(G_CON_IMG_ICON_TREE_CLOSE) %>" name="imgClose" class="img_button right" style="height:15px;width:15px;"
                 id="imgBtnTenpoSearchLayer" alt="店舗検索を開く" title="店舗検索を開く" />
            </td>
        </tr>
    </table>
    <div id="tblTenpoKensaku" style="display:none;">
        <table class="tbl_shadow tbl_border" style="width:380px;">
            <tr>
                <td class="cell_header cell_center" style="width:80px;">
                    表示件数
                </td>
                <td class="cell_field cell_left">
                    <select id="lngDisplayCount" class="selNum3">
                    <% For xIdx = 0 To UBound(aparrMaxCount) %>
                        <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                    <% Next %>
                    </select>
                    件
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center">
                    コード
                </td>
                <td class="cell_field cell_left">
                    <input type="text" id="idTenpoCodeFrom" class="txtNum4" maxlength="4"/>　～　
                    <input type="text" id="idTenpoCodeTo" class="txtNum4" maxlength="4"/>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center">
                    名称
                </td>
                <td class="cell_field cell_left">
                    ＊
                    <input type="text" id="idTenpoName" maxlength="30" style="width: calc(100% - 50px)"/>
                    ＊
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center">
                    公開設定
                </td>
                <td class="cell_field cell_center">
                

                <div id="idExposeSetteiMethod" class="left">
                    <label for="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_ALL) %>">
                        <input type="radio" name="lngExposeSetteiMethod"
                         id="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_ALL) %>"
                         value="<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_ALL) %>" checked
                         />全て
                    </label>
                    <label for="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>">
                        <input type="radio" name="lngExposeSetteiMethod"
                         id="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>"
                         value="<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_EXPOSE) %>"
                         />公開
                    </label>
                    <label for="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>">
                        <input type="radio" name="lngExposeSetteiMethod"
                         id="lngExposeSetteiMethod_<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>"
                         value="<% cwStr(P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE) %>"
                         />非公開
                    </label>
                </div>




                </td>
            </tr>
        </table>
    </div>
    <div style="width: 350px;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" name="imgSearch" class="img_button right" style="margin-top: 10px;margin-left:10px;"
         alt="検索" title="検索" />
        <span></span>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="クリア" title="クリア" />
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
    <%'hidden項目 %>
    <input type="hidden" id="hidChouriKouteihyoId"              value="<% cwStr(apstrChouriKouteihyoId) %>" />   <!--調理工程表ID -->
    <input type="hidden" id="hidChouriKouteiKubun"              value="<% cwStr(aplngChouriKouteiKubun) %>" />   <!--調理工程区分 -->
    <input type="hidden" id="hidGyotaiCode"                     value="<% cwStr(aplngGyotaiCode) %>" />          <!--業態CD -->
    <input type="hidden" id="hidGyotaiName"                     value="<% cwStr(apstrGyotaiName) %>" />          <!--業態名称 -->
    <input type="hidden" id="hidNewOldKubun"                    value="<% cwStr(aplngNewOldKubun) %>" />         <!--新旧区分 -->
    <input type="hidden" id="hidMenuCd"                         value="<% cwStr(apstrMenuCd) %>" />              <!--ﾒﾆｭｰCD or 企業食材CD -->
    <input type="hidden" id="hidExposeStatus"                   value="<% cwStr(aplngExposeStatus) %>" />        <!--公開ステータス -->
    <input type="hidden" id="hidUpdateExposeStatus"             value="<% cwStr(aplngUpdateExposeStatus) %>" />  <!--更新用公開ステータス -->
    <input type="hidden" id="hidMenuNewReserveDate"             value="<% cwStr(apstrMenuNewReserveDate) %>" />  <!--新予約日 -->
    <input type="hidden" id="hidDisplayOpenDateTime"            value="<% cwStr(apstrDisplayOpenDateTime) %>" /> <!--画面表示時間 -->
    <input type="hidden" id="hidShoriID" />                                                                      <!--処理ID -->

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
<div id="divMeisai" style="height:auto;margin-top:50px;width:900px;">
</div>


<%

End Sub
%>