<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.28  by 川上
'************************************************************************

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame nodisp" style="height:auto; width:475px">
    <table width="100%">
    <colgroup>
        <col width="120px">
        <col width="420px">
    </colgroup>
    <tr>
        <td class="common_search_cell_header">
            売上日
        </td>
        <td class="cell_field">
            <%
            If apblnIsAspit Then%>
                <input type="text" id="dateUriageDate_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateUriageDate)%>">
            <%
            Else%>
                <select id="dateUriageDate_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUriageDate), Null) %>
                </select>
            <%
            End If%>
            年
            <select id="dateUriageDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUriageDate), Null) %>
            </select>月
            <select id="dateUriageDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUriageDate), Null) %>
            </select>日
            <span id="dateUriageDate_W">　</span>
            <img name="imgRangeDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <%
    If apblnHeitenTenpoFlg Then%>
    <tr>
        <td class="common_search_cell_header">
            店舗名
        </td>
        <td class="cell_field" style="padding: 3px;">
            <%cwStr(apstrMoveFrom_TenpoName)%>
        </td>
        <input type="hidden" id="intTenpo" value="<%= apintTenpoIndex%>">
        <input type="hidden" id="intTenpoCD" value="<%= apintMoveFrom_TenpoCD%>">
    </tr>
    <%
    ElseIf apblnTenpoSelectDispFlg Then%>
    <tr>
        <td class="cell_header_search Tenpo_tafb30_SearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="intTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="intTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="intTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="intTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" id="intTenpoCD" value="">
        </td>
    </tr>
    <%
    Else%>
        <input type="hidden" id="intTenpo" value="<%= apintTenpoIndex%>">
        <input type="hidden" id="intTenpoCD" value="<%= apintLogonTenpoCd%>">
    <%
    End If%>
    <tr>
        <td class="cell_right" colspan="2">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
             alt="入力リセット" title="入力リセット" />
        </td>
    </tr>
    </table>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_AllLogonKigyoCd"   value="<% cwStr(aplngAllLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <%'個別hidden項目%>
    <input type="hidden" id="intKessanDay"        value="<%= apintKessanDay %>" />
    <input type="hidden" id="intGatsudoFlg"       value="<%= apintGatsudoFlg %>" />
    <input type="hidden" id="strCommentCheckDate"        value="" />
    <input type="hidden" id="blnTenpoSelectDispFlg"      value="<%= cfIIf(apblnTenpoSelectDispFlg,1,0) %>" />
    <input type="hidden" id="hidKaitoshaKoumokuName"     value="<%= aparrKengenKomoku(0,0)%>">
    <input type="hidden" id="hidKaitoshaYouKaitoNum"     value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>">
    <input type="hidden" id="hidKaitoshaYouKakuninNum"   value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>">
    <input type="hidden" id="hidKaitoshaKakuninHuyoNum"  value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>">
    <input type="hidden" id="hidKaitoshaYouKaitoName"    value="<%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>">
    <input type="hidden" id="hidKaitoshaYouKakuninName"  value="<%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>">
    <input type="hidden" id="hidKaitoshaKakuninHuyoName" value="<%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>">
    <input type="hidden" id="hidblnMoveTo_UriageNipo"    value="<%= cfIIf(apblnMoveTo_UriageNipo,1,0) %>" />
    <input type="hidden" id="hidblnHeitenTenpoFlg"       value="<%= cfIIf(apblnHeitenTenpoFlg,1,0) %>" />
</div>
</form>

<%'画面遷移用フォーム%>
<form name="frmDispTransition" id = "frmDispTransition" action="" method="POST" target="_self" onsubmit="return false">
    <div id="idLinkTAFB40">
        <input type="hidden" name="hidMoveFrom"      id="hidMoveFrom"     value="<%= apstrMoveFrom%>"/>
        <input type="hidden" name="hidUriageDate"    id="hidUriageDate"   value="<%= apstrMoveFrom_UriageDate%>"/>
        <input type="hidden" name="hidTenpoIdx"      id="hidTenpoIdx"     value="<%= apintMoveFrom_TenpoIdx%>"/>
        <input type="hidden" name="hidTenpoCD"       id="hidTenpoCD"      value="<%= apintMoveFrom_TenpoCD%>"/>
        <input type="hidden" name="hidDispPosition"  id="hidDispPosition" value="<%= apintMoveFrom_DispPosition%>"/>
        <input type="hidden" name="hidNipoInputFlg"  id="hidNipoInputFlg" value="<%= apblnNipoInputFlg%>"/>
        <input type="hidden" name="hidTaishoKikanFrom"  id="hidTaishoKikanFrom" value="<%= apstrMoveFrom_TaishoKikanFrom%>"/>
        <input type="hidden" name="hidTaishoKikanTo"    id="hidTaishoKikanTo"   value="<%= apstrMoveFrom_TaishoKikanTo%>"/>
        <input type="hidden" name="hidSelTenpoCd"    id="hidSelTenpoCd"         value="<%= apstrMoveFrom_SelTenpoCD%>"/>
        <input type="hidden" name="hidSelChikuCd"    id="hidSelChikuCd"         value="<%= apstrMoveFrom_SelChikuCD%>"/>
        <input type="hidden" name="hidSelGyotaiCd"   id="hidSelGyotaiCd"        value="<%= apstrMoveFrom_SelGyotaiCD%>"/>
    </div>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>

<%'画面遷移用フォーム(売上日報入力)%>
<form name="frmDispTransition_UriageNipo" id = "frmDispTransition_UriageNipo" action="../../ta/taf110/default.asp" method="POST" target="xtargetfrmDispTransition" onsubmit="return false">
    <input type="hidden" name="hidShoriMode"                     value="1">
    <input type="hidden" name="nextSearchExecuteFlg"             value="1">
    <input type="hidden" name="hidKensakuOn"                     value="1">
    <input type="hidden" name="selTenpo"     id = "selTenpo"     value="">
    <input type="hidden" name="Taisyo_Year"  id = "Taisyo_Year"  value="">
    <input type="hidden" name="Taisyo_Month" id = "Taisyo_Month" value="">
    <input type="hidden" name="Taisyo_Day"   id = "Taisyo_Day"   value="">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>

<%'画面遷移用フォーム(売上入力)%>
<form name="frmDispTransition_UriageInput" id ="frmDispTransition_UriageInput" action="" method="POST" target="_self" onsubmit="return false">
	<%' 画面遷移用hidden項目 
	Call csMoveDisp_hiddenHtml(apintMoveCount , apstrCookieCount , apstrKensakuOn , P_CON_MOVEFROM_URL , apstrSeniMotoURL , apstrNextSearchExecuteFlg)%>
	<%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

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
'店舗検索レイヤー用
Call csCreateTenpo_tafb30_SearchLayerHtml_Param(True)

'--------------------------------------------------
' 項目説明レイヤ[売上実績]
'--------------------------------------------------
Call asCreateHtml_KomokuSetumeiiLayer()

'--------------------------------------------------
' 画面説明レイヤ
'--------------------------------------------------
Call asCreateHtml_ScreenDescriptionLayer()

'--------------------------------------------------
' 回答者レイヤ
'--------------------------------------------------
Call asCreateHtml_KaitoushaShiteiLayer()

'--------------------------------------------------
' 売上コメント入力レイヤ
'--------------------------------------------------
Call asCreateHtml_UriageCommentLayer()

'--------------------------------------------------
' コメント入力レイヤ[コメント情報部]
'--------------------------------------------------
Call asCreateHtml_CommentInfo_CommentInsertLayer()

End Sub

'▼【レイヤ関係HTML】■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Sub asCreateHtml_KaitoushaShiteiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KaitoushaShiteiLayer()
'*  機能概要    : 回答者指定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="divKaitoushaShiteiLayer" class="PopupWrapper">
    <div style="width:700px;">
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>"  alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
        <div class="divTitleBox1">
            <div class="divTitleBox2">
                <div class="divTitleBox3">回答者指定</div>
            </div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_KaitoushaShiteiLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_KaitoushaShiteiLayer" class="forMessage"  style="text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_KaitoushaShiteiLayer">
    <form id="frmKaitoushaShiteiLayer" name="frmKaitoushaShiteiLayer">
	    <%'回答者一覧表示領域%>
	    <div style="width:100%;" id="divShiteiMain_KaitoushaShiteiLayer">
	    </div>
	    <br>
	    <table style="width:750px;">
	    <tr>
	        <td class="cell_left" style="width:280px">※コメントを追記する場合に入力してください</td>
	        <td class="cell_right" style="width:270px">※全角100文字以内で入力してください</td>
	        <td rowspan="2" style="width:200px;">
	            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgKaitoushaShitei_Insert" class="img_button img_right" style="margin:30px 50px 0px 0px;"
                     alt="更新" title="更新" />
            </td>
	    </tr>
	    <tr>
	        <td colspan="3">
                <table width="550px" class="tbl_radius tbl_shadow tbl_border">
                <tr>
                    <td class="cell_header cell_center">
                       コメント
                    </td>
                </tr>
                <tr>
                    <td class="cell_field" style="height:100px;">
                        <textarea type="text" id="strKaitoushaShiteiLayey_CommentText" class="txtName" maxlength="200"
                                  value=""
                                  style="height:90px;width:100%;"></textarea>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
	    </div>
    </form>
    </div>
</div>
<%
End Sub


Sub asCreateHtml_UriageCommentLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageCommentLayer()
'*  機能概要    : 売上コメントレイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="divUriageCommentLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">売上コメント入力</div>
        </div>
    </div>
    <table style="width:440px;margin-top:10px;" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
	       <td class="cell_field cell_left" style="width:220px;">
	            <span id="CommentInsertLayer_ColName"></span>
	        </td>
	        <td class="cell_field cell_left">
                <span id="CommentInsertLayer_RowName"></span>
	        </td>
	    </tr>
	</table>

    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_UriageCommentLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_UriageCommentLayer" class="forMessage"  style="text-align:center;"></div>
    </div>

    <%'レイヤメイン領域'%>
    <div id="divMain_UriageCommentLayer" style="margin-top: 10px;">
    <form id="frmUriageCommentLayer" name="frmUriageCommentLayer">
	    <div  style="width:550px;">
	       <div class="right">※全角500文字以内で入力してください</div>
	        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	        <tr>
	            <td class="cell_header cell_center">
	               コメント
	            </td>
	        </tr>
	        <tr>
	            <td class="cell_field" style="height:100px;">
	                <textarea type="text" id="strUriageComment_LayeyText" class="txtName" maxlength="1000"
	                          value=""
	                          style="height:90px;width:100%;"></textarea>
	            </td>
	        </tr>
	        </table>
	        <div style="width: 100%">
	            <img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" name="imgUriageComment_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
	             alt="一時保存" title="一時保存" />
	        </div>
	    </div>
	    <input type="hidden" id="CommentInsertLayer_ColKbn" value="">
        <input type="hidden" id="CommentInsertLayer_RowKbn"  value="">
    </form>
    </div>
</div>

<%
End Sub


Sub asCreateHtml_CommentInfo_CommentInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_CommentInsertLayer()
'*  機能概要    : コメント入力レイヤ[コメント情報部]のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="divCommentInfo_CommentInsertLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">コメント入力</div>
        </div>
    </div>

    <%'宛先%>
    <table style="width:550px;margin-top:10px;" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
	       <td class="cell_header cell_left" style="width:100px;">
	           宛先
	        </td>
	        <td class="cell_field cell_left">
               <span id="CommentInfo_CommentInsert_Address"></span>
	        </td>
	    </tr>
	</table>

    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_CommentInfo_CommentInsertLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_CommentInfo_CommentInsertLayer" class="forMessage"  style="text-align:center;"></div>
    </div>

    <%'レイヤメイン領域'%>
    <div id="divMain_CommentInfo_CommentInsertLayer" style="margin-top: 10px;">
        <%'回答/確認設定'%>
        <label for="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>">
             <input type="radio" name="intCommentInputKaitKakuninKbn" id="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>"
                    value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>"
             /><%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_YOUKAITO)%>
        </label>
        <label for="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>">
             <input type="radio" name="intCommentInputKaitKakuninKbn" id="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>"
                    value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>"
             /><%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN)%>
        </label>
        <label for="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>">
            <input type="radio" name="intCommentInputKaitKakuninKbn" id="intCommentInputKaitKakuninKbn_<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>"
                   value="<%= aparrKengenKomoku(1,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>"
            /><%= aparrKengenKomoku(2,P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO)%>
        </label>
        <form id="frmCommentInfo_CommentInsertLayer" name="frmCommentInfo_CommentInsertLayer">
            <div  style="width:550px;">
               <div class="right">※全角100文字以内で入力してください</div>
                <table width="100%" class="tbl_radius tbl_shadow tbl_border">
                <tr>
                    <td class="cell_header cell_center">
                       コメント
                    </td>
                </tr>
                <tr>
                    <td class="cell_field" style="height:100px;">
                        <textarea type="text" id="strCommnetInfo_CommentLayeyText" class="txtName" maxlength="200"
                                  value="" style="height:90px;width:100%;"></textarea>
                    </td>
                </tr>
                </table>
                <div style="width: 100%">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgCommentInfo_CommentInsert" class="img_button right" style="margin: 10px 10px 0px 0px;"
                     alt="コメント更新" title="コメント更新" />
                </div>
                <input type="hidden" id="hidKaitoshaSearchResult"   value="0" />
            </div>
            <input type="hidden" id="hidCommentKaitosha_KigyoCD"       value="">
            <input type="hidden" id="hidCommentKaitosha_UserId"        value="">
            <input type="hidden" id="hidCommentNipo_KigyoCD"           value="">
            <input type="hidden" id="hidCommentNipo_UserId"            value="">
            <input type="hidden" id="hidCommentInsertUpdateFlg"        value="">
        </form>
    </div>
</div>

<%
End Sub



Sub asCreateHtml_KomokuSetumeiiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KomokuSetumeiiLayer()
'*  機能概要    : 項目説明レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="divDescription" class="PopupWrapper divLayerBase" style="width:550px;height:auto;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="common_search_div_title">
	    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    <div style="float: left;" id="divKomokuSetumeiTitle"></div>
	    <div style="clear:both;"></div>
	</div>
    
    <div style="margin-top: 10px;">
        <table style="width:500px;" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin" cellspacing="1" >
        <tr>
            <td class="common_search_cell_header" style="height:30px;">
                <span id="DescriptionHeader"></span>
            </td>
        </tr>
        <tr>
            <td class="cell_field" style="height:100px;vertical-align:top;padding:5px;word-break: break-all;">
                <span id="DescriptionField"></span>
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub


Sub asCreateHtml_ScreenDescriptionLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ScreenDescriptionLayer()
'*  機能概要    : 画面説明レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="divCommentInfo_DispSetsumeiLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">画面説明</div>
        </div>
    </div>
	<div id="divMain_CommentInfo_DispSetsumeiLayer" style="margin-top: 10px;">
	<table>
	    <colgroup>
            <col width="220px">
            <col width="430px">
        </colgroup>
	    <tr>
	        <td class="cell_Areaheader cell_center">項目</td>
	        <td class="cell_Areaheader cell_center">内容</td>
	    <tr>
	        <td class="sub_cell_header">&nbsp;</td>
	        <td class="cell_CommnetInfoBlock">回答者のタイトル（ヘッダー）情報</td>
	    </tr>
	    <tr>
	        <td class="CommentInfoMyHeader">&nbsp;</td>
	        <td class="cell_CommnetInfoBlock">ログインユーザのタイトル（ヘッダー）情報</td>
	    </tr>
	    <tr>
	        <td class="cell_header">&nbsp;</td>
	        <td class="cell_CommnetInfoBlock">回答者のコメント</td>
	    </tr>
	    <tr>
	        <td class="cell_field">&nbsp;</td>
	        <td class="cell_CommnetInfoBlock">記入者(売上情報部入力者)のコメント</td>
	    </tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_NEW%>"/></td>
	        <td class="cell_CommnetInfoBlock">ログインユーザが確認/回答要求を受けている新着(未確認)コメント</td>
	    </tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_UNCONFIRMED%>"/></td>
	        <td class="cell_CommnetInfoBlock">他ユーザが確認要求を受けている未確認のコメント</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_UNANSWERED%>"/></td>
	        <td class="cell_CommnetInfoBlock">(ログイン/他ユーザが)回答要求を受けている未回答のコメント</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_WAIT_RESPONSE%>"/></td>
	        <td class="cell_CommnetInfoBlock">ログインユーザが回答要求を行い、回答が返ってきていないコメント</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_CONFIRMED%>"/></td>
	        <td class="cell_CommnetInfoBlock">(ログイン/他ユーザが)確認済のコメント</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_STATUS_ANSEWERED%>"/></td>
	        <td class="cell_CommnetInfoBlock">(ログイン/他ユーザが)回答済のコメント</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_BTN_INPUT_COMMENT%>"/></td>
	        <td class="cell_CommnetInfoBlock">コメントの新規画面が表示されます。</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_BTN_MODIFY_COMMENT%>"/></td>
	        <td class="cell_CommnetInfoBlock">コメントの修正画面が表示されます。</td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_BTN_CHECK%>"/></td>
	        <td class="cell_CommnetInfoBlock" style="padding: 5px 5px 5px 5px;">
	                               コメントを確認済にします。<img src="<%=P_CON_IMG_STATUS_NEW%>" style="vertical-align: middle;"/>の場合に表示されます。
	        </td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center"><img src="<%=P_CON_IMG_BTN_SHITEI_ANSWERER%>"/></td>
	        <td class="cell_CommnetInfoBlock" style="padding: 5px 5px 5px 5px;">
	                               回答者を指定して、一括でコメントを送る場合に使用します。<BR>
	                               売上情報部記入者の機能です。
	        </td></tr>
	    <tr>
	        <td class="cell_CommnetInfoBlock cell_center">
	            <select style="width:170px;">
                    <option>全て</option>
                    <option>回答済みのみ</option>
                    <option>未回答のみ(確認済)</option>
                    <option>未確認のみ</option
                </select></td>
	        <td class="cell_CommnetInfoBlock" style="padding: 5px 5px 5px 5px;">
	                              コメントの絞込みが行えます。<BR>
				                  全て/回答済みのみ/未回答のみ(確認済)/未確認のみ<BR>
                                  より現在のコメント状態を指定できます。<BR>
	        </td></tr>
	</table>
	</div>
</div>
<%
End Sub

'▲【レイヤ関係HTML】■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'▼【明細：売上情報部共通HTML】■■■■■■■■■■■■■■■■■■■■■■■■■■

Sub asCreateHtml_UriageInfo_UriageMeisaiJisseki()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_UriageMeisaiJisseki()
'*  機能概要    : 売上明細・売上実績HTMLを出力する(売上情報部)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xIdx
%>
    <div id="divNewestJisekiHaneiArea">
    <%
    For xIdx = 0 To aparrDispCategoryCnt - 1
        Select Case Cint(aparrDispCategory(0,xIdx))
          Case 0
              '売上明細
              Call asCreateHtml_UriageInfo_UriageMeisai_Table(aparrDispCategory(1,xIdx))
          Case 1
              '売上実績
              Call asCreateHtml_UriageInfo_UriageJissek_Table(1, aparrDispCategory(1,xIdx))
          Case 2
              '売上実績
               Call asCreateHtml_UriageInfo_UriageJissek_Table(2, aparrDispCategory(1,xIdx))
          Case 3
              '売上実績
              Call asCreateHtml_UriageInfo_UriageJissek_Table(3, aparrDispCategory(1,xIdx))
          End Select
    Next%>
    <input type="hidden" id="idintJissekiKomoku_ColNum" value="<%= apintJissekiKomoku_ColNum%>">
    </div>
<%
End Sub

Sub asCreateHtml_UriageInfo_UriageMeisai_Table(ByVal vstrDispCategoryName)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_UriageMeisai_Table()
'*  機能概要    : 売上情報部：売上明細HTMLを出力する
'*  引数        : vstrDispCategoryName:カテゴリ名称
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
Const X_CON_KOUMOKUID       = 0
Const X_CON_FREESETTING_FLG = 1
Const X_CON_MENUGRUOPCD     = 2
Const X_CON_MENUBUMONCD     = 3
Const X_CON_MENUCD          = 4
Const X_CON_KOUMOKUNAME     = 5
Const X_CON_TANINAME        = 6
Const X_CON_SURYO           = 7
Const X_CON_HYOJIJUN        = 8
Const X_CON_HYOJIFLG        = 9


Dim xIdx
Dim xSuryoText
Dim xSuryo
Dim xintDispCnt
'▼マスタ内容反映押下時必要項目
Dim xIdx_Free
Dim xItemName
Dim xTani
Dim xMenuGroupCD
Dim xMenuBumonCD
Dim xMenuCD
Dim xMasterCnt

    '初期設定
    xintDispCnt = 0

    If apstrSourceId = "CHANGE_MASTER" Or apstrSourceId = "CHANGE_NEWESTJISEKI" Then
    'マスタ内容に反映ボタン押下時
        xMasterCnt = apRequestDataMap.GetInt("intUriageMeisaiCnt",-1)
    End If
%>
    <div id="divUriageInfo_UriageMeisaiArea">
    <%'メッセージ領域'%>
    <div id="idMessageBlock_UriageInfo_UriageMeisaiArea"></div>
    <%
    If apintUriageMeisaiInfoCnt > 0 Or apblnCategoryDataFlg Then%>
      <table style="width:650px">
      <tr><td  style="width:500px" class="cell_Areaheader cell_left" style="padding: 5px 5px 5px 5px;">
             <img src="<%=G_CON_IMG_BTN_MINIMIZE%>" name="btnMiniMaxmize" id="btnWindow_UriageInfo_UriageMeisai"
                 value="UriageInfo_UriageMeisai"
                 class="img_right img_button" style="vertical-align:middle;" alt="閉じる" title="閉じる"/>
             <%= vstrDispCategoryName%>
          </td>
          <td style="width:150px;">
            <%If apblnCategoryDataFlg Then%>
            <img src="<%=P_CON_IMG_BTN_COPY_FROM_MASTER%>" name="btnMasterHanei" id="btnMasterHanei" class="img_right img_button"
                 alt="マスタ内容に変更" title="マスタ内容に変更"/>
            <%End If%>
          </td>
      </tr>
      </table>
     <table style="width:500px" id="UriageInfo_UriageMeisai">
      <colgroup>
          <col width="270px"><%'項目名%>
          <col width="80px"><%'単位%>
          <col width="150px"><%'数量%>
      </colgroup>
      <tr id="tr_UriageInfo_UriageMeisai_Hedder">
          <td class="cell_header cell_center" nowrap>項目名</td>
          <td class="cell_header cell_center" nowrap>単位</td>
          <td class="cell_header cell_center" nowrap>数量</td>
      </tr>
      <%
      For xIdx = 0 To apintUriageMeisaiInfoCnt - 1%>
        <%If aparrUriageMeisaiInfo(X_CON_HYOJIFLG, xIdx) = 0 Then
            xintDispCnt = xintDispCnt + 1%>
            <input type="hidden" id="lngUriageMeisaiSuryoText_<%=xIdx%>" value="<% cwStr(aparrUriageMeisaiInfo(X_CON_SURYO, xIdx)) %>">
        <%Else%>
            <tr>
               <td class="cell_field cell_left" nowrap>
                 <% cwStr(aparrUriageMeisaiInfo(X_CON_KOUMOKUNAME, xIdx)) %>
               </td>
               <td class="cell_field cell_center" nowrap>
                  <% cwStr(aparrUriageMeisaiInfo(X_CON_TANINAME, xIdx)) %>
               </td>
               <td class="cell_field cell_right" nowrap>
                  <%If aparrUriageMeisaiInfo(X_CON_FREESETTING_FLG, xIdx) = 0 Then
                  '【自由設定】以外%>
                      <% cwStr(cfFormatCommaNumber(aparrUriageMeisaiInfo(X_CON_SURYO, xIdx),0)) %>
                      <input type="hidden" id="lngUriageMeisaiSuryoText_<%=xIdx%>" value="<% cwStr(aparrUriageMeisaiInfo(X_CON_SURYO, xIdx)) %>">
                  <%Else
                  '【自由設定】
                      xSuryo     = aparrUriageMeisaiInfo(X_CON_SURYO, xIdx)
                      xSuryoText = cfFormatCommaNumber(aparrUriageMeisaiInfo(X_CON_SURYO, xIdx),0)

                      If apstrSourceId = "CHANGE_MASTER" Or apstrSourceId = "CHANGE_NEWESTJISEKI"Then
                      'マスタ内容反映押下時
                          For xIdx_Free = 0 To xMasterCnt - 1
                              xItemName    = apRequestDataMap.GetStr("strUriageMeisaiItemName_" & xIdx_Free)
                              xTani        = apRequestDataMap.GetStr("strUriageMeisaiTani_" & xIdx_Free)
                              xMenuGroupCD = apRequestDataMap.GetInt("intUriageMeisaiMenuGroup_" & xIdx_Free, 0)
                              xMenuBumonCD = apRequestDataMap.GetInt("intUriageMeisaiMenuBumon_" & xIdx_Free, 0)
                              xMenuCD      = apRequestDataMap.GetStr("strUriageMeisaiMenuCd_" & xIdx_Free)
        
                              If aparrUriageMeisaiInfo(X_CON_KOUMOKUNAME, xIdx)    = xItemName _
                                And aparrUriageMeisaiInfo(X_CON_TANINAME, xIdx)    = xTani _
                                And CInt(aparrUriageMeisaiInfo(X_CON_MENUGRUOPCD, xIdx)) = xMenuGroupCD _
                                And CInt(aparrUriageMeisaiInfo(X_CON_MENUBUMONCD, xIdx)) = xMenuBumonCD _
                                And aparrUriageMeisaiInfo(X_CON_MENUCD, xIdx)      = xMenuCD Then
                               'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD、ﾒﾆｭｰ部門CD、ﾒﾆｭｰCD、項目名、単価が同じ⇒マスタ内容反映ボタン押下前の値を引き継ぐ
                                  xSuryo     = apRequestDataMap.GetStr("lngUriageMeisaiSuryoText_" & xIdx_Free)
                                  If IsNumeric(xSuryo) Then
                                      xSuryoText = cfFormatCommaNumber(xSuryo,0)
                                  Else
                                      xSuryoText = xSuryo
                                  End If

                              End If
                          Next
                      End If
                      
                      If apblnUriageInfoInputKengen Then%>
                          <input type="text" id="lngUriageMeisaiSuryoText_<%=xIdx%>" class="txt_right txtNum13" value="<% cwStr(xSuryoText) %>" maxlength="10"
                                 onchange="asFormatNumber(this);">
                      <%
                      Else%>
                          <% cwStr(xSuryoText) %>
                          <input type="hidden" id="lngUriageMeisaiSuryoText_<%=xIdx%>" value="<% cwStr(xSuryo) %>">
                      <%
                      End If%>
                  <%End If%>
               </td>
            </tr>
        <%End If%>
        <input type="hidden" id="intUriageMeisaiKoumokuId_<%= xIdx%>"       value="<%= aparrUriageMeisaiInfo(X_CON_KOUMOKUID, xIdx) %>">
        <input type="hidden" id="intUriageMeisaiFreeSettingFlg_<%= xIdx%>"  value="<%= aparrUriageMeisaiInfo(X_CON_FREESETTING_FLG, xIdx) %>">
        <input type="hidden" id="intUriageMeisaiMenuGroup_<%= xIdx%>"       value="<%= aparrUriageMeisaiInfo(X_CON_MENUGRUOPCD, xIdx) %>">
        <input type="hidden" id="intUriageMeisaiMenuBumon_<%= xIdx%>"       value="<%= aparrUriageMeisaiInfo(X_CON_MENUBUMONCD, xIdx) %>">
        <input type="hidden" id="strUriageMeisaiMenuCd_<%= xIdx%>"          value="<%= aparrUriageMeisaiInfo(X_CON_MENUCD, xIdx) %>">
        <input type="hidden" id="strUriageMeisaiItemName_<%= xIdx%>"        value="<%= aparrUriageMeisaiInfo(X_CON_KOUMOKUNAME, xIdx) %>">
        <input type="hidden" id="strUriageMeisaiTani_<%= xIdx%>"            value="<%= aparrUriageMeisaiInfo(X_CON_TANINAME, xIdx) %>">
        <input type="hidden" id="intUriageMeisaiHyojijun_<%= xIdx%>"        value="<%= aparrUriageMeisaiInfo(X_CON_HYOJIJUN, xIdx) %>">
      <%
      Next%>
      </table>
   
    <%
    End If%>
    <input type="hidden" id="intUriageMeisaiCnt"              value="<%= apintUriageMeisaiInfoCnt%>">
    <input type="hidden" id="strUriageMeisaiDispCategoryName" value="<%= vstrDispCategoryName%>">
    <input type="hidden" id="intUriageMeisaiDispCnt"          value="<%= xintDispCnt%>">
    <input type="hidden" id="lnCategoryDataFlg"               value="<%= apblnCategoryDataFlg%>">
    <input type="hidden" id="intPressedMasterHaneiFlg"        value="<%= apintCategoryHaneiPressedFlg%>">
    <br>
    </div>
<%
End Sub

Sub asCreateHtml_UriageInfo_UriageJissek_Table(ByVal vJisseki, ByVal vstrDispCategoryName)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_UriageJissek_Table()
'*  機能概要    : 売上情報部：売上実績テーブル明細HTMLを出力する
'*  引数        : vJisseki:1：実績項目1、2:実績項目2、3:実績項目3
'*              : vstrDispCategoryName:カテゴリ名称
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Const X_CON_JISSEKIKOMOKU_NAME      = 0
    Const X_CON_DISP_POSITION           = 1
    Const X_CON_DISP_TANNI              = 2
    Const X_CON_SYOSUU                  = 3
    Const X_CON_SETUMEI                 = 4
    Const X_CON_MOVETO_URL              = 5
    Const X_CON_MOVETO_URL_NAME         = 6
    Const X_CON_DISPKOMOKU              = 7

    Dim xIdx
    Dim xarrTable       '実績項目格納配列
    Dim xintTableMaxCnt '実績項目最大表示位置
    Dim xintTableCnt    '実績項目件数
    Dim xIdx_Table      'テーブル自体のループ
    Dim xIdx_Dummy
    Dim xIdx_Setumei
    Dim xWidth          '項目ヘッダー横幅
    Dim xTableWidth
    Dim xcurJissekiValue
    Dim xstrSetsumei
    
    Select Case vJisseki
       Case 1
      '実績項目1
           xarrTable       = aparrJissekiItem1Info
           xintTableMaxCnt = apintJissekiItem1MaxCnt
           xintTableCnt    = aparrJissekiItem1Cnt
       Case 2
      '実績項目2
           xarrTable       = aparrJissekiItem2Info
           xintTableMaxCnt = apintJissekiItem2MaxCnt
           xintTableCnt    = aparrJissekiItem2Cnt
       Case 3
      '実績項目3
           xarrTable       = aparrJissekiItem3Info
           xintTableMaxCnt = apintJissekiItem3MaxCnt
           xintTableCnt    = aparrJissekiItem3Cnt
    End Select
    
    If xintTableCnt = 0 Then
        Exit Sub
    End If
    
    '項目ヘッダー
    If apintJissekiKomoku_ColNum < 3 Then
        xWidth="220px"
        xTableWidth = 340*apintJissekiKomoku_ColNum
    Else
        xWidth="180px"
        xTableWidth = 300 * apintJissekiKomoku_ColNum
    End If
%>
    <table id="UriageInfo_UriageJissekiHedder<%= vJisseki%>" style="width:<%= xTableWidth%>px"><tr>
    <td class="cell_Areaheader cell_left" style="padding: 5px 5px 5px 5px;">
        <img src="<%=G_CON_IMG_BTN_MINIMIZE%>" name="btnMiniMaxmize" id="btnWindow_UriageInfo_UriageJisseki<%= vJisseki%>"
             value="UriageInfo_UriageJisseki<%= vJisseki%>"
             class="img_right img_button" style="vertical-align:middle;" alt="閉じる" title="閉じる"/>
        <%cwStr(vstrDispCategoryName)%>
    </td>
    </tr>
    </table>

    <table id="UriageInfo_UriageJisseki<%= vJisseki%>" style="width:<%= xTableWidth%>px">
    <%
    xIdx = 0
    
    For xIdx_Table = 0 To xintTableMaxCnt - 1
        
        If IsNull(xarrTable(X_CON_DISPKOMOKU + xIdx_Table, xIdx)) Then
            xcurJissekiValue = 0
        Else
            xcurJissekiValue = xarrTable(X_CON_DISPKOMOKU + xIdx_Table, xIdx)
        End If
        
        If xIdx_Table Mod apintJissekiKomoku_ColNum = 0 Then%>
          <tr>
        <%
        End If
        
        '項目説明の改行を<br>に変更
        xstrSetsumei = afConvertCRLFToBR(xarrTable(X_CON_SETUMEI, xIdx))

        If CInt(xarrTable(X_CON_DISP_POSITION, xIdx)) = xIdx_Table + 1 Then
       '表示位置に項目設定あり%>
            <td class="cell_header cell_left" style="word-break: break-all;width:<%= xWidth%>;">
                <%If xarrTable(X_CON_MOVETO_URL, xIdx) <> "" And Not(apintLogonTenpoCd <> apintTenpoCd And apblnIsTenpo) And Not apblnHeitenTenpoFlg Then %>
                <img src="<%=P_CON_IMG_ICON_TRANSITION%>" name="btnMoveTo" class="img_button right" style="vertical-align:middle;height:15px;"
                      alt="<%cwStr(xarrTable(X_CON_MOVETO_URL_NAME, xIdx))%>へ遷移" title="<%cwStr(xarrTable(X_CON_MOVETO_URL_NAME, xIdx))%>へ遷移" 
                      value="<%= xarrTable(X_CON_MOVETO_URL, xIdx)%>"/>
                <%
                End If

                If xstrSetsumei = "" Then
               '説明登録がない場合%>
                    <%cwStr(xarrTable( X_CON_JISSEKIKOMOKU_NAME, xIdx))%>
                <%
                Else
               '説明登録がある場合%>
                    <span  class="spanDescriptionLink forLinkText" id="spanDescriptionLink_<%=vJisseki%>_<%=xIdx%>"
                           onclick="afShowDescription('<%cwStr(xarrTable(X_CON_JISSEKIKOMOKU_NAME, xIdx))%>','<%cwStr(xstrSetsumei)%>','spanDescriptionLink_<%=vJisseki%>_<%=xIdx%>')">
                        <%cwStr(xarrTable( X_CON_JISSEKIKOMOKU_NAME, xIdx))%>
                    </span>
                <%
                End If%>
            </td>
            <td class="cell_field cell_right"style="width:120px;">
                <%= cfFormatCommaNumber(xcurJissekiValue, xarrTable(X_CON_SYOSUU, xIdx))%><% cwStr(xarrTable(X_CON_DISP_TANNI, xIdx))%>
            </td>
        <%  xIdx = xIdx + 1
        Else
       '表示位置に項目設定なし%>
            <td class="cell_header cell_left" style="width:<%= xWidth%>;">&nbsp;</td>
            <td class="cell_field cell_right" style="width:120px">&nbsp;</td>
        <%
        End If

        If xIdx_Table = xintTableMaxCnt - 1 Then
       '穴埋め
            xIdx_Table = xIdx_Table + 1
            If xIdx_Table Mod apintJissekiKomoku_ColNum <> 0 Then
                For xIdx_Dummy = xIdx_Table Mod apintJissekiKomoku_ColNum To (apintJissekiKomoku_ColNum - 1)%>
                    <td class="cell_header cell_left" style="width:<%= xWidth%>;">&nbsp;</td>
                    <td class="cell_field cell_right" style="width:120px">&nbsp;</td>
                <%
                Next
            End If
            Exit For
        End If
    Next%>
    </table>
    <br>
<%
End Sub

'▲【明細：売上情報部共通HTML】■■■■■■■■■■■■■■■■■■■■■■■■■■
'▼【明細：コメント情報部共通HTML】■■■■■■■■■■■■■■■■■■■■■■■■
Sub asCreateHtml_CommentInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo()
'*  機能概要    : コメント情報部HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
    <div id="CommnetInfoBlock"  class="clearfix">
    <%
    If apintCommentInfoInsertCnt <> 0 And apblnNipoInputFlg Then%>
       <div class="CommentInfoArea_Header">
         <img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" name="btnMiniMaxmize_Black" id="btnMinimize_CommentInfo" 
              value="CommentInfoArea"
              class="img_right img_button" style="vertical-align:middle;" alt="閉じる" title="閉じる"/>
              コメント情報部
       </div>
       <%'[コメント情報部]
       Call asCreateHtml_CommentInfo_MeisaiSearch_Result()
    End If%>
    </div>
<%
End Sub

Sub asCreateHtml_CommentInfo_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_MeisaiSearch_Result()
'*  機能概要    : コメント情報部：コメント表示HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

%>
<div id="CommentInfoArea">
    <table style="width:98%">
    <colgroup>
        <col width="250px"><%'回答者指定%>
        <col width="200px"><%'セレクト%>
        <col width="350px"><%'営業日報最終更新日時：%>
        <col width="*"><%'売上情報部へ%>
    </colgroup>
    <tr>
        <td>
            <img class="img_left img_button CommandButton" name="imgCmdKaitoshaShitei" id="imgbtnKaitoshaShitei_top" alt="回答者指定" title="回答者指定"
                 src="<% cwStr(P_CON_IMG_BTN_SHITEI_ANSWERER) %>">
        </td>
        <td>
            <%If apblnKaitoSyokiFlg Then%>
            <select id="selectJotaiShiborikomi" name="selectJotaiShiborikomi" style="width:150px;" onchange="asChange_CommentInfoJotai()">
               <option value="<%= P_CON_JOTAI_SHIBORIKOMI_ALL%>"
                       <% cwStr(cfCompareToSelected(apintJotaiShiborikomi, P_CON_JOTAI_SHIBORIKOMI_ALL)) %>>
                       全て</option>
               <option value="<%= P_CON_JOTAI_SHIBORIKOMI_KAITOZUMI_ONLY%>"
                       <% cwStr(cfCompareToSelected(apintJotaiShiborikomi, P_CON_JOTAI_SHIBORIKOMI_KAITOZUMI_ONLY)) %>>
                       回答済みのみ</option>
               <option value="<%= P_CON_JOTAI_SHIBORIKOMI_MIKAITO_ONLY%>"
                       <% cwStr(cfCompareToSelected(apintJotaiShiborikomi, P_CON_JOTAI_SHIBORIKOMI_MIKAITO_ONLY)) %>>
                       未回答のみ(確認済)</option>
               <option value="<%= P_CON_JOTAI_SHIBORIKOMI_MIKAKUNIN_ONLY%>"
                       <% cwStr(cfCompareToSelected(apintJotaiShiborikomi, P_CON_JOTAI_SHIBORIKOMI_MIKAKUNIN_ONLY)) %>>
                       未確認のみ</option>
            </select>
            <%End If%>
        </td>
        <td>
            <%
            If apstrUpdateDate <> "" Then%>
                営業コメント入力最終更新日時：<%=apstrUpdateDate%>
            <%
            End If%>
        </td>
        <td>
            <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                <span id="idLinkUriageInfo" class="forLinkText right">売上情報部へ</span>
            <%End If%>
        </td>
    </tr>
    </table>

    <table style="width:98%">
    <colgroup>
        <col width="130px"><%'新着%>
        <col width="130px"><%'未回答%>
        <col width="140px"><%'回答待ち：%>
        <col width="130px"><%'未確認%>
        <col width="*"><%'画面説明%>
    </colgroup>
    <tr>
        <td>
            <img src="<%=P_CON_IMG_STATUS_NEW%>" style="vertical-align:middle;"/>：<span id="idlngNewCnt"></span>件
        </td>
        <td>
            <img src="<%=P_CON_IMG_STATUS_UNANSWERED%>" style="vertical-align:middle;"/>：<span id="idlngNotAnswerCnt"></span>件
        </td>
        <td>
            <img src="<%=P_CON_IMG_STATUS_WAIT_RESPONSE%>" style="vertical-align:middle;"/>：<span id="idlngKaitoumachiCnt"></span>件
        </td>
        <td>
            <img src="<%=P_CON_IMG_STATUS_UNCONFIRMED%>" style="vertical-align:middle;"/>：<span id="idlngMikakuninCnt"></span>件
        </td>
        <td class="cell_right">
            <img src="<% = P_CON_IMG_BTN_DESCRIPTION_OF_IMAGEI %>" id="imgGazosetsumei" name="imgGazosetsumei" class="img_button" alt="画面説明" />
         </td>
    </tr>
    </table>
    <%Call asCreateHtml_CommentInfo_CommentTable_Header%>
    <%Call asCreateHtml_CommentInfo_CommentTable%>
    
    <img class="img_left img_button CommandButton" name="imgCmdKaitoshaShitei" id="imgbtnKaitoshaShitei_bottom" alt="回答者指定" title="回答者指定"
         style="margin-top:10px;" src="<% cwStr(P_CON_IMG_BTN_SHITEI_ANSWERER) %>">
    <input type="hidden" id="strCommentCreateDate"  value="<% cwStr(apstrCommentCreateDate) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_CommentInfo" value="<% cwStr(apintResultCode) %>" />
</div>
<br>
<%
End Sub

Sub asCreateHtml_CommentInfo_CommentTable_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_CommentTable_Header()
'*  機能概要    : 検索処理結果HTMLを出力する(コメント情報部：ヘッダー)
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<table>
<tr><td class="cell_Areaheader">
	<table>
	<colgroup>
	    <col width="15px">
        <col width="165px"><%'名前%>
	    <col width="140px"><%'コメント編集%>
	    <col width="165px"><%'要求者%>
	    <col width="80px"><%'新着/確認%>
	    <col width="80px"><%'回答%>
	    <col width="130px"><%'回答日時%>
	    <col width="130px"><%'要求日時%>
	    <col width="30px"><%'開閉ボタン%>
	</colgroup>
	<tr>
	    <td>
	        &nbsp;
	    </td>
		<td>
	        &nbsp;
	    </td>
	    <td>
	        &nbsp;
	    </td>
	    <td class="cell_left color_white">
	        要求者
	    </td>
	    <td class="cell_center color_white">
	        確認
	    </td>
	    <td class="cell_center color_white">
	        回答
	    </td>
	    <td class="cell_left color_white">
	        回答日時
	    </td>
	    <td class="cell_left color_white">
	        要求日時
	    </td>
	    <td>
	        &nbsp;
	    </td>
	</tr>
	</table>
</td></tr>
</table>
<%
End Sub

Sub asCreateHtml_CommentInfo_CommentTable()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_CommentTable()
'*  機能概要    : 検索処理結果HTMLを出力する(コメント情報部)
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xIdx
    Dim xKeepKaitosya            '回答者(保持用)　企業CD(8桁)+ﾕｰｻﾞID(8桁)
    Dim xKaitosya                '回答者

    Dim xNewCnt                  '新着
    Dim xNotAnswerCnt            '未回答
    Dim xKaitoumachiCnt          '回答待ち
    Dim xMikakuninCnt            '未確認

    xKeepKaitosya = 0
    xNewCnt = 0
    xNotAnswerCnt = 0
    xKaitoumachiCnt = 0
    xMikakuninCnt = 0

	For xIdx = 0 To (apintCommentInfoInsertCnt - 1)

       xKaitosya = Right("00000000" & apintCommentInfoInsert(P_CON_KAITO_KIGYOCD,xIdx),8) & Right("00000000" & apintCommentInfoInsert(P_CON_KAITO_USERID,xIdx) ,8)
       If xKaitosya <> xKeepKaitosya Then
	       xKeepKaitosya = xKaitosya
	       '--------------------------------------------------------
	       ' ヘッダー
	       '--------------------------------------------------------
	       Call asCreateHtml_CommentInfo_CommentTableHeader(xIdx, xKaitosya)
       End If
       If CInt(apintCommentInfoInsert(P_CON_H_HOUKO, xIdx)) <> -1 Then
          '--------------------------------------------------------
          ' 明細
          '--------------------------------------------------------
          Call asCreateHtml_CommentInfo_CommentTableMeisai(xIdx, xKaitosya, xNewCnt, xNotAnswerCnt, xKaitoumachiCnt, xMikakuninCnt)
      End If%>
      <input type="hidden" id="hidCommentInfo_Hoko_<%= xIdx%>"         value="<%= apintCommentInfoInsert(P_CON_HOUKO,xIdx)%>">        <%'回答方向%>
      <input type="hidden" id="hidCommentInfo_NipoKigyoCD_<%= xIdx%>"  value="<%= apintCommentInfoInsert(P_CON_NIPO_KIGYOCD,xIdx)%>"> <%'日報入力者企業CD%>
      <input type="hidden" id="hidCommentInfo_NipoUserId_<%= xIdx%>"   value="<%= apintCommentInfoInsert(P_CON_NIPO_USERID,xIdx)%>">  <%'日報入力者ﾕｰｻﾞID%>
      <input type="hidden" id="hidCommentInfo_H_NipoKigyoCD_<%= xIdx%>"  value="<%= apintCommentInfoInsert(P_CON_H_NIPO_KIGYOCD,xIdx)%>"> <%'(ﾍｯﾀﾞｰ)日報入力者企業CD%>
      <input type="hidden" id="hidCommentInfo_H_NipoUserId_<%= xIdx%>"   value="<%= apintCommentInfoInsert(P_CON_H_NIPO_USERID,xIdx)%>">  <%'(ﾍｯﾀﾞｰ)日報入力者ﾕｰｻﾞID%>
      <input type="hidden" id="hidCommentInfo_H_NipoName_<%= xIdx%>"   value="<%= apintCommentInfoInsert(P_CON_H_NIPO_NAME,xIdx)%>">      <%'(ﾍｯﾀﾞｰ)日報入力者名%>
      <input type="hidden" id="hidCommentInfo_KaitoKigyoCD_<%= xIdx%>" value="<%= apintCommentInfoInsert(P_CON_KAITO_KIGYOCD,xIdx)%>"><%'回答者企業CD%>
      <input type="hidden" id="hidCommentInfo_KaitoUserId_<%= xIdx%>"  value="<%= apintCommentInfoInsert(P_CON_KAITO_USERID,xIdx)%>"> <%'回答者ﾕｰｻﾞID%>
      <input type="hidden" id="hidCommentInfo_KaitoName_<%= xIdx%>"    value="<%= apintCommentInfoInsert(P_CON_KAITO_NAME,xIdx)%>">   <%'回答者名%>
      <input type="hidden" id="hidCommentInfo_TourokuDate_<%= xIdx%>"  value="<%= apintCommentInfoInsert(P_CON_TOUROKUDATE,xIdx)%>">  <%'登録日時%>
      <input type="hidden" id="hidCommentInfo_KakuninMode_<%= xIdx%>"  value="<%= apintCommentInfoInsert(P_CON_KAKUNIN,xIdx)%>">      <%'確認状態%>
      <input type="hidden" id="hidCommentInfo_KaitoMode_<%= xIdx%>"    value="<%= apintCommentInfoInsert(P_CON_KAITO,xIdx)%>">        <%'回答状態%>
    <%
    Next%>
    <input type="hidden" id="hidCommentInfo_NewCnt"          value="<%= xNewCnt%>" />
    <input type="hidden" id="hidCommentInfo_NotAnswerCnt"    value="<%= xNotAnswerCnt%>" />
    <input type="hidden" id="hidCommentInfo_KaitoumachiCnt"  value="<%= xKaitoumachiCnt%>" />
    <input type="hidden" id="hidCommentInfo_xMikakuninCnt"   value="<%= xMikakuninCnt%>" />
<%
End Sub

Sub asCreateHtml_CommentInfo_CommentTableHeader(ByVal vIdx, ByVal vKaitosya)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_CommentTableHeader()
'*  機能概要    : コメントヘッダーHTMLを出力する(コメント情報部)
'*  引数        : ByVal vIdx      : インデックス
'*              : ByVal vKaitosya : 回答者(企業CD+ﾕｰｻﾞID)
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xHeaderclass             'ﾍｯﾀﾞｰの色
    Dim xblnYokyusyaFlg         '回答要求者判断ﾌﾗｸﾞ
    Dim xblnYokyu_KaitosyaFlg   '回答要求されている判断ﾌﾗｸﾞ

   '【要求者判断】-------------------------------------
    If CInt(apintCommentInfoInsert(P_CON_H_HOUKO,vIdx)) = 0 Then
         '要求者(最後にコメントしている人)
         aplngYokyusya_KigyoCD = CLng(apintCommentInfoInsert(P_CON_H_NIPO_KIGYOCD,vIdx))
         apstrYokyusya_Name    = apintCommentInfoInsert(P_CON_H_NIPO_NAME,vIdx)
         apstrYokyusya_ID      = apintCommentInfoInsert(P_CON_H_NIPO_USERID,vIdx)
         '要求されている人
         aplngYokyu_Kaitosya_KigyoCD = CLng(apintCommentInfoInsert(P_CON_KAITO_KIGYOCD,vIdx))
         apstrYokyu_Kaitosya_ID      = apintCommentInfoInsert(P_CON_KAITO_USERID,vIdx)
    ElseIf CInt(apintCommentInfoInsert(P_CON_H_HOUKO,vIdx)) = 1 Then
         '要求者(最後にコメントしている人)
         aplngYokyusya_KigyoCD = CLng(apintCommentInfoInsert(P_CON_KAITO_KIGYOCD,vIdx))
         apstrYokyusya_Name    = apintCommentInfoInsert(P_CON_KAITO_NAME,vIdx)
         apstrYokyusya_ID      = apintCommentInfoInsert(P_CON_KAITO_USERID,vIdx)
         '要求されている人
         aplngYokyu_Kaitosya_KigyoCD = CLng(apintCommentInfoInsert(P_CON_H_NIPO_KIGYOCD,vIdx))
         apstrYokyu_Kaitosya_ID      = apintCommentInfoInsert(P_CON_H_NIPO_USERID,vIdx)
    Else
    '新規登録時
        aplngYokyusya_KigyoCD = 0
        apstrYokyusya_Name = ""
        apstrYokyusya_ID = ""
        '要求されている人
        aplngYokyu_Kaitosya_KigyoCD = 0
        apstrYokyu_Kaitosya_ID      = ""
    End If
  
  '【ﾛｸﾞｲﾝﾕｰｻﾞが回答要求しているかどうかの判断を変数に格納】-----------
    apblnRequestFlg = (aplngYokyusya_KigyoCD = aplngAllLogonKigyoCd  And apstrYokyusya_ID = apstrLogonUserId)
    apblnAcceptRequestFlg = (aplngYokyu_Kaitosya_KigyoCD = aplngAllLogonKigyoCd And apstrYokyu_Kaitosya_ID = apstrLogonUserId)
    
  '【ﾛｸﾞｲﾝﾕｰｻﾞの回答者ｴﾘｱかどうか判断】--------------------
    If CLng(apintCommentInfoInsert(P_CON_KAITO_KIGYOCD, vIdx)) = aplngAllLogonKigyoCd _
       And apintCommentInfoInsert(P_CON_KAITO_USERID, vIdx) = apstrLogonUserId Then
        xHeaderclass = "CommentInfoMyHeader"
    Else
        xHeaderclass = "sub_cell_header"
    End If
    
  %>
   <table>
     <tr><td class="<%= xHeaderclass%>">
         <table>
          <colgroup>
              <col width="15px">
              <col width="165px"><%'名前%>
              <col width="140px"><%'コメント編集%>
              <col width="165px"><%'要求者%>
              <col width="80px"><%'新着/確認%>
              <col width="80px"><%'回答%>
              <col width="130px"><%'回答日時%>
              <col width="130px"><%'要求日時%>
              <col width="30px"><%'開閉ボタン%>
          </colgroup>
          <tr><td><td><td><td><td><td><td><td><td></tr>
          <tr>
              <td style="word-break: break-all;" colspan="2">
                  <%cwStr(apintCommentInfoInsert(P_CON_KAITO_NAME,vIdx))%>
              </td>
              <td class="cell_center">
                  <%
                  If apblnUriageInfoInputKengen _
                     Or xHeaderclass = "CommentInfoMyHeader" Then%>
                      <img src="<%=P_CON_IMG_BTN_INPUT_COMMENT%>" name="btnCommentInput" id="btnCommentInput_<%= vIdx%>" class="img_left img_button"
                      alt="コメント入力する" title="コメント入力する"
                      value="<%= vIdx%>"/>
                  <%End If%>
              </td>
              <td class="cell_left" style="word-break: break-all;">
                   <%If CInt(apintCommentInfoInsert(P_CON_H_KAKUNIN,vIdx)) = 0 Or CInt(apintCommentInfoInsert(P_CON_H_KAITO,vIdx)) = 0 Then %>
                       <%cwStr(apstrYokyusya_Name)%>
                   <%End If%>
              </td>
              <td class="cell_center">
                  <%If Cint(apintCommentInfoInsert(P_CON_H_KAKUNIN, vIdx)) = 0 And apblnAcceptRequestFlg Then
                  '【新着】%>
                      <img src="<%=P_CON_IMG_STATUS_NEW%>"/>
                  <%ElseIf Cint(apintCommentInfoInsert(P_CON_H_KAKUNIN, vIdx)) = 0 And Not apblnAcceptRequestFlg Then
                  '【確認】%>
                      <img src="<%=P_CON_IMG_STATUS_UNCONFIRMED%>"/>
                  <%ElseIf apintCommentInfoInsert(P_CON_H_KAKUNINDATE, vIdx) <> "" Then
                  '【確認済】%>
                       <img src="<%=P_CON_IMG_STATUS_CONFIRMED%>"/>
                  <%End If%>
              </td>
              <td class="cell_center">
                  <%If Cint(apintCommentInfoInsert(P_CON_H_KAITO, vIdx)) = 0 And apblnRequestFlg Then
                  '【回答待ち】%>
                      <img src="<%=P_CON_IMG_STATUS_WAIT_RESPONSE%>"/>
                  <%ElseIf Cint(apintCommentInfoInsert(P_CON_H_KAITO, vIdx)) = 0 Then
                  '【未回答】%>
                    <img src="<%=P_CON_IMG_STATUS_UNANSWERED%>"/>
                  <%ElseIf apintCommentInfoInsert(P_CON_H_KAITODATE,vIdx) <> "" Then
                  '【回答済】%>
                      <img src="<%=P_CON_IMG_STATUS_ANSEWERED%>"/>
                  <%End If%>
              </td>
              <td class="cell_left" style="font-size:11px;">
                  <%
                  If apintCommentInfoInsert(P_CON_H_KAITODATE,vIdx) <> "" Then%>
                      [回答日時]<%cwStr(Mid(apintCommentInfoInsert(P_CON_H_KAITODATE,vIdx),6,14))%>
                  <%
                  Else%>
                      &nbsp;
                  <%
                  End If%>
              </td>
              <td class="cell_left" style="font-size:11px;">
                  [要求日時]<%cwStr(Mid(apintCommentInfoInsert(P_CON_H_YOKYUDATE,vIdx),6,14))%>
              </td>
              <td class="cell_center">
                  <img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" name="btnWindow_KaitosyaComment" id="btnWindow_KaitosyaComment_<%= vKaitosya%>"
                       class="img_right img_button" style="vertical-align:middle;" alt="閉じる" title="閉じる"
                       value = "<%= vKaitosya%>"/>
              </td>
          </tr>
          </table>
      </td></tr>
    </table>
<%
End Sub

Sub asCreateHtml_CommentInfo_CommentTableMeisai(ByVal vIdx, ByVal vKaitosya, ByRef rNewCnt, ByRef rNotAnswerCnt, ByRef rKaitoumachiCnt, ByRef rMikakuninCnt)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CommentInfo_CommentTableMeisai()
'*  機能概要    : コメント内容HTMLを出力する(コメント情報部)
'*  引数        : vIdx            : インデックス
'*              : vKaitosya       : 回答者(企業CD+ﾕｰｻﾞID)
'*              : xNewCnt         : 新着
'*              : xNotAnswerCnt   : 未回答
'*              : xKaitoumachiCnt : 回答待ち
'*              : xMikakuninCnt   : 未確認
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xKinyusya_Name           '記入者名
    Dim xCellColor               '背景色
    Dim xblnCommentInputFlg      'コメント入力
    Dim xIdx
    Dim xstrComment
    
    '改行変換
    xstrComment = afConvertCRLFToBR(apintCommentInfoInsert(P_CON_COMMENT,vIdx))

    '記入者判断(記入者として出力されている人)
    If CInt(apintCommentInfoInsert(P_CON_HOUKO,vIdx)) = 0 Then
        xKinyusya_Name    = apintCommentInfoInsert(P_CON_NIPO_NAME,vIdx)
        xCellColor        = "cell_field"
     Else
        xKinyusya_Name    = apintCommentInfoInsert(P_CON_KAITO_NAME,vIdx)
        xCellColor        = "cell_header"
     End If
    %>
    
    <table  class="kaitocomment_<%= vKaitosya%>">
    <tr><td  class="<%= xCellColor%>">
        <table>
        <colgroup>
            <col width="15px">
            <col width="165px"><%'名前%>
            <col width="140px"><%'コメント編集%>
            <col width="165px"><%'要求者%>
            <col width="80px"><%'新着/確認%>
            <col width="80px"><%'回答%>
            <col width="130px"><%'回答日時%>
            <col width="130px"><%'要求日時%>
            <col width="30px"><%'開閉ボタン%>
        </colgroup>
        <tr><td><td><td><td><td><td><td><td><td></tr>
        <tr>
            <td>&nbsp;</td>
            <td class="cell_left" style="word-break: break-all;">
                <%cwStr(xKinyusya_Name)%>
            </td>
            <td class="cell_left">
                <%
                  If apintCommentInfoInsert(P_CON_H_TOUROKUDATE, vIdx) = apintCommentInfoInsert(P_CON_TOUROKUDATE, vIdx) _ 
                    And apintCommentInfoInsert(P_CON_KAKUNIN, vIdx) = "0" _
                    And aplngYokyusya_KigyoCD = aplngAllLogonKigyoCd _
                    And apstrYokyusya_ID = apstrLogonUserId Then%>
                      <img src="<%=P_CON_IMG_BTN_MODIFY_COMMENT%>" name="btnMyCommentInput" id="btnMyCommentInput_<%= vIdx%>" class="img_left img_button"
                      alt="コメント修正する" title="コメント修正する" style="vertical-align:middle;"
                      value="<%= vIdx%>"/>
                 <%Else%>
                     &nbsp;
                 <%End If%>
            </td>
            <td class="cell_left" style="font-size:11px;">
                 [入力日時]<%cwStr(Mid(apintCommentInfoInsert(P_CON_YOKYU, vIdx),6,14))%>
            </td>
            <td class="cell_center">
                <%
                If apintCommentInfoInsert(P_CON_H_TOUROKUDATE, vIdx) = apintCommentInfoInsert(P_CON_TOUROKUDATE, vIdx)  Then
                    If Cint(apintCommentInfoInsert(P_CON_KAKUNIN, vIdx)) = 0 And apblnAcceptRequestFlg Then
                    '【新着】
                       rNewCnt = rNewCnt + 1%>
                       <img src="<%=P_CON_IMG_STATUS_NEW%>"/>
                    <%
                    ElseIf Cint(apintCommentInfoInsert(P_CON_KAKUNIN, vIdx)) = 0 And Not apblnAcceptRequestFlg Then
                    '【確認】
                        rMikakuninCnt = rMikakuninCnt + 1%>
                        <img src="<%=P_CON_IMG_STATUS_UNCONFIRMED%>"/>
                    <%ElseIf apintCommentInfoInsert(P_CON_KAKUNINDATE, vIdx) <> "" Then
                    '【確認済】%>
                        <img src="<%=P_CON_IMG_STATUS_CONFIRMED%>"/>
                    <%End If
                End If%>
            </td>
            <td class="cell_center">
                <%
                If apintCommentInfoInsert(P_CON_H_TOUROKUDATE, vIdx) = apintCommentInfoInsert(P_CON_TOUROKUDATE, vIdx) THen
                    If Cint(apintCommentInfoInsert(P_CON_KAITO, vIdx)) = 0 And apblnRequestFlg Then
                   '【回答待ち】
                        rKaitoumachiCnt = rKaitoumachiCnt + 1%>
                        <img src="<%=P_CON_IMG_STATUS_WAIT_RESPONSE%>"/>
                        
                    <%ElseIf Cint(apintCommentInfoInsert(P_CON_KAITO, vIdx)) = 0 Then
                    '【未回答】
                        rNotAnswerCnt = rNotAnswerCnt + 1%>
                       <img src="<%=P_CON_IMG_STATUS_UNANSWERED%>"/>
                    <%ElseIf apintCommentInfoInsert(P_CON_KAITODATE, vIdx) <> "" Then
                    '【回答済】%>
                        <img src="<%=P_CON_IMG_STATUS_ANSEWERED%>"/>
                    <%End If
                End If%>
            </td>
            <td colspan="3">
                <%If apblnAcceptRequestFlg _
                     And CInt(apintCommentInfoInsert(P_CON_KAKUNIN, vIdx)) = 0 Then
                '【確認】%>
                 <img src="<%=P_CON_IMG_BTN_CHECK%>" name="btnChangeKakunin" id="btnChangeKakunin_<%= vIdx%>" class="img_button img_right"
                      alt="確認" title="確認" value="<%= vIdx%>"/>
                <%End If%>
            </td>
        </tr>
        <tr>
            <td>&nbsp;</td>
            <td colspan="8" style="border-top: 1px black solid;word-break: break-all;">
                <span id="spanCommentInputDisp_<%= vIdx%>"><% = xstrComment%></span>
                <input type="hidden" id="spanCommentInput_<%= vIdx%>"  value="<% cwStr(apintCommentInfoInsert(P_CON_COMMENT,vIdx))%>">
            </td>
        </tr>
        </table>
    </td></tr>
    </table>
<%
End Sub

'▲【明細：コメント情報部共通HTML】■■■■■■■■■■■■■■■■■■■■■■■■
%>
