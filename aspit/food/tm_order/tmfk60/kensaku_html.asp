<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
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
    <% If apblnIsTenpo Then %>
    <% Else %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <select id="lngTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="<% cwStr(apTenpoIdx) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            <span>
                コード
            </span>
        </td>
        <td class="cell_field" colspan="3">
            <div id="idGroupCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strGroupCodeFrom" class="txtAlphabet txtNum4" style="width:60px;" maxlength="4"
                 value="<% cwStr(apstrGroupCodeFrom) %>" />
            </div>
            <div id="idGroupCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strGroupCode" class="txtCode2" cols="4"><% cwStr(apstrGroupCode) %></textarea>
                <input type="hidden" id="strGroupCodeTemp" />
            </div>
            <div id="idGroupCodeTextTo" class="left wrapTxtCodeTo">
                　　～　
                <input type="text" id="strGroupCodeTo" class="txtAlphabet txtNum4" style="width:60px;" maxlength="4"
                 value="<% cwStr(apstrGroupCodeTo) %>" disabled />
            </div>
            <div id="idGroupCodeShiteiMethod" class="left">
                <label for="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngGroupCodeShiteiMethod"
                     id="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngGroupCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngGroupCodeShiteiMethod"
                     id="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngGroupCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="lngGroupCodeShiteiMethod"
                     id="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngGroupCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngGroupCodeShiteiMethod"
                     id="lngGroupCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngGroupCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            <span>
                名称
            </span>
        </td>
        <td class="cell_field" colspan="3">
            ＊<input type="text" id="strGroupName" class="txtName" maxlength="50"
             value="<% cwStr(apstrGroupName) %>" />＊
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
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <input type="hidden" id="hidMode" />
    <input type="hidden" id="hidInsertMode"/>
    <input type="hidden" id="hidKensakuMode"/>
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

'--------------------------------------------------
' 新規登録レイヤ
'--------------------------------------------------
Call asCreateHtml_KensakuInsertLayer()

End Sub



Sub asCreateHtml_KensakuInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuInsertLayer()
'*  機能概要    : 新規登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xIdx
%>
<div id="divInsertLayer" class="PopupWrapper">
<div id="divInsertContent">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_th">
        <div class="divTitleBox2 divTitleBox2_th">
            <div class="divTitleBox3">仕入先グループ登録</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert_ALL" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert_ALL" class="forMessage" style="text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
    <form id="frmInsert" name="frmInsert">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <% If apblnIsTenpo Then %>
    <% Else %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="140px" id="tblTenpoSelectHeader">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo_Insert" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_header"  width="140px"  id="tblTenpoLabelHeader">
            店舗名
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3"  id="tdlngTenpo_Insert">
            <select id="lngTenpo_Insert" class="sel_100per" onfocus="asLog(this.value);" >
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpo_Insert_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_Insert_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpo_Insert_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="hidBeforeValue">
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3" id="tdlbllngTenpo_Insert">
            <span id="spanlngTenpo_Insert"></span>
        </td>
    </tr>
    <% End If %>
        <tr>
            <td class="cell_header" width="140px">
                <span>
                    仕入先グループコード
                </span>
            </td>
            <td class="cell_field" colspan="3" id="tdidShiiresakiGroupCode_Insert">
                <input type="text" id="idShiiresakiGroupCode_Insert" class="txtNum4" maxlength="4" />

            </td>
            
            <td class="cell_field" colspan="3"  id="tdlblShiiresakiGroupCode_Insert" >
                <span id="lblShiiresakiGroupCode_Insert"></span>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="140px">
                <span>
                    仕入先グループ名称
                </span>
            </td>
            <td class="cell_field" colspan="3">
                <input type="text" id="idShiiresakiGroupName_Insert" class="txtName" maxlength="50" />

            </td>
        </tr>
    </table>
    </form>        
</div>
    <br />
<div id="divShiiresakiKensaku">       
    <form id="frmShiiresakiKensaku" name="frmShiiresakiKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
		    <td class="cell_header cell_center" colspan="4">
			    仕入先検索
		    </td>
	    </tr>

	    <tr>
            <td class="cell_header" width="60px">
                <span>
                    コード
                </span>
            </td>


            <td class="cell_field" width="220px" >
                <div id="idShiiresakiCodeAreaFrom_Insert" class="left wrapTxtCodeFrom">
                    <input type="text" id="idShiiresakiCodeFrom_Insert" class="txtAlphabet txtNum8" maxlength="8"
                     value="" />
                </div>
            
                <div id="idShiiresakiCodeAreaTo_Insert" class="left wrapTxtCodeTo">
                　    　～　
                    <input type="text" id="idShiiresakiCodeTo_Insert" class="txtAlphabet txtNum8" maxlength="8"
                     value=""  />
                </div>
            </td>

            <td class="cell_header" width="60px">
                表示件数
            </td>
            <td class="cell_field" width="100px">
                <select id="lngDisplayCount" class="selNum3">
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
                    名称
                </span>
            </td>
            <td class="cell_field" colspan="3">
                ＊
                <input type="text" id="strShiiresakiName_Insert" class="txtName" maxlength="30"
                 value="" />
                ＊
            </td>
        </tr>


                <tr>
            <td class="cell_header">
                表示対象
            </td>
            <td class="cell_field" colspan="3">
                <div id="idDisplayTarget" class="left">

                    <label for="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_SELECT) %>">
                        <input type="radio" name="lngDisplayTarget"
                            id="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_SELECT) %>"
                            value="<% cwStr(P_CON_DISPLAY_TARGET_SELECT) %>"
                            <% cwStr(cfCompareToChecked(aplngDisplayTarget, P_CON_DISPLAY_TARGET_SELECT)) %>
                            "/>選択中のみ
                    </label>
                    <label for="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_NOT_SELECT) %>">
                        <input type="radio" name="lngDisplayTarget"
                            id="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_NOT_SELECT) %>"
                            value="<% cwStr(P_CON_DISPLAY_TARGET_NOT_SELECT) %>"
                            <% cwStr(cfCompareToChecked(aplngDisplayTarget, P_CON_DISPLAY_TARGET_NOT_SELECT)) %>
                            />未選択のみ
                    </label>
                    <label for="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_ALL) %>">
                        <input type="radio" name="lngDisplayTarget"
                            id="lngDisplayTarget_<% cwStr(P_CON_DISPLAY_TARGET_ALL) %>"
                            value="<% cwStr(P_CON_DISPLAY_TARGET_ALL) %>"
                            <% cwStr(cfCompareToChecked(aplngDisplayTarget, P_CON_DISPLAY_TARGET_ALL)) %>
                            />すべて表示
                    </label>
                </div>
            </td>
        </tr>

        </table>
        
        <input type="hidden" id="idInsert_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
        <input type="hidden" id="hideSelectTenpoCode_Insert" />
    </form>

        <br />


        <div id="idShiiresakiInsert_CommandWrapper" style="width:100%; height:30px;">
		    <table width="100%">
		    <tr>
			    <td width="50%" align="center">
				    <img src="<%cwStr(G_CON_IMG_BTN_SUB_CLEAR)%>" class="img_button" id="idShiiresakiInsert_btnClear" alt="クリア" title="クリア" onclick="asInsertReset(1);"/>
			    </td>
			    <td width="50%" align="center">
				    <img src="<%cwStr(G_CON_IMG_BTN_SUB_SEARCH)%>" class="img_button" id="idShiiresakiInsert_btnSearch" alt="検索" title="検索"  onclick="asIsertProcess();"/>
			    </td>
		    </tr>
		    </table>
	    </div>
    </div>
</div>

    
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divShiiresakiMeisai" style="height:auto;">
</div>

</div>

<%
End Sub
%>
