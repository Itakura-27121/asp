<!-- meisai_tenpo_busho_settei.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
'検索条件　設定状況
Const P_CON_SETTEI_JOKYO_ALL        = 1     '全て
Const P_CON_SETTEI_JOKYO_ZUMI       = 2     '設定済み
Const P_CON_SETTEI_JOKYO_MISETTEI   = 3     '未設定
'検索条件　表示順
Const P_CON_HYOJIJUN_BUSHO_CODE        = 1     '部署コード順
Const P_CON_HYOJIJUN_SETTEI_HYOJI      = 2     '設定表示順

Dim apstrBushoCode
Dim apstrBushoCodeFrom
Dim apstrBushoCodeTo
Dim apintBushoCodeMethod
Dim apstrBushoName
Dim apintDisplayCount
Dim apintSetteiJokyo
Dim apintSetteiJokyo_Fukusha
Dim apintHyojijun

apintDisplayCount = 15                                  '表示件数
apintBushoCodeMethod = G_CON_SHITEI_METHOD_VALUE
apintSetteiJokyo = P_CON_SETTEI_JOKYO_ALL
apintSetteiJokyo_Fukusha = P_CON_SETTEI_JOKYO_MISETTEI
apintHyojijun    = P_CON_HYOJIJUN_BUSHO_CODE

'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25

'店舗セレクト・検索レイヤを使用
Call csIncludeTenpoSelectHeader_Param("lngTenpoCode",False)
Call csIncludeTenpoSelectHeader_Param("lngTenpoCode_FukushaMoto",False)
Call asIncludeTenpoSelectHeader_Param("lngTenpoCode_FukushaSaki", False)
Call csIncludeTenpoSearchHeader_Param(False,False)
Call asIncludeTenpoSearchHeader_Param(True,False)
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:680px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="150px">
            表示件数
        </td>
        <td class="cell_field" width="350px">
            <select id="intDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpoCode" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" >
            <select id="lngTenpoCode" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="lngTenpoCode_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="lngTenpoCode_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="lngTenpoCode_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            部署コード
        </td>
        <td class="cell_field">
            <div id="idBushoCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strBushoCodeFrom" class="txtAlphabet txtNum4" maxlength="4"
                 value="<% cwStr(apstrBushoCodeFrom) %>" />
            </div>
            <div id="idBushoCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strBushoCode" class="txtCode"><% cwStr(apstrBushoCode) %></textarea>
                <input type="hidden" id="strBushoCodeTemp" />
            </div>
            <div id="idBushoCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strBushoCodeTo" class="txtAlphabet txtNum4" maxlength="4"
                 value="<% cwStr(apstrBushoCodeTo) %>" disabled />
            </div>
            <div id="idBushoCodeShiteiMethod" class="left" style="margin-left:10px;">
                <label for="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="intBushoCodeShiteiMethod"
                     id="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintBushoCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="intBushoCodeShiteiMethod"
                     id="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(apintBushoCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="intBushoCodeShiteiMethod"
                     id="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(apintBushoCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />前方一致
                </label>
                <label for="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="intBushoCodeShiteiMethod"
                     id="intBushoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(apintBushoCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            部署名
        </td>
        <td class="cell_field">
            ＊
            <input type="text" style="width:300px;" id="strBushoName" class="txtName" maxlength="30"
             value="<% cwStr(apstrBushoName) %>" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            設定状況
        </td>
        <td class="cell_field">
            <label for="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>">
                <input type="radio" id="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" name="rdoSetteiJokyo"
                    value="<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo, P_CON_SETTEI_JOKYO_ALL)) %> />全て
            </label>
            <label for="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>">
                <input type="radio" id="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" name="rdoSetteiJokyo" 
                    value="<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo, P_CON_SETTEI_JOKYO_ZUMI)) %> />設定済み
            </label>
            <label for="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>">
                <input type="radio" id="rdoSetteiJokyo_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" name="rdoSetteiJokyo" 
                    value="<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo, P_CON_SETTEI_JOKYO_MISETTEI)) %> />未設定
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示順
        </td>
        <td class="cell_field">
            <label for="rdoHyojijun_<% cwStr(P_CON_HYOJIJUN_BUSHO_CODE) %>">
                <input type="radio" id="rdoHyojijun_<% cwStr(P_CON_HYOJIJUN_BUSHO_CODE) %>" name="rdoHyojijun" 
                    value="<% cwStr(P_CON_HYOJIJUN_BUSHO_CODE) %>" <% cwStr(cfCompareToChecked(apintHyojijun, P_CON_HYOJIJUN_BUSHO_CODE)) %> />部署コード順
            </label>
            <label for="rdoHyojijun_<% cwStr(P_CON_HYOJIJUN_SETTEI_HYOJI) %>">
                <input type="radio" id="rdoHyojijun_<% cwStr(P_CON_HYOJIJUN_SETTEI_HYOJI) %>" name="rdoHyojijun" 
                    value="<% cwStr(P_CON_HYOJIJUN_SETTEI_HYOJI) %>" <% cwStr(cfCompareToChecked(apintHyojijun, P_CON_HYOJIJUN_SETTEI_HYOJI)) %> />設定表示順
            </label>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" id="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
       
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= G_CON_FC_MODE_NORMAL %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_comCd") %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= G_CON_TENPO_KBN_ALL %>">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= agstrDefault_KitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmMain">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect" value="0">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</div>

<input type="hidden" id="hidPhase" name="hidPhase" />
<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
<input type="hidden" id="strLogName" value="<% cwStr(SESSION("PROCID")) %>" />

<input type="hidden" id="hidMeisaiEdit_SearchFlg" value="0" />
</form>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:100px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:90%;text-align:center;line-height:20px;"></div>
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; margin-top:15px;">
</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
Call asCreateTenpoSearchLayerHtml_Param(True)

'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<% cwStr(G_CON_IMG_ICON_AJAX_WAIT) %>">
<div id="idAjaxWaitBlock">&nbsp;</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
%>
<div id="idFukushaLayer" class="PopupWrapper common_search_background" style="width:550px;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">複写登録</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser">
	    <img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" id="imgFukushaUpdate" name="imgFukushaUpdate" alt="登録" title="登録"  class="img_right img_button">
		<div style="clear:both;">
		</div>
	</div>
		
	<%'複写元情報部%>
	<div id="idFukushaKensaku" style="width:500px; text-align:left;">
		<form id="frmFukushaLayer" name="frmFukushaLayer">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header cell_center">■複写元</td>
			</tr>
			<tr>
                <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
                    店舗名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngTenpoCode_FukushaMoto" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" >
                    <select id="lngTenpoCode_FukushaMoto" class="sel_100per">
                    </select>
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_InitValue"     value="0">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_FlagNoSelect"  value="0">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaMoto_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                </td>
			</tr>
			</table>

			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header cell_center">■複写先</td>
			</tr>
			<tr>
                <td class="cell_header" width="120px">
                    表示件数
                </td>
                <td class="cell_field" style="padding: 3px;" >
                    <select id="intDisplayCount_Fukusha" class="selNum3">
                    <% For xIdx = 0 To UBound(aparrMaxCount) %>
                        <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(15, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                    <% Next %>
                    </select>
                    件
                </td>
			</tr>
			<tr>
                <td class="cell_header_search TenpoSearchAreaOpenerSecond">
                    店舗名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngTenpoCode_FukushaSaki" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;" >
                    <select id="lngTenpoCode_FukushaSaki" class="sel_100per" style="height:71px;" multiple>
                    </select>
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_InitValue"     value="0">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_FlagNoSelect"  value="1">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                    <input type="hidden" aspitignore="true" id="lngTenpoCode_FukushaSaki_IdTenpoSelect"     value="lngTenpoCode_FukushaMoto">
                </td>
			</tr>
            <tr>
                <td class="cell_header_search">
                    設定
                </td>
                <td class="cell_field">
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" name="rdoSetteiJokyo_Fukusha" 
                            value="<% cwStr(P_CON_SETTEI_JOKYO_ZUMI) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo_Fukusha, P_CON_SETTEI_JOKYO_ZUMI)) %> />設定済
                    </label>
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" name="rdoSetteiJokyo_Fukusha" 
                            value="<% cwStr(P_CON_SETTEI_JOKYO_MISETTEI) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo_Fukusha, P_CON_SETTEI_JOKYO_MISETTEI)) %> />未設定
                    </label>
                    <label for="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>">
                        <input type="radio" id="rdoSetteiJokyo_Fukusha_<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" name="rdoSetteiJokyo_Fukusha"
                            value="<% cwStr(P_CON_SETTEI_JOKYO_ALL) %>" <% cwStr(cfCompareToChecked(apintSetteiJokyo_Fukusha, P_CON_SETTEI_JOKYO_ALL)) %> />全件
                    </label>
                </td>
            </tr>
		    <tr>
			    <td align="right" colspan="2" style="height:40px;">
				    <img src="<% = G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="document.frmFukushaLayer.reset();cfLoadSelect_lngTenpoCode_FukushaSaki();cfLoadSelect_lngTenpoCode_FukushaMoto();"
                        alt="入力リセット" >
				    <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" id="imgSearch_Fukusha" class="img_button" 
                        alt="検索" >
			    </td>
		    </tr>
			</table>

		</form>		
	</div>
		
	<%'明細部%>
	<div id="idFukushaArea_MeisaiWrapper">
	</div>

    <%'メッセージ表示部%>
    <div id="idCommonMessageBlock_Fukusha" class="nodisp messageBlock" style="margin-top:10px; margin-bottom:20px;">
		<img src="<% = G_CON_IMG_BTN_SUB_SEARCH_AGAIN %>" id="imgSearchAgain_Copy" alt="再検索" class="img_right img_button" 
            onclick="$('#idFukushaKensaku').show();$('#idCommonMessageBlock_Fukusha').hide();"/>
        <br><br>
        <div class="forMessage" id="spanJyokenMessage_Fukusha" style="width:90%;text-align:center;"></div>
    </div>
	
</div>