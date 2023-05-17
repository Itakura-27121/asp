<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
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
		<td class="cell_header" width="120px">
		    表示件数
		</td>
		<td class="cell_field" colspan="3">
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
            受信内容
        </td>
        <td class="cell_field" colspan="3">
	<% If apstrWkComType = CON_SIIRE Then %>
        <% For xIdx = 0 To apintJushinNaiyoCnt - 1%>
			<label>
			<input type="checkbox" id="strJushinNaiyo_<% cwStr(xIdx) %>" checked/>
			<% cwStr(aparrJushinNaiyoTbl(1,xIdx)) %>
			<input type="hidden" id="intJushinNaiyoValue_<% cwStr(xIdx) %>" value="<% cwStr(aparrJushinNaiyoTbl(0,xIdx)) %>"/>
			</label>	
        <% Next %>
    <% Else %>
        <% For xIdx = 0 To apintJushinNaiyoCnt - 1%>
            <% If (Clng(aparrJushinNaiyoTbl(0,xIdx)) <> P_CON_KBN_GYOMU_URIAGE_MAIL) OR (Clng(aparrJushinNaiyoTbl(0,xIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL AND apblnExist_UriageKihon)  Then %>
			    <label>
			    <input type="checkbox" id="strJushinNaiyo_<% cwStr(xIdx) %>" checked/>
			    <% cwStr(aparrJushinNaiyoTbl(1,xIdx)) %>
			    <input type="hidden" id="intJushinNaiyoValue_<% cwStr(xIdx) %>" value="<% cwStr(aparrJushinNaiyoTbl(0,xIdx)) %>"/>
			    </label>
            <% End If %>
        <% Next%>
    <% End If %>

        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
			メールアドレス
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="strMailAddress" class="txtName txtAlphabet" maxlength="30" />
            ＊
        </td>
    </tr>
	<% If apstrWkComType = CON_SIIRE Then %>
		<tr>
			<td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" width="120px">
				企業名
				<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="lngKigyo" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="lngKigyo" name="lngKigyo" class="sel_100per" size="5" multiple="multiple">
				</select>
				<input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
				<input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
				<input type="hidden" aspitignore="true" id="lngKigyo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
				<input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
			</td>
		</tr>
 		<tr>
			<td class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki" width="120px">
				営業所名
				<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="intEigyosho" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="intEigyosho" name="intEigyosho" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intEigyosho_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="intEigyosho_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="intEigyosho_NoSelectLabelType"  value="0">
				<input type="hidden" aspitignore="true" id="intEigyosho_ValueType"     value="<% cwStr(G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE) %>">
			</td>
		</tr>   
	<% Else %>
		<tr>
			<td class="cell_header_search ShiiresakiSearchAreaOpenerSecond" width="120px">
				仕入先名
				<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="lngShiiresaki" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="lngShiiresaki" name="lngShiiresaki" class="sel_100per" >
				</select>
				<input type="hidden" aspitignore="true" id="lngShiiresaki_InitValue"    value="0">
				<input type="hidden" aspitignore="true" id="lngShiiresaki_FlagNoSelect" value="1">
				<input type="hidden" aspitignore="true" id="lngShiiresaki_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
				<input type="hidden" aspitignore="true" id="lngShiiresaki_ValueType"    value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
			</td>
		</tr>
 		<tr>
			<td class="cell_header_search EigyoshoSearchAreaOpenerSecond" width="120px">
				営業所名
				<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="intEigyosho" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="intEigyosho" name="intEigyosho" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="intEigyosho_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="intEigyosho_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="intEigyosho_NoSelectLabelType"  value="0">
				<input type="hidden" aspitignore="true" id="intEigyosho_ValueType"     value="<% cwStr(G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE) %>">
				<input type="hidden" aspitignore="true" id="intEigyosho_IdShiiresakiSelect"     value="lngShiiresaki">
			</td>
		</tr>   
	<% End If %>

    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(apintMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonShiiresakiCd) %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    <input type="hidden" id="hidintJushinNaiyoCnt" value="<% cwStr(apintJushinNaiyoCnt) %>" />
    <input type="hidden" id="hidstrJushinNaiyo" value="" />
	<input type="hidden" id="strSelKigyoName"/>
	<input type="hidden" id="strSelEigyoshoName"/>
	<input type="hidden" id="strSelShiiresakiName" />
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
If apstrWkComType = CON_SIIRE Then
	'営業所検索レイヤー用
	Call asCreateEigyoshoSearchLayerHtml_Shiiresaki(True)
	'企業検索レイヤー用
	Call asCreateKigyoSearchLayerHtml_Shiiresaki(True)
Else
	'仕入先検索レイヤー用
	Call csCreateShiiresakiSearchLayerHtml_Param(True)
	'営業所検索レイヤー用
	Call asCreateEigyoshoSearchLayerHtml_Param(True)
End If
'--------------------------------------------------
' メールアドレス設定レイヤ
'--------------------------------------------------
Call asCreateHtml_MailAddressLayer()

'--------------------------------------------------
' メール受信設定レイヤ
'--------------------------------------------------
Call asCreateHtml_MailConfigLayer()

'--------------------------------------------------
' 売上報告メール送信設定レイヤ
'--------------------------------------------------
Call asCreateHtml_UriageMailSetteiLayer()

'--------------------------------------------------
' 出力項目設定レイヤ
'--------------------------------------------------
Call asCreateHtml_UriageMailSetteiItemLayer()

'--------------------------------------------------
' 店舗設定レイヤ
'--------------------------------------------------
Call asCreateHtml_UriageMailSetteiTenpoLayer()

End Sub

Sub asCreateHtml_MailAddressLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MailAddressLayer()
'*  機能概要    : メールアドレス設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
%>
<div id="divInsertLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div id="divTitle" class="divTitleBox3"></div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Insert" style="margin-top: 10px;">
    <form id="frmInsert" name="frmInsert">
        <table width="600px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="200px">
				メールアドレス
            </td>
            <td class="cell_field" width="400px" nowrap>
                <input type="text" id="strMailAddress_Insert" class="txtName txtAlphabet" maxlength="50"
                 value="" />
				 <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="200px">
				受信設定名称
            </td>
            <td class="cell_field" width="400px" nowrap>
                <input type="text" id="strJushinConfigName_Insert" class="txtName" maxlength="50"
                 value="" />
				<img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>"/>
            </td>
        </tr>
        </table>
        
        <div id="divMeisai_Insert" style="margin:10px 0px 10px 0px;">
        </div>
        
        <div id="divCopy" width="100%" class="clsUpdate_Insert">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_COPYINSERT) %>" name="imgCopy_Insert" class="img_button left" style="margin: 0px 10px 0px 0px;"
             alt="複写" title="複写" />
        </div>
        <div id="divDelete" width="100%" class="clsUpdate_Insert">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgDelete_Insert" class="img_button right" style="margin: 0px 10px 0px 0px;"
             alt="削除" title="削除" />
        </div>
        <div id="divInsert" width="100%" class="clsInsert_Insert">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgInsert_Insert" class="img_button right" style="margin: 0px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
        <div id="divUpdate" width="100%" class="clsUpdate_Insert">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUpdate_Insert" class="img_button right" style="margin: 0px 10px 0px 0px;"
             alt="更新" title="更新" />
        </div>        

		<div id="divSendMail" style="margin-top:20px;margin-left:150px;">
			<label>
				<input type="checkbox" id="chkSendMail" checked/>登録後確認メールを送信
			</label>
        </div>
        
        <%'重複エラー用メッセージ領域'%>
        <div id="idDupliMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 0px 0px 0px;text-align:center;">
            <div id="spanDupliMessage_Insert" class="forMessage"></div>
        </div>
        
        <input type="hidden" id="lngMailAddressId_Insert" />
        <input type="hidden" id="hidCopyMode" value="0" />  

    </form>
    </div>
</div>

<%
End Sub

Sub asCreateSoushinTimeTbl(vDataTbl)

'************************************************************************
'*  関数名      : Sub asCreateSoushinTimeTbl()
'*  機能概要    : 送信時刻セレクトボックスの生成（即時対応）
'*  引数        : vDataTbl：セレクトボックス生成元データ
'*  備考        : 
'*  更新履歴    : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永          
'************************************************************************
Dim xIdx
Dim xValue
Dim xLabel
Dim xstrValue

    For xIdx = 0 To UBound(vDataTbl, 2)
		xValue = vDataTbl(0, xIdx)
		xLabel = cfHtmlEncode(vDataTbl(1, xIdx))
		If IsNull(xValue) Then
			xstrValue = ""
		Else
			xstrValue = CStr(xValue)
		End If
		If xstrValue = "" Then
			Response.Write "<option value=""" & xValue & """ selected>" & xLabel & "</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & xValue & """>" & xLabel & "</option>" & vbCrLf
		End If
	Next

End Sub

Sub asCreateHtml_MailConfigLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MailConfigLayer()
'*  機能概要    : メール受信設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
Dim xTsuchiTimeTbl(1,23)
Dim xShoshinTimeTbl(1,47)

Dim xIdx

	For xIdx = 0 To 23
		xTsuchiTimeTbl(0,xIdx) = xIdx
		xTsuchiTimeTbl(1,xIdx) = Right("00" & xIdx,2) & ":30"
	Next

    xShoshinTimeTbl(0,0) = ""
    xShoshinTimeTbl(1,0) = ""
    xShoshinTimeTbl(0,1) = "99:99"
    xShoshinTimeTbl(1,1) = "即時"

	For xIdx = 0 To 22
        If xIdx < 6 Then
            xShoshinTimeTbl(0,2 * xIdx + 2) = Right("00" & xIdx,2) & ":00"
            xShoshinTimeTbl(1,2 * xIdx + 2) = Right("00" & xIdx,2) & ":00"
            xShoshinTimeTbl(0,2 * xIdx + 3) = Right("00" & xIdx,2) & ":30"
            xShoshinTimeTbl(1,2 * xIdx + 3) = Right("00" & xIdx,2) & ":30"
        Else
            xShoshinTimeTbl(0,2 * xIdx + 2) = Right("00" & xIdx + 1,2) & ":00"
            xShoshinTimeTbl(1,2 * xIdx + 2) = Right("00" & xIdx + 1,2) & ":00"
            xShoshinTimeTbl(0,2 * xIdx + 3) = Right("00" & xIdx + 1,2) & ":30"
            xShoshinTimeTbl(1,2 * xIdx + 3) = Right("00" & xIdx + 1,2) & ":30"
        End if
	Next

%>

<div id="divConfigLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div id="divTitle_Config" class="divTitleBox3"></div>
        </div>
    </div>
    <div id="divInsertMode_Config" >
    
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Config" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Config" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Config" style="margin-top: 10px;">
    <form id="frmConfig" name="frmConfig">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr id="trMailAddress">
            <td class="cell_header" width="30%">
				メールアドレス
            </td>
            <td class="cell_field" nowrap>
				<label id="lblMailAddress"></label>
            </td>
        </tr>
		<tr id="trSelectKbn">
			<td class="cell_header" width="30%" >
				選択条件
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
				<label><input type="radio" name="rdoSelectKbn" id="rdoSelectKbn_<% cwStr(P_CON_KBN_SELECT_EIGYOSHO) %>" value="<% cwStr(P_CON_KBN_SELECT_EIGYOSHO) %>" checked />営業所</label>
				<label><input type="radio" name="rdoSelectKbn" id="rdoSelectKbn_<% cwStr(P_CON_KBN_SELECT_TENPO) %>" value="<% cwStr(P_CON_KBN_SELECT_TENPO) %>" />店舗</label>
				</div>
				<div class="clsUpdate_Config">
				<label id="lblSelectCdName"></label>
				</div>
			</td>
		</tr>
		<% If apstrWkComType = CON_SIIRE Then %>
		<tr id="trSelEigyosho">

			<td id="tdSelEigyosho" class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki" width="30%">
				<input type="hidden" class="Id_SelectBox" value="intEigyosho_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
				<div class="clsInsert_Config">
					営業所名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					営業所名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="intEigyosho_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_InitValue"		value="0">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_FlagNoSelect"	value="1">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_EIGYOSHO) %>">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_ValueType"		value="<% cwStr(G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE) %>">				
				</div>
				<div class="clsUpdate_Config">
					<label id="lblEigyoshoName_Config"></label>
				</div>
			</td>
		</tr>
		<tr id="trSelKigyo">
			<td id="tdSelKigyo" class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" width="30%">
				<input type="hidden" class="Id_SelectBox" value="lngKigyo_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />				
				<div class="clsInsert_Config">
					企業名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					企業名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="lngKigyo_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="lngKigyo_Config_InitValue"       value="0">
					<input type="hidden" aspitignore="true" id="lngKigyo_Config_FlagNoSelect" value="1">
					<input type="hidden" aspitignore="true" id="lngKigyo_Config_NoSelectLabelType" value="3">
					<input type="hidden" aspitignore="true" id="lngKigyo_Config_ValueType"       value="<% cwStr(G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE) %>">				
				</div>
				<div class="clsUpdate_Config">
					<label id="lblKigyoName_Config"></label>
				</div>
			</td>			
		</tr>
		<tr id="trSelTenpo">
			<td id="tdSelTenpo" class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" width="30%">
				<input type="hidden" class="Id_KigyoSelect" value="lngKigyo_Config" />
				<input type="hidden" class="Id_SelectBox" value="intTenpo_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
				<div class="clsInsert_Config">
					店舗名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					店舗名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="intTenpo_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="intTenpo_Config_InitValue"		value="0">
					<input type="hidden" aspitignore="true" id="intTenpo_Config_FlagNoSelect"	value="0">
					<input type="hidden" aspitignore="true" id="intTenpo_Config_ValueType"		value="<% cwStr(G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE) %>">					
					<input type="hidden" aspitignore="true" id="intTenpo_Config_IdKigyoSelect"    value="lngKigyo_Config"/>
				</div>
				<div class="clsUpdate_Config">
					<label id="lblTenpoName_Config"></label>
				</div>
			</td>
		</tr>
		<% Else %>
		<tr id="trSelShiiresaki">
			<td id="tdSelShiiresaki" class="cell_header_search ShiiresakiSearchAreaOpenerSecond" width="30%">
				<input type="hidden" class="Id_SelectBox" value="lngShiiresaki_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
				<div class="clsInsert_Config">
					仕入先名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					仕入先名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="lngShiiresaki_Config" name="lngShiiresaki_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="lngShiiresaki_Config_InitValue"		    value="0">
					<input type="hidden" aspitignore="true" id="lngShiiresaki_Config_FlagNoSelect"	    value="1">
					<input type="hidden" aspitignore="true" id="lngShiiresaki_Config_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
					<input type="hidden" aspitignore="true" id="lngShiiresaki_Config_ValueType"		    value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
				</div>
				<div class="clsUpdate_Config">
					<label id="lblShiiresakiName_Config"></label>
				</div>
			</td>
		</tr>
		<tr id="trSelEigyosho">

			<td id="tdSelEigyosho" class="cell_header_search EigyoshoSearchAreaOpenerSecond" width="30%">
				<input type="hidden" class="Id_ShiiresakiSelect" value="lngShiiresaki_Config" />
				<input type="hidden" class="Id_SelectBox" value="intEigyosho_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />				
				<div class="clsInsert_Config">
					営業所名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					営業所名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="intEigyosho_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_InitValue"		value="0">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_FlagNoSelect"	value="1">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_EIGYOSHO) %>">
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_ValueType"		value="<% cwStr(G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE) %>">				
					<input type="hidden" aspitignore="true" id="intEigyosho_Config_IdShiiresakiSelect" value="lngShiiresaki_Config"/>
				</div>
				<div class="clsUpdate_Config">
					<label id="lblEigyoshoName_Config"></label>
				</div>
			</td>
		</tr>
		<tr id="trSelTenpo">
			<td id="tdSelTenpo" class="cell_header_search TenpoSearchAreaOpenerSecond" width="30%">
				<input type="hidden" class="Id_SelectBox" value="intTenpo_Config" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
				<div class="clsInsert_Config">
					店舗名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" style="vertical-align: middle;">
				</div>
				<div class="clsUpdate_Config">
					店舗名
				</div>
			</td>
			<td class="cell_field" nowrap>
				<div class="clsInsert_Config">
					<select id="intTenpo_Config" class="sel_100per">
					</select>
					<input type="hidden" aspitignore="true" id="intTenpo_Config_InitValue"		value="0">
					<input type="hidden" aspitignore="true" id="intTenpo_Config_FlagNoSelect"	value="0">
					<input type="hidden" aspitignore="true" id="intTenpo_Config_ValueType"		value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">					
				</div>
				<div class="clsUpdate_Config">
					<label id="lblTenpoName_Config"></label>
				</div>
			</td>
		</tr>
		<% End If %>
		<tr id="trSending">
			<td class="cell_header" width="30%">
				送信タイミング
			</td>
			<td class="cell_field" nowrap>
				<label for="rdoSendingKbn_<% cwStr(P_CON_KBN_SENDING_ALLTIME) %>">
				<input type="radio" name="rdoSendingKbn" id="rdoSendingKbn_<% cwStr(P_CON_KBN_SENDING_ALLTIME) %>" value="<% cwStr(P_CON_KBN_SENDING_ALLTIME) %>" checked/>
				常時
				</label>
				<label for="rdoSendingKbn_<% cwStr(P_CON_KBN_SENDING_JUCHU) %>">
				<input type="radio" name="rdoSendingKbn" id="rdoSendingKbn_<% cwStr(P_CON_KBN_SENDING_JUCHU) %>" value="<% cwStr(P_CON_KBN_SENDING_JUCHU) %>"/>
				受注有時
				</label>			
			</td>
		</tr>
		<tr id="trMailMeisaiDispFlg">
			<td class="cell_header" width="30%">
				メール本文に明細を表示
			</td>
			<td class="cell_field" nowrap>
				<label for="rdoShokuzaiMeisaiDispKbn_<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_OFF) %>">
				<input type="radio" name="rdoShokuzaiMeisaiDispKbn" id="rdoShokuzaiMeisaiDispKbn_<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_OFF) %>" value="<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_OFF) %>" checked/>
				表示しない
				</label>
				<label for="rdoShokuzaiMeisaiDispKbn_<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_ON) %>">
				<input type="radio" name="rdoShokuzaiMeisaiDispKbn" id="rdoShokuzaiMeisaiDispKbn_<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_ON) %>" value="<% cwStr(P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_ON) %>"/>
				表示する
				</label>
			</td>
		</tr>
		<tr id="trTsuChiTime">
			<td class="cell_header" width="30%">
				通知時刻
			</td>
			<td class="cell_field">
			<br />
			<% For xIdx = 0 To 23 %>
				<%'メンテ時間は非表示 %>
				<% If xTsuchiTimeTbl(1,xIdx) = "05:30" Or xTsuchiTimeTbl(1,xIdx) = "06:30" Then%>
				<label style="visibility:hidden;float:left;width:60px;"><input type="checkbox" id="chkTimeList_<% cwStr(xIdx)%>" name="chkTimeList_<% cwStr(xIdx)%>"/><% cwStr(xTsuchiTimeTbl(1,xIdx))%></label>
				<% Else %>
				<label style="display:block;float:left;width:60px;"><input type="checkbox" id="chkTimeList_<% cwStr(xIdx)%>" name="chkTimeList_<% cwStr(xIdx)%>"/><% cwStr(xTsuchiTimeTbl(1,xIdx))%></label>
				<% End If %>
				<% If xTsuchiTimeTbl(1,xIdx) = "05:30" Or xTsuchiTimeTbl(1,xIdx) = "11:30" Or xTsuchiTimeTbl(1,xIdx) = "17:30" Then %>
					<br /><br />
				<% End If %>
			<% Next %>
			<br /><br />
			</td>
		</tr>
        </table>

		<div id="divJuchuOshirase">
			<span style="color:red;">※常時の場合、受注がない場合でも受注0件でメールが送信されます。<br />
									 　受注有時の場合、受注無し時とメール障害発生時の切り分けが出来ないためご注意下さい。</span>
			<table width="100%" class="tbl_radius tbl_shadow tbl_border">
				<tr>
					<td class="cell_header" width="30%">
						メール本文
					</td>
					<td class="cell_field" nowrap>
						<label for="rdoJuchuMeisaiDispKbn_<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_OFF) %>">
						<input type="radio" name="rdoJuchuMeisaiDispKbn" id="rdoJuchuMeisaiDispKbn_<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_OFF) %>" value="<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_OFF) %>" checked/>
						受注状況のみ
						</label>
						<label for="rdoJuchuMeisaiDispKbn_<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_ON) %>">
						<input type="radio" name="rdoJuchuMeisaiDispKbn" id="rdoJuchuMeisaiDispKbn_<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_ON) %>" value="<% cwStr(P_CON_KBN_JUCHU_MEISAI_DISPLAY_ON) %>"/>
						受注状況と受注明細
						</label>
					</td>
				</tr>
			</table>
			<span style="color:red;">※受注状況は、企業または店舗毎の受注状況(受注有時は○、受注無時は×)です。<br />
									 　受注明細は、食材単位の受注数量です。</span>	
		</div>
  		<div id="divHacchuOshirase">
			<span style="color:red;">※常時の場合、発注コメントがない場合でも発注コメント0件でメールが送信されます。<br />
									 　発注コメント有時の場合、発注コメント無し時とメール障害発生時の切り分けが出来ないためご注意下さい。</span>
		</div>
		<div id="divSendTime">
			<table width="100%" class="tbl_radius tbl_shadow tbl_border">
				<tr>
					<td class="cell_header" width="30%">
						送信時刻
					</td>
					<td class="cell_field" nowrap>
						<select id="selSendingTime" name="selSendingTime">
						<% Call asCreateSoushinTimeTbl(xShoshinTimeTbl) %>
						</select>
					</td>
				</tr>
			</table>
		</div>
		<div id="divSendTimeMessage_Juchu">
			<span style="color:red;">※送信時刻が未設定の場合、締時刻の都度受注メールが送信されます。送信時刻を設定した場合、<br />
									 　設定した時刻に１日１回送信が行われます。設定する場合は、締時刻後３０分以上の時刻を設定してください。</span>				
		</div>
		<div id="divSendTimeMessage_Hacchu">
			<span style="color:red;">※送信時刻が未設定の場合、締時刻の都度発注コメントメールが送信されます。送信時刻を設定した場合、<br />
									 　設定した時刻に１日１回送信が行われます。設定する場合は、締時刻後３０分以上の時刻を設定してください。</span>				
		</div>
        <div id="divSendTimeMessage_TohoHacchu" class="nodisp">
			<span style="color:red;">※送信時刻が未設定の場合、締時刻の都度受注メールが送信されます。<br />
            ※送信時刻が"即時"の場合、企業からアスピットに発注データが連携されたタイミングでメールが送信されます<br />
            ※送信時刻に時刻を設定した場合、設定した時刻に１日１回送信が行われます。設定する場合は、締時刻後３０分以上の時刻を設定してください。</span>				
		</div>

        <%'重複エラー用メッセージ領域'%>
        <div id="idDupliMessageBlock_Config" class="nodisp messageBlock" style="width:80%; padding: 35px 0px 0px 30px; float:left;">
            <div id="spanDupliMessage_Config" class="forMessage"></div>
        </div>
		      
        <div id="divDelete_Config" width="100%" class="clsUpdate_Config">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgDelete_Config" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="削除" title="削除" />
        </div>
        <div id="divInsert_Config" width="100%" class="clsInsert_Config">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgInsert_Config" class="img_button right" style="margin: 10px 10px 0px 0px; float:right;"
             alt="登録" title="登録" />
        </div>
        <div id="divUpdate_Config" width="100%" class="clsUpdate_Config">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUpdate_Config" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
        </div>        

		<input type="hidden" id="intGyomuNaiyo" />
        <input type="hidden" id="lngMailAddressId_Config" />
		<input type="hidden" id="lngShiiresakiCd_Config" />
        <input type="hidden" id="intEigyoshoCd_Config" />
        <input type="hidden" id="lngKigyoCd_Config" />
        <input type="hidden" id="intTenpoCd_Config" />
             
        <div id="divMeisai_Config">
        </div>
    </form>
    </div>
</div>

<%

'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If apstrWkComType = CON_SIIRE Then
	'営業所検索レイヤー用
	Call asCreateEigyoshoSearchLayerHtml_Shiiresaki(True)
	'企業検索レイヤー用
	Call asCreateKigyoSearchLayerHtml_Shiiresaki(True)
	'店舗検索レイヤー用
	Call csCreateTenpoSearchLayerHtml_Shiiresaki(True)
Else
	'営業所検索レイヤー用
	Call asCreateEigyoshoSearchLayerHtml_Param(True)
	'店舗検索レイヤー用
	Call csCreateTenpoSearchLayerHtml_Param(True)
End If

End Sub

Sub asCreateHtml_UriageMailSetteiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageMailSetteiLayer()
'*  機能概要    : 売上報告メール送信設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
<div id="divUriageMailSetteiLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div class="divTitleBox3">売上報告メール送信設定</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_UriageMailSetteiLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="idMessage_UriageMailSetteiLayer" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_UriageMailSetteiLayer" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub

Sub asCreateHtml_UriageMailSetteiItemLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageMailSetteiItemLayer()
'*  機能概要    : 出力項目設定（売上報告メール）レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
<div id="divUriageMailSetteiItemLayer" class="PopupWrapperSecond">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div class="divTitleBox3">出力項目設定（売上報告メール）</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_UriageMailSetteiItemLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="idMessage_UriageMailSetteiItemLayer" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_UriageMailSetteiItemLayer" style="margin-top: 10px;">
    </div>
</div>

<%
End Sub

Sub asCreateHtml_UriageMailSetteiTenpoLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageMailSetteiTenpoLayer()
'*  機能概要    : 店舗設定（売上報告メール）レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
<div id="divUriageMailSetteiTenpoLayer" class="PopupWrapperSecond">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloserSecond">
    <div class="divTitleBox1 divTitleBox1Red">
        <div class="divTitleBox2 divTitleBox2Red">
            <div class="divTitleBox3">店舗設定（売上報告メール）</div>
        </div>
    </div>

    <%'レイヤメイン領域'%>
    <div id="divMain_UriageMailSetteiTenpoLayer" style="margin-top: 10px;">

		<form id="frmUriageMail_TenpoSearch" class="clearfix">
			<table style="width:450px; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idUriageMailTenpoLayer_lngDisplayCount" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idUriageMail_TenpoSearch_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idUriageMail_TenpoSearch_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idUriageMail_TenpoSearch_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					選択
				</td>
				<td class="common_search_cell_field">

                    <label for="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_ALL) %>">
                        <input type="radio" name="lngUriageMail_Select" id="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_ALL) %>" 
                            value="<% cwStr(P_CON_KBN_SELECT_ALL) %>" checked />全て
                    </label>
                    <label for="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_ON) %>"> 
                        <input type="radio" name="lngUriageMail_Select" id="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_ON) %>" 
                            value="<% cwStr(P_CON_KBN_SELECT_ON) %>" />有り
                    </label>
                    <label for="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_OFF) %>"> 
                        <input type="radio" name="lngUriageMail_Select" id="lngUriageMail_Select<% cwStr(P_CON_KBN_SELECT_OFF) %>" 
                            value="<% cwStr(P_CON_KBN_SELECT_OFF) %>" />無し
                    </label>

				</td>
			</tr>

			</table>
		</form>

    </div>
	<%'コマンドボタン部%>
	<div id="idUriageMail_TenpoSearchArea_CommandWrapper" style="width:100%; height:30px;margin-top:10px;"">
		<table width="100%">
		<tr>
			<td width="50%" class="cell_center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idUriageMail_TenpoSearchArea_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" class="cell_center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idUriageMail_TenpoSearchArea_btnSearch" 
                    name="idUriageMail_TenpoSearchArea_btnSearch"  class="img_button" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>

    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_UriageMailSetteiTenpoLayer" class="nodisp messageBlock" style="width:100%; padding: 0px 0px 0px 0px;">
        <div id="idMessage_UriageMailSetteiTenpoLayer" class="forMessage" style="text-align: center;"></div>
    </div>
	<%'明細部%>
	<div id="divMain_UriageMailSetteiTenpoLayer_Meisai" style="width:100%; margin-top:10px;">

	</div>

</div>

<%
End Sub
%>


