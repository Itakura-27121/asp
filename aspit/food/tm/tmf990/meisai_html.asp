<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmConfig" name="frmConfig" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divMeisai" style="height:auto;">
<%
	Call asCreateChushutsuConfigHtml()
 %>

</div>
</form>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 840px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3"><span id="lblUploadLayerTitle"></span></div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>



<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

'業態検索レイヤー用
Call csCreateGyotaiSearchLayerHtml_Param(False)

End Sub


Sub asCreateChushutsuConfigHtml()
'************************************************************************
'*  関数名      : Sub asCreateChushutsuConfigHtml()
'*  機能概要    : 表示画面のHTMLを出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xTani
Dim xTaishoData
Dim xFileType
Dim xHeader
Dim xTenpoInfo
Dim xTenpoInfoItem
Dim xTenpoInfoFormat
Dim xMenuInfo

Dim xIdx

    '検索引き継ぎ値(DL画面.戻るボタンクリック時)  or  初期値(初期表示時)
    xTani            = cfNullToDefault(CStr(Request("hidBackParam_lngTani")),P_CON_TANI_TENPO)
    xTaishoData      = cfNullToDefault(CStr(Request("hidBackParam_lngTaishoData")),P_CON_TAISHO_MENU)
    xFileType        = cfNullToDefault(CStr(Request("hidBackParam_lngFileType")),P_CON_FILETYPE_CSV)
    xHeader          = cfNullToDefault(CStr(Request("hidBackParam_lngHeader")),P_CON_HEADER_ARI)
    xTenpoInfo       = cfNullToDefault(CStr(Request("hidBackParam_lngTenpoInfo")),P_CON_TENPO_INFO_NASHI)
    xTenpoInfoItem   = cfNullToDefault(CStr(Request("hidBackParam_lngTenpoInfoItem")),P_CON_TENPO_ITEM_CDNM)
    xTenpoInfoFormat = cfNullToDefault(CStr(Request("hidBackParam_lngTenpoInfoFormat")),P_CON_TENPO_FORMAT_HEADER)
    xMenuInfo        = cfNullToDefault(CStr(Request("hidBackParam_lngMenuInfo")),P_CON_MENU_INFO_ALL)

%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	
    <div id="divDownloadOption" style="width:800px;">

	<table  class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;width:800px;">
    <% If apintFcMode = G_CON_FC_MODE_NORMAL Then %>
	    <tr>
		    <td class="common_search_cell_header" style="width:130px;">
			    単位
		    </td>
		    <td class="cell_field" colspan="3">
			    <input type="radio" value="<%=P_CON_TANI_GYOTAI %>" name="rdoTani" id="rdoTani_Gyotai" 
                    <% cwStr(cfCompareToChecked(xTani, P_CON_TANI_GYOTAI)) %> />
			    <label for="rdoTani_Gyotai" id="lblDateType_Gyotai">業態メニュー</label>				
			    <input type="radio" value="<%=P_CON_TANI_TENPO %>" name="rdoTani" id="rdoTani_Tenpo" 
                    <% cwStr(cfCompareToChecked(xTani, P_CON_TANI_TENPO)) %> />
			    <label for="rdoTani_Tenpo" id="lblDateType_Tenpo">店舗メニュー</label>			
		    </td>
	    </tr>
    <%Else %>
		<input type="radio" name="rdoTani"  value="<%=P_CON_TANI_TENPO %>" checked style="display:none;" />
    <%End If %>
	<tr>
        <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
		<td class="common_search_cell_header">
			データ区分
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="<%=P_CON_TAISHO_MENU %>" name="rdoTaishoData" id="rdoTaishoData_Menu" <% cwStr(cfCompareToChecked(xTaishoData, P_CON_TAISHO_MENU)) %>>
			<label for="rdoTaishoData_Menu" id="lblTaishoData_Menu">店舗メニュー</label>	
			<input type="radio" value="<%=P_CON_TAISHO_MENUBUMON %>" name="rdoTaishoData" id="rdoTaishoData_MenuBumon" <% cwStr(cfCompareToChecked(xTaishoData, P_CON_TAISHO_MENUBUMON)) %>>
			<label for="rdoTaishoData_MenuBumon" id="lblTaishoData_MenuBumon">店舗メニュー部門</label>			
		</td>
        <%Else %>
		<td class="common_search_cell_header">
			対象データ
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="<%=P_CON_TAISHO_MENU %>" name="rdoTaishoData" id="rdoTaishoData_Menu" <% cwStr(cfCompareToChecked(xTaishoData, P_CON_TAISHO_MENU)) %>>
			<label for="rdoTaishoData_Menu" id="lblTaishoData_Menu">メニュー</label>	
			<input type="radio" value="<%=P_CON_TAISHO_MENUBUMON %>" name="rdoTaishoData" id="rdoTaishoData_MenuBumon" <% cwStr(cfCompareToChecked(xTaishoData, P_CON_TAISHO_MENUBUMON)) %>>
			<label for="rdoTaishoData_MenuBumon" id="lblTaishoData_MenuBumon">メニュー部門</label>			
		</td>

        <%End If %>
	</tr>	
    <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
	    <tr>
		    <td class="common_search_cell_header">
			    企業名（R）
		    </td>
		    <td class="cell_field" style="padding-left: 6px;" colspan="3">

			    <select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			    </select>
			    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% cwStr(Request("hidBackParam_strKigyoNm")) %>">
			    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="0">
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener" name="idTenpoArea">
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" style="vertical-align: middle;width:20px;height:20px;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field cell_select_field" name="idTenpoArea" >
                <table style ="width:100%;height:100%">
                    <tr>
                        <td style="width:180px;" rowspan="2">
			                <select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple="multiple">
			                </select>
			                <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="0">
			                <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			                <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
			                <input type="hidden" id="idTenpoSelector_InitValue"         value="<% cwStr(Request("hidBackParam_strTenpoNm")) %>">
                        </td>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgTenpoAll" class="img_button" alt="全選択" title="全選択" />
                        </td>
                    </tr>
                    <tr>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgTenpoAllCancel" class="img_button" alt="全選択解除" title="全選択解除" />
                        </td>
                    </tr>
                </table>
		    </td>
	    </tr>

    <%Else %>

	    <tr>
		    <td class="cell_header_search GyotaiSearchAreaOpener" >
		        業態名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" style="vertical-align: middle;width:20px;height:20px;">
			    <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />			 
		    </td>
		    <td class="cell_field cell_select_field">
                <table style ="width:100%;height:100%">
                    <tr>
                        <td style="width:140px;" rowspan="2">
			                <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="5" multiple="multiple">
			                </select>
			                <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% cwStr(Request("hidBackParam_strGyotaiNm")) %>">
			                <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="0">
			                <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
		   		            <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">					
                        </td>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgGyotaiAll" class="img_button" alt="全選択" title="全選択" />
                        </td>
                    </tr>
                    <tr>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgGyotaiAllCancel" class="img_button" alt="全選択解除" title="全選択解除" />
                        </td>
                    </tr>
                </table>

            </td>
		    <td class="cell_header_search TenpoSearchAreaOpener" name="idTenpoArea" >
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" style="vertical-align: middle;width:20px;height:20px;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field cell_select_field" name="idTenpoArea" >
                <table style ="width:100%;height:100%">
                    <tr>
                        <td style="width:210px;" rowspan="2">
			                <select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple="multiple">
			                </select>
			                <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="0">
			                <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			                <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
			                <input type="hidden" id="idTenpoSelector_InitValue"         value="<% cwStr(Request("hidBackParam_strTenpoNm")) %>">
                        </td>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgTenpoAll" class="img_button" alt="全選択" title="全選択" />
                        </td>
                    </tr>
                    <tr>
                        <td>
                            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgTenpoAllCancel" class="img_button" alt="全選択解除" title="全選択解除" />
                        </td>
                    </tr>
                </table>
		    </td>
		 	    
	    </tr>
    <%End If %>

	<tr>
		<td class="common_search_cell_header cell_center" colspan = "4">
			ダウンロード出力条件
		</td>
	</tr>
    <tr>
        <%If (apintFcMode = G_CON_FC_MODE_NORMAL) AND (apstrOutputTypeSelectKigyoCsv = CStr(aplngLogonKigyoCd)) Then%>
        <td colspan="4" id="idOutputTypeTd">
        <%Else %>
        <td colspan="4" id="idOutputTypeTd" style="display:none;">
        <%End If %>
            <table style="margin:-2px;width:100.5%">
		        <tr>
			        <td class="common_search_cell_header" width="130px">
				        ファイル出力形式 
			        </td>
			        <td class="cell_field">
				        <input type="radio" value="<%=P_CON_FILETYPE_CSV %>" name="rdoFileType" id="rdoFileType_CSV" <% cwStr(cfCompareToChecked(xFileType, P_CON_FILETYPE_CSV)) %> />
				        <label for="rdoFileType_CSV" id="lblFileType_CSV">CSV</label>				
				        <input type="radio" value="<%=P_CON_FILETYPE_KOTEI %>" name="rdoFileType" id="rdoFileType_Koteicho" <% cwStr(cfCompareToChecked(xFileType, P_CON_FILETYPE_KOTEI)) %> />
				        <label for="rdoFileType_Koteicho" id="lblFileType_Koteicho">固定長</label>			
			        </td>
		        </tr>
		        <tr>
			        <td class="common_search_cell_header">
				        固定長ﾍｯﾀﾞｰ出力
			        </td>
			        <td class="cell_field" >
				        <input type="radio" value="<%=P_CON_HEADER_ARI %>" name="rdoHeader" id="rdoHeader_Ari" <% cwStr(cfCompareToChecked(xHeader, P_CON_HEADER_ARI)) %> />
				        <label for="rdoHeader_Ari" id="lblHeader_Ari">出力あり</label>				
				        <input type="radio" value="<%=P_CON_HEADER_NASHI %>" name="rdoHeader" id="rdoHeader_Nashi" <% cwStr(cfCompareToChecked(xHeader, P_CON_HEADER_NASHI)) %> />
				        <label for="rdoHeader_Nashi" id="lblHeader_Nashi">出力なし</label>			
			        </td>
		        </tr>
             </table>
             <input type="hidden" id="hidOutputTypeDispKigyoList" value="<% = apstrOutputTypeSelectKigyoCsv %>" />
        </td>
    </tr>

	<tr>
		<td class="common_search_cell_header" style="width:130px;">
            <label id="lblTenpoInfo">	
				店舗情報
            </label>
		</td>
		<td class="cell_field" colspan = "3">
			<input type="radio" value="<%=P_CON_TENPO_INFO_ARI %>" name="rdoTenpoInfo" id="rdoTenpoInfo_Ari" <% cwStr(cfCompareToChecked(xTenpoInfo, P_CON_TENPO_INFO_ARI)) %> />
			<label for="rdoTenpoInfo_Ari" id="lblTenpoInfo_Ari">出力あり</label>				
			<input type="radio" value="<%=P_CON_TENPO_INFO_NASHI %>" name="rdoTenpoInfo" id="rdoTenpoInfo_Nashi" <% cwStr(cfCompareToChecked(xTenpoInfo, P_CON_TENPO_INFO_NASHI)) %> />
			<label for="rdoTenpoInfo_Nashi" id="lblTenpoInfo_Nashi">出力なし</label>			
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
            <label id="lblTenpoInfoItem">	
				店舗情報出力項目
            </label>
		</td>
		<td class="cell_field" colspan = "3">
			<input type="radio" value="<%=P_CON_TENPO_ITEM_CD %>" name="rdoTenpoInfoItem" id="rdoTenpoInfoItem_Cd" <% cwStr(cfCompareToChecked(xTenpoInfoItem, P_CON_TENPO_ITEM_CD)) %> />
			<label for="rdoTenpoInfoItem_Cd" id="lblTenpoInfoItem_Cd">店舗ｺｰﾄﾞ</label>				
			<input type="radio" value="<%=P_CON_TENPO_ITEM_NM %>" name="rdoTenpoInfoItem" id="rdoTenpoInfoItem_Nm" <% cwStr(cfCompareToChecked(xTenpoInfoItem, P_CON_TENPO_ITEM_NM)) %> />
			<label for="rdoTenpoInfoItem_Nm" id="lblTenpoInfoItem_Nm">店舗名</label>			
			<input type="radio" value="<%=P_CON_TENPO_ITEM_CDNM %>" name="rdoTenpoInfoItem" id="rdoTenpoInfoItem_CdNm" <% cwStr(cfCompareToChecked(xTenpoInfoItem, P_CON_TENPO_ITEM_CDNM)) %> />
			<label for="rdoTenpoInfoItem_CdNm" id="lblTenpoInfoItem_CdNm">店舗ｺｰﾄﾞ/店舗名</label>			
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
            <label id="lblTenpoInfoFormat">	
				店舗情報出力方式
            </label>
		</td>
		<td class="cell_field" colspan = "3">
			<input type="radio" value="<%=P_CON_TENPO_FORMAT_HEADER %>" name="rdoTenpoInfoFormat" id="rdoTenpoInfoFormat_H" <% cwStr(cfCompareToChecked(xTenpoInfoFormat, P_CON_TENPO_FORMAT_HEADER)) %> />
			<label for="rdoTenpoInfoFormat_H" id="lblTenpoInfoFormat_H">ﾍｯﾀﾞｰ出力</label>				
			<input type="radio" value="<%=P_CON_TENPO_FORMAT_ITEM %>" name="rdoTenpoInfoFormat" id="rdoTenpoInfoFormat_I" <% cwStr(cfCompareToChecked(xTenpoInfoFormat, P_CON_TENPO_FORMAT_ITEM)) %> />
			<label for="rdoTenpoInfoFormat_I" id="lblTenpoInfoFormat_I">項目追加出力</label>			
		</td>
	</tr>

	<tr>
		<td class="common_search_cell_header">
			重複ﾒﾆｭｰ情報出力
		</td>
		<td class="cell_field" colspan = "3">
			<input type="radio" value="<%=P_CON_MENU_INFO_ALL %>" name="rdoMenuInfo" id="rdoMenuInfo_All" <% cwStr(cfCompareToChecked(xMenuInfo, P_CON_MENU_INFO_ALL)) %> />
			<label for="rdoMenuInfo_All" id="lblMenuInfo_All">全て</label>				
			<input type="radio" value="<%=P_CON_MENU_INFO_MERGE %>" name="rdoMenuInfo" id="rdoMenuInfo_Merge" <% cwStr(cfCompareToChecked(xMenuInfo, P_CON_MENU_INFO_MERGE)) %> />
			<label for="rdoMenuInfo_Merge" id="lblMenuInfo_Merge">マージ</label>　※重複情報は併合して出力
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			ソート順
		</td>
		<td class="cell_field" colspan = "3">
			<label id="lblTenpoCd">店舗ｺｰﾄﾞ：</label>		
            <input type="text" id="txtTenpoCd" name="txtTenpoCd" size ="1" maxlength="1" value="<% cwStr(cfNullToDefault(Request("hidBackParam_txtTenpoCd"),P_CON_DEFAULT_SORT_TENPO_CD)) %>" />
                		
			<label>　ﾒﾆｭｰ部門ｺｰﾄﾞ：</label>	
            <input type="text" id="txtMenuBumonCd" name="txtMenuBumonCd" size ="1" maxlength="1" value="<% cwStr(cfNullToDefault(Request("hidBackParam_txtMenuBumonCd"),P_CON_DEFAULT_SORT_TENPO_BUMON_MENU_CD)) %>"/>
		
			<label>　ﾒﾆｭｰｺｰﾄﾞ：</label>	
            <input type="text" id="txtMenuCd" name="txtMenuCd" size ="1" maxlength="1" value="<% cwStr(cfNullToDefault(Request("hidBackParam_txtMenuCd"),P_CON_DEFAULT_SORT_TENPO_MENU_CD)) %>"/>
		</td>
	</tr>

	<tr>
		<td class="common_search_cell_header">
			対象日
		</td>
		<td class="cell_field"  colspan = "3">
			<div id="divYearFrom"  style="float:left;" >
    	    <input type="text"  id="dateTargetDateFrom_Y" name="dateTargetDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	        maxlength="4"  value="<% cwStr(Request("hidBackParam_dateTargetDateFrom_Y")) %>">年
		    </div>			
			<div id="divDate" style="float:left;">
			<select id="dateTargetDateFrom_M" name="dateTargetDateFrom_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfNullToDefault(CStr(Request("hidBackParam_dateTargetDateFrom_M")),"NOSELECT"), "NOSELECT") %>
			</select>月				
			</div>
			<div id="divDateFrom" style="float:left;">
			<select id="dateTargetDateFrom_D" name="dateTargetDateFrom_D"aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfNullToDefault(CStr(Request("hidBackParam_dateTargetDateFrom_D")),"NOSELECT"), "NOSELECT") %>
			</select>日
			<span id="dateTargetDateFrom_W">　</span>
			<img name="imgUpdateDateFrom_Calender" id="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			</div>
		</td>		
	</tr>
	</table>
	
    <div style="width:800px;">
	    <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
	     alt="入力リセット" title="入力リセット" />

         </div>

	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= Right(Session("PROCID"),1) %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmConfig" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_DOWNLOAD %>"/>
	<input type="hidden" id="hidComType" name="hidComType" value="<% = Trim(Session("wk_ComType")) %>"/>
    <%If apintFcMode = G_CON_FC_MODE_NORMAL Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngLogonKigyoCd %>"/>	    	
    <%End If %>

	<%'ダウンロード実行用hidden%>
	<input type="hidden" name="hidKigyoSelect"  id="hidKigyoSelect"/>
    <input type="hidden" name="hidTenpoSelect"  id="hidTenpoSelect"/>
	<input type="hidden" name="hidGyotaiSelect" id="hidGyotaiSelect"/>
	<input type="hidden" name="hidOutputType"   id="hidOutputType" value ="0"/>
	<input type="hidden" name="hidTenpoCdFlg" id="hidTenpoCdFlg"  value ="false"/>

    <input type="hidden" name="hidSelectedGyotaiCd" id="hidSelectedGyotaiCd" />
    <input type="hidden" name="hidKitenDay"  id="hidKitenDay"   value="<%= apstrKitenDay %>" />

    </div>
</div>

<%

End Sub

%>

