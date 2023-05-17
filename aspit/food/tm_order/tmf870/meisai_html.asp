<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xIdx

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:850px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="*">
	</colgroup>
	<!--表示件数 -->
	<tr>
	    <td class="cell_header2">
		    表示件数
	    </td>
	    <td class="cell_field">
		    <select id="idSelKensu" name="selKensu" class="selNum3">
		    <%
		    For xIdx = 5 To 25 Step 5 
		    %>
			    <option value="<%= xIdx %>"><%= xIdx %></option>
		    <%
		    Next
		    %>
			    <option value="50"	>50</option>
			    <option value="100"	>100</option>
		    </select>&nbsp;件
	    </td>
	</tr>
	<!--営業所名 -->
	<tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki" nowrap>
			営業所名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" />
			<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idEigyoshoSelector" name="selEigyosho" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idEigyoshoSelector_InitValue"     value="<% = 0 %>" />
			<input type="hidden" id="idEigyoshoSelector_FlagNoSelect"  value="1" />
		</td>
	</tr>
	<!--企業名 -->
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" nowrap>
			企業名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" />
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>" />
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1" />
		</td>
	</tr>
	<!--店舗 -->
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener_Shiiresaki" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" />
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" size="4" multiple style="width:99%;">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>" />
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1" />
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO %>" />
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector" />
		</td>
	</tr>
	<!--配送パターン -->
	<tr>
		<td class="cell_header2">
			配送パターン
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHaisoSelector" name="selHaiso" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idHaisoSelector_InitValue"     value="<% = 0 %>" />
			<input type="hidden" id="idHaisoSelector_ValueType"     value="<% = G_CON_S_HAISOPATTERN_SELECT_VALUE_TYPE_CODE %>" />
			<input type="hidden" id="idHaisoSelector_IdKigyoSelect" value="idKigyoSelector" />
		</td>
	</tr>
	<!--表示条件 -->
	<tr>
		<td class="cell_header2" rowspan="3">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HyojiJyoken')">表示条件</span>
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ONLY%>" value="<%=P_CON_KOBETU_ONLY%>"                  /><label for="rdoKobetu_<%=P_CON_KOBETU_ONLY%>">個別設定の登録データのみ表示</label>
			<input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ALL%>"  value="<%=P_CON_KOBETU_ALL%>" checked="checked" /><label for="rdoKobetu_<%=P_CON_KOBETU_ALL%>">全て表示</label><br>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_ON%>"   value="<%=P_CON_JYOUI_ON%>"                    /><label for="rdoJyoui_<%=P_CON_JYOUI_ON%>">上位の設定情報を表示する（上位設定に準拠する場合）</label>
			<input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_OFF%>"  value="<%=P_CON_JYOUI_OFF%>" checked="checked" /><label for="rdoJyoui_<%=P_CON_JYOUI_OFF%>">上位の設定情報を表示しない</label><br>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<input type="radio" name="rdoTorihiki" id="rdoTorihiki_<%=P_CON_TORIHIKI_ONLY%>"   value="<%=P_CON_TORIHIKI_ONLY%>"                  /><label for="rdoTorihiki_<%=P_CON_TORIHIKI_ONLY%>"  >取引のある店舗データのみ表示</label>
			<input type="radio" name="rdoTorihiki" id="rdoTorihiki_<%=P_CON_TORIHIKI_ALL%>"    value="<%=P_CON_TORIHIKI_ALL%>" checked="checked" /><label for="rdoTorihiki_<%=P_CON_TORIHIKI_ALL%>"  >全て表示</label>
		</td>
	</tr>
	<!--検索条件 -->
	<tr>
		<td class="cell_header2">
			検索条件
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_HAISO %>"   value="<%=P_CON_KENSAKU_HAISO%>" checked="checked" /><label for="rdoKensaku_<%=P_CON_KENSAKU_HAISO%>"  >配送</label>
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_SHIME %>"   value="<%=P_CON_KENSAKU_SHIME%>"                   /><label for="rdoKensaku_<%=P_CON_KENSAKU_SHIME%>"  >締時間</label>
		</td>
	</tr>
    <%If apintUseTuikaHaisoKbn = 1 Then %>
	    <!--表示情報([M_取引設定].[追加配送区分]=1のデータがある仕入先のみ表示) -->
	    <tr>
		    <td class="cell_header2">
			    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_DisplayInfo')">表示情報</span>
		    </td>
		    <td class="cell_field">
                <input type="radio" name="rdoDisplayInfo" id="rdoDisplayInfo_<%=P_CON_TUJYO_HAISO %>" value="<%=P_CON_TUJYO_HAISO %>" checked="checked" /><label for="rdoDisplayInfo_<%=P_CON_TUJYO_HAISO%>"  >通常受注</label>
                <input type="radio" name="rdoDisplayInfo" id="rdoDisplayInfo_<%=P_CON_TUIKA_HAISO %>" value="<%=P_CON_TUIKA_HAISO %>"                   /><label for="rdoDisplayInfo_<%=P_CON_TUIKA_HAISO%>"  >即受け追加受注</label>
		    </td>
	    </tr>
    <%End If %>
	</table>
	
	<table style="width:100%; margin-top:5px;">
	<colgroup>
		<col width="80%" />
		<col width="*" />
	</colgroup>
		<tr>
		    <td class="Attention">
		        ※以下の条件にて検索した場合、締時間の個別設定が表示されません。<br />
		        &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;【表示条件】上位の設定情報を表示しない&nbsp;&nbsp;【検索条件】配送<br />
		        &nbsp;&nbsp;&nbsp;締時間の設定を確認される場合は、お手数ですが、検索条件を「締時間」に変更して検索実行してください。
		    </td>
			<td style="vertical-align:top;">
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                  name="Select_Common_Mode"               value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"     name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"           name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"            name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"              name="Select_Common_KitenDay"           value="<%= apstrSysDate %>" />
	<input type="hidden" id="idSelect_Common_MstReferType"          name="Common_MstReferType"				value="<%= apintMstReferType %>" />
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>" />

</form>
</div>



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
<div id="divMeisai" style="height:auto; width:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idHaisoSetteiLayer" class="PopupWrapper" style="width: 1000px;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div class="divTitleBox3"><span id="idHaisoLayerTitle">配送設定</span>
	        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	        <img src="../tmf870/images/System.jpg" alt="配送システム説明" name="imgSystem" class="img_right" width="440" height="180" > 
		</div>
	<div id="idHaisoSetteiLayerMeisai" style="margin-top: 10px;"></div>
    <div id="idHaisoSetteiLayerMeisai_Message" style="margin-top: 10px;"></div>
	<div id="idHaisoSetteiLayerConfirm" class="nodisp"></div>
</div>

<div id="idShimejikanSetteiLayer" class="PopupWrapper" style="width: 1000px;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div class="divTitleBox3"><span id="idShimejikanLayerTitle">締時間設定</span>
	        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	        <img src="../tmf870/images/System.jpg" alt="配送システム説明" name="imgSystem" class="img_right" width="440" height="180" > 
		</div>
	<div id="idShimejikanSetteiLayerMeisai" style="margin-top: 10px;"></div>
    <div id="idShimejikanSetteiLayerMeisai_Message" style="margin-top: 10px;"></div>
    <div id="idShimejikanSetteiLayerConfirm" class="nodisp"></div>
</div>
<%
'営業所検索レイヤー用
Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(False)
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
