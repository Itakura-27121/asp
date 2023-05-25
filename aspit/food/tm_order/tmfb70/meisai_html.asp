<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'*              : Rev 14.9.29  追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xIdx
    Dim xVisible
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px; display:none;">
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
	<!--配送部門名 -->
    <%If apstrWkComType <> CON_TENPO Then
        '※店舗（配送部門）ログイン時は、非表示%>
	    <tr>
		    <td class="cell_header2 nowrap">
			    配送部門名
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idHaisoBumonSelector" name="selHaisoBumon" class="sel_MeisaiTenpo">
			    </select>
			    <input type="hidden" id="idHaisoBumonSelector_InitValue"       value="<% = 0 %>">
			    <input type="hidden" id="idHaisoBumonSelector_FlagNoSelect"    value="0">
			    <input type="hidden" id="idHaisoBumonSelector_ValueType"       value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idHaisoBumonSelector_ThisTenpoKubun"  value="<% = G_CON_TENPO_KBN_HAISOU %>">
		    </td>
	    </tr>
    <%End If %>
	<!--店舗 -->
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" style="width:99%;" size="4" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" id="idTenpoSelector_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
		</td>
	</tr>
	<!--配送パターン -->
	<tr>
		<td class="cell_header2">
			配送パターン
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHaisoSelector" name="selHaiso" class="sel_MeisaiTenpo">
                <option value="0" >基本配送</option>
                <%If apintHaiso_PatternCnt > 0 Then %>
                    <%For xIdx = 0 to UBound(aparrHaiso_Pattern, 2) %>
                        <option value="<%= aparrHaiso_Pattern(1, xIdx) %>" ><%= aparrHaiso_Pattern(2, xIdx) %></option>
                    <%Next %>
                <%End If %>
			</select>
		</td>
	</tr>
	<!--配送設定 -->
	<tr>
		<td class="cell_header2">
			配送設定
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_ON %>"   value="<%=P_CON_HAISO_SETTEI_ON%>"  checked><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_ON%>"  >設定</label>
			<input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_OFF %>"  value="<%=P_CON_HAISO_SETTEI_OFF%>"        ><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_OFF%>"  >未設定</label>
			<input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_ALL %>"  value="<%=P_CON_HAISO_SETTEI_ALL%>"        ><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_ALL%>"  >全て</label>
		</td>
	</tr>
	<!--検索条件 -->
	<tr>
		<td class="cell_header2">
			検索条件
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_HAISO %>"   value="<%=P_CON_KENSAKU_HAISO%>" checked><label for="rdoKensaku_<%=P_CON_KENSAKU_HAISO%>"  >配送</label>
			<input type="radio" name="rdoKensaku" id="rdoKensaku_<%=P_CON_KENSAKU_SHIME %>"   value="<%=P_CON_KENSAKU_SHIME%>"        ><label for="rdoKensaku_<%=P_CON_KENSAKU_SHIME%>"  >締時間</label>
		</td>
	</tr>
	<!--表示条件 -->
	<tr>
		<td class="cell_header2" rowspan="2">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HyojiJyoken_H')">表示条件</span>
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ONLY%>" value="<%=P_CON_KOBETU_ONLY%>"         ><label for="rdoKobetu_<%=P_CON_KOBETU_ONLY%>">個別設定の登録データのみ表示</label>
			<input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ALL%>"  value="<%=P_CON_KOBETU_ALL%>"  checked ><label for="rdoKobetu_<%=P_CON_KOBETU_ALL%>">全て表示</label><br>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_ON%>"   value="<%=P_CON_JYOUI_ON%>"          ><label for="rdoJyoui_<%=P_CON_JYOUI_ON%>">上位の設定情報を表示する（上位設定に準拠する場合）</label>
			<input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_OFF%>"  value="<%=P_CON_JYOUI_OFF%>"  checked ><label for="rdoJyoui_<%=P_CON_JYOUI_OFF%>">上位の設定情報を表示しない</label><br>
		</td>
	</tr>
    <!--表示情報 -->
    <tr>
	    <td class="cell_header2">
		    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_DisplayInfo')">表示情報</span>
	    </td>
	    <td class="cell_field">
            <input type="radio" name="rdoDisplayInfo" id="rdoDisplayInfo_<%=P_CON_TUJYO_HAISO %>" value="<%=P_CON_TUJYO_HAISO %>" checked="checked" /><label for="rdoDisplayInfo_<%=P_CON_TUJYO_HAISO%>"  >通常発注</label>
            <input type="radio" name="rdoDisplayInfo" id="rdoDisplayInfo_<%=P_CON_TUIKA_HAISO %>" value="<%=P_CON_TUIKA_HAISO %>"                   /><label for="rdoDisplayInfo_<%=P_CON_TUIKA_HAISO%>"  >即受け追加発注</label>
	    </td>
    </tr>
	</table>
	
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"         name="Select_Common_LogonKigyoCd"	   value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">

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
	        <img src="../tmfb70/images/System.jpg" alt="配送システム説明" name="imgSystem" class="img_right" width="440" height="180" > 
		</div>
	<div id="idHaisoSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
    <div id="idHaisoSetteiLayerMeisai_Message" style="margin-top: 10px;">
	</div>
	<div id="idHaisoSetteiLayerConfirm"></div>
</div>

<div id="idShimejikanSetteiLayer" class="PopupWrapper" style="width: 1000px;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div class="divTitleBox3"><span id="idShimejikanLayerTitle">締時間設定</span>
	        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	        <img src="../tmfb70/images/System.jpg" alt="配送システム説明" name="imgSystem" class="img_right" width="440" height="180" > 
		</div>
	<div id="idShimejikanSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
    <div id="idShimejikanSetteiLayerMeisai_Message" style="margin-top: 10px;">
	</div>
    <div id="idShimejikanSetteiLayerConfirm"></div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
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
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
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
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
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
