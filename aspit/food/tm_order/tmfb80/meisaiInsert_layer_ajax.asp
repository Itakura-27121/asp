<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_html.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisaiInsert_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax.asp
'*  機能概要    : 新規登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  更新履歴    : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	'■変数宣言
	Dim apRequestDataMap
	
	Dim xstrSelectCalYear
	Dim xstrSelectCalMonth
    Dim xstrSelectCalDay
    
    Dim xstrSelectHaisoBumonIdx
    Dim xstrSelectChikuCD
    Dim xstrSelectTenpoIdx
    Dim xstrSelectHaisoPatternCD
    
    Dim xstrJoinHaisoPatternCD
    Dim xstrJoinHaisoPatternNm
	
	Dim xArrHaisoCD
	Dim xArrHaisoNM
	
	Dim xKitenDay
	
	Dim apintDefault_ErrCd			'エラーコード
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap    = New RequestDataMap
	apstrLogName		    = apRequestDataMap.GetStr("strLogName")
	xKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	xLoginHaisoBumonIdx     = apRequestDataMap.GetStr("idHaisoBumonSelector")
	If apRequestDataMap.GetStr("hidSelectCalYear") = "" Then
	    '新規登録ボタン遷移
	    xstrSelectCalYear       = cfYear(cfSetDatetime())
	    xstrSelectCalMonth      = cfMonth(cfSetDatetime())
	    xstrSelectCalDay        = cfDay(cfSetDatetime())
        xstrSelectHaisoBumonIdx = "0"
        xstrSelectChikuCD       = "0"
        xstrSelectTenpoIdx      = "0"
        xstrSelectHaisoPatternCD = "0"
    Else
        'カレンダ日付クリック遷移
	    xstrSelectCalYear       = apRequestDataMap.GetStr("hidSelectCalYear")
	    xstrSelectCalMonth      = afGetKeta(apRequestDataMap.GetStr("hidSelectCalMonth"), 2)
	    xstrSelectCalDay        = afGetKeta(apRequestDataMap.GetStr("hidSelectCalDay"), 2)
        xstrSelectHaisoBumonIdx = apRequestDataMap.GetStr("hidHaisoBumonIdx")
        xstrSelectChikuCD       = apRequestDataMap.GetStr("hidChikuCD")
        xstrSelectTenpoIdx      = apRequestDataMap.GetStr("hidTenpoIdx")
        xstrSelectHaisoPatternCD = apRequestDataMap.GetStr("hidHaisoPatternCD")
	End If

    xArrHaisoCD                 = Split(apRequestDataMap.GetStr("idHaisoCdJoin"), ",")
    xArrHaisoNM                 = Split(apRequestDataMap.GetStr("idHaisoNmJoin"), ",")
	
	apintDefault_ErrCd	    = 0
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case 0
		Call asCreateHtml_MeisaiInsert_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asCreateHtml_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiInsert_Layer()
'*  機能概要    : 新規登録レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  更新履歴    : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xIdx
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<form id="frmInsertKensaku" name="frmInsertKensaku">
<div id="divInsertKensaku" style="width:80%;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="30%">
		<col width="15%">
		<col width="40%">
	</colgroup>
	<tr>
		<td class="cell_header_tm cell_center" colspan="4">
			設定範囲指定
		</td>
	</tr>
	<tr>
		<td class="cell_header_tm2">
			設定
		</td>
		<td class="cell_field_tm" nowrap>
			<label for="rdoSettei_<%=P_CON_SETTEI_HAISO%>">
				<input type="radio" name="rdoSettei" id="rdoSettei_<%=P_CON_SETTEI_HAISO%>" value="<%=P_CON_SETTEI_HAISO%>"
				 checked/>配送
			</label>
			<label for="rdoSettei_<%=P_CON_SETTEI_SHIME%>">
				<input type="radio" name="rdoSettei" id="rdoSettei_<%=P_CON_SETTEI_SHIME%>" value="<%=P_CON_SETTEI_SHIME%>"
				 />締時間
			</label>
		</td>
		<td class="cell_header_tm2">
			<span id="idDispNohinbi">納品日</span>
		</td>
		<td class="cell_field_tm" nowrap>
			<select id="dateTaishoKikanIns_Y" aspitdate="true" class="selNum5 selheight_22">
				<% Call csMakeNumberList(P_CON_SYS_YEAR, P_CON_MAX_YEAR, 4, xstrSelectCalYear, NULL) %>
			</select>年
			<select id="dateTaishoKikanIns_M" aspitdate="true" class="selNum3 selheight_22">
				<% Call csMakeNumberList(1, 12, 2, xstrSelectCalMonth, NULL) %>
			</select>月
			<select id="dateTaishoKikanIns_D" aspitdate="true" class="selNum3 selheight_22">
				<% Call csMakeNumberList(1, 31, 2, xstrSelectCalDay, NULL) %>
			</select>日
			<span id="dateTaishoKikanIns_W">　</span>
			<img name="imgTaishoKikan_CalenderIns" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
    <tr>
    	<!--配送部門名 -->
        <td class="cell_header_tm2 nowrap">
	        配送部門名
        </td>
        <%If apstrWkComType <> CON_TENPO Then
            '※本部ログイン時はセレクトボックス%>
	        <td class="cell_field_tm" style="padding: 3px;">
		        <select id="idHaisoBumonSelectorLayer" name="selHaisoBumon" class="sel_MeisaiTenpo">
		        </select>
		        <input type="hidden" aspitignore="true" id="idHaisoBumonSelectorLayer_InitValue"       value="<% = xstrSelectHaisoBumonIdx %>">
		        <input type="hidden" aspitignore="true" id="idHaisoBumonSelectorLayer_FlagNoSelect"    value="0">
		        <input type="hidden" aspitignore="true" id="idHaisoBumonSelectorLayer_ValueType"       value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		        <input type="hidden" aspitignore="true" id="idHaisoBumonSelectorLayer_ThisTenpoKubun"  value="<% = G_CON_TENPO_KBN_HAISOU %>">
	        </td>
        <%Else
            '※店舗（配送部門）ログイン時は、ラベル表示%>
	        <td class="cell_field_tm" style="padding: 3px;">
	            <%=Trim(Session("wk_BrcName")) %>
	        </td>
        <%End If %>
	    <!--配送パターン名 -->
		<td class="cell_header_tm2">
			配送パターン
		</td>
		<td class="cell_field_tm" style="padding: 3px;">
			<select id="idHaisoSelectorLayer" name="selHaiso" class="sel_MeisaiTenpo" style="width:100%;">
                <%For xIdx = 1 to UBound(xArrHaisoCD) %>
                    <%If CStr(xArrHaisoCD(xIdx)) = xstrSelectHaisoPatternCD Then %>
                        <option value="<%= xArrHaisoCD(xIdx) %>" selected><%= xArrHaisoNM(xIdx) %></option>
                    <%Else %>
                        <option value="<%= xArrHaisoCD(xIdx) %>" ><%= xArrHaisoNM(xIdx) %></option>
                    <%End If %>
                <%Next %>
			</select>
			<input type="hidden" id="idHaisoPatternNameLayer" value="" />
		</td>
    </tr>
	<tr>
	    <!--地区名 -->
		<td class="cell_header_tm2">
			地区名
		</td>
		<td class="cell_field_tm" style="padding: 3px;">
		    <select id="idChikuSelectorLayer" name="selChiku" style="width:250px;" size="4" multiple>
		    </select>
		    <input type="hidden" aspitignore="true" id="idChikuSelectorLayer_InitValue"       value="<%=xstrSelectChikuCD %>">
		    <input type="hidden" aspitignore="true" id="idChikuSelectorLayer_FlagNoSelect"    value="1">
		    <input type="hidden" aspitignore="true" id="idChikuSelectorLayer_ValueType"       value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idChikuNameLayer" value="" />
	    </td>
	    <!--店舗名 -->
		<td class="cell_header_search TenpoSearchAreaOpenerSecond">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelectorLayer" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field_tm" style="padding: 3px;" colspan="3">
			<select id="idTenpoSelectorLayer" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" aspitignore="true" id="idTenpoSelectorLayer_InitValue"     value="<% = xstrSelectTenpoIdx %>">
			<input type="hidden" aspitignore="true" id="idTenpoSelectorLayer_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="idTenpoSelectorLayer_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" aspitignore="true" id="idTenpoSelectorLaye_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
			<input type="hidden" id="idTenpoNameLayer" value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header_tm2">
			表示区分
		</td>
		<td class="cell_field_tm" colspan="3" nowrap>
			<label for="rdoHyojiKbn_<%=P_CON_HYOJI_ALL%>">
				<input type="radio" name="rdoHyojiKbn" id="rdoHyojiKbn_<%=P_CON_HYOJI_ALL %>" value="<%=P_CON_HYOJI_ALL%>"
				 checked/>全て
			</label>
			<label for="rdoHyojiKbn_<%=P_CON_HYOJI_NOTENPO%>">
				<input type="radio" name="rdoHyojiKbn" id="rdoHyojiKbn_<%=P_CON_HYOJI_NOTENPO %>" value="<%=P_CON_HYOJI_NOTENPO%>"
				 />店舗非表示
			</label>
		</td>
	</tr>
	</table>
	
	<br />
    <img class="img_button" name="imgKensaku" style="margin-right:0px;" alt="検索" title="検索" align="right" src="<%=G_CON_IMG_BTN_SUB_SEARCH%>">
    <img class="img_button" name="nameImgClear" style="margin-right:20px;" alt="クリア" title="クリア" align="right" src="<%=G_CON_IMG_BTN_SUB_CLEAR%>">
    
	<input type="hidden" aspitignore="true" id="hidInputMeisaiModify"   value="false" />
	<input type="hidden" aspitignore="true" id="hidInputMeisaiModify2"   value="false" />
	<input type="hidden" id="hidKitenDay" value="<%=xKitenDay %>" />
</div>
</form>

<form id="frmInsertMeisai" name="frmInsertMeisai">
<div id="divInsertMeisai" style="display:none;">
</div>
<div id="divInsertMeisai_Message" style="display:none;">
</div>
</form>


<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_MeisaiInsert_Layer()

End Sub

'************************************************************************
'*  関数名      : afGetKeta
'*  機能概要    : 桁数分を0埋めする (例)afGetKeta(2,3)→002
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetKeta(Byval value, ByVal length)

    afGetKeta = Replace(Space(length - Len(value)) & value, Space(1), 0)

End Function

%>
