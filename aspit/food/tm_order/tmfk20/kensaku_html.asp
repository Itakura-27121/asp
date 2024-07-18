<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 24.5.24  V2A9-984 店舗価格マスタの機能追加（s-1291） 新規作成 by 川上
'************************************************************************
    Dim xIdx

    '--リクエストの値により、初期値設定

    'タブ（検索基準）
    aplngInitKensakuKijunKubun = aplngRequest_KensakuKijunKubun

    '企業（仕入先時のみ設定、本部は「ログイン企業CD」を使用する）
    If apstrWkComType = CON_SIIRE Then
        If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
            aplngInitKigyoCd_Shokuzai = aplngRequest_KigyoCd
            aplngInitKigyoCd_Gyotai = 0
            aplngInitKigyoCd_Tenpo = 0
        ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_GYOTAI_BASE Then
            aplngInitKigyoCd_Shokuzai = 0
            aplngInitKigyoCd_Gyotai = aplngRequest_KigyoCd
            aplngInitKigyoCd_Tenpo = 0
        ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_TENPO_BASE Then
            aplngInitKigyoCd_Shokuzai = 0
            aplngInitKigyoCd_Gyotai = 0
            aplngInitKigyoCd_Tenpo = aplngRequest_KigyoCd
        End If
    End If

    '食材（検索基準区分「1（食材）」のみ使用）
    apstrInitKigyoShokuzaiCd_Shokuzai = ""
    apstrInitKigyoShokuzaiCd_Gyotai   = ""
    apstrInitKigyoShokuzaiCd_Tenpo    = ""
    If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
        apstrInitKigyoShokuzaiCd_Shokuzai = apstrRequest_KigyoShokuzaiCd
    End If

    '業態（検索基準区分「2（業態）」のみ使用）
    aplngInitGyotaiCd_Shokuzai = 0
    aplngInitGyotaiCd_Gyotai   = 0
    aplngInitGyotaiCd_Tenpo    = 0
    If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_GYOTAI_BASE Then
        aplngInitGyotaiCd_Gyotai   = aplngRequest_GyotaiCd
    End If

    '店舗（検索基準区分により分岐）
    aplngInitTenpoCd_Shokuzai = 0
    aplngInitTenpoCd_Gyotai   = 0
    aplngInitTenpoCd_Tenpo    = 0
    If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
        aplngInitTenpoCd_Shokuzai = aplngRequest_SearchTenpoSiiresakiCd
    ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_TENPO_BASE Then
        aplngInitTenpoCd_Tenpo    = aplngRequest_TenpoCd
    End If

    '仕入先
    aplngInitShiirsakiCd_Shokuzai = 0
    aplngInitShiirsakiCd_Gyotai   = 0
    aplngInitShiirsakiCd_Tenpo    = 0
    If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_GYOTAI_BASE Then
        aplngInitShiirsakiCd_Gyotai   = aplngRequest_SearchTenpoSiiresakiCd
    ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_TENPO_BASE Then
        aplngInitShiirsakiCd_Tenpo    = aplngRequest_SearchTenpoSiiresakiCd
    End If

    '表示順（Cookie値使用あり）
    For xIdx = 0 To 10
        aplngInitOrderByChecked_Shokuzai(xIdx) = ""
        aplngInitOrderByChecked_Gyotai(xIdx) = ""
        aplngInitOrderByChecked_Tenpo(xIdx) = ""
    Next
    aplngInitOrderByChecked_Shokuzai(csLoadCookieInt("intSortOrder",       P_CON_SORT_TENPO_CD))    = "checked"
    aplngInitOrderByChecked_Gyotai  (csLoadCookieInt("intSortOrderGyotai", P_CON_SORT_SHOKUZAI_CD)) = "checked"
    aplngInitOrderByChecked_Tenpo   (csLoadCookieInt("intSortOrderTenpo",  P_CON_SORT_SHOKUZAI_CD)) = "checked"
    If (aplngRequest_OrderByKubun >= 0) Then
        If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_SHOKUZAI_BASE Then
            aplngInitOrderByChecked_Shokuzai(csLoadCookieInt("intSortOrder",       P_CON_SORT_TENPO_CD))    = ""
            aplngInitOrderByChecked_Shokuzai(aplngRequest_OrderByKubun)             = "checked"
        ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_GYOTAI_BASE Then
            aplngInitOrderByChecked_Gyotai  (csLoadCookieInt("intSortOrderGyotai", P_CON_SORT_SHOKUZAI_CD)) = ""
            aplngInitOrderByChecked_Gyotai  (aplngRequest_OrderByKubun)             = "checked"
        ElseIf cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_TENPO_BASE Then
            aplngInitOrderByChecked_Tenpo   (csLoadCookieInt("intSortOrderTenpo",  P_CON_SORT_SHOKUZAI_CD)) = ""
            aplngInitOrderByChecked_Tenpo   (aplngRequest_OrderByKubun)             = "checked"
        End If
    End If

    Dim xstrTabWidth
    Dim xblnGyotaiUse
    Dim xstrMinusPositionTenpoTab
    If (cLng(aplngSiyoShokuzaiKubunValue) = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And cLng(aplngGyotaiEndSiyoKubunValue) = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE) Then
        xstrTabWidth = "400px"
        xblnGyotaiUse = False
        xstrMinusPositionTenpoTab = "-10px"
        If cLng(aplngInitKensakuKijunKubun) = P_CON_DISPLAY_GYOTAI_BASE Then
           aplngInitKensakuKijunKubun =  P_CON_DISPLAY_SHOKUZAI_BASE 
        End If
    Else
        xstrTabWidth = "600px"
        xblnGyotaiUse = True
        xstrMinusPositionTenpoTab = "-20px"
    End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:960px">
    <table width="<% cwStr(xstrTabWidth) %>" style="border-bottom:hidden">
    <tr>
        <td class="cell_tab <% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE, "cell_tab_on", "cell_tab_off")) %> cell_center" id="idTabShokuzai" onclick="afChangeTab('Shokuzai') " style="position:relative;z-index:4">
            <img src=<% cwStr(P_CON_IMG_TAB_SHOKUZAI_USED) %>  style="vertical-align: bottom;" id="imgTabShokuzai">
        </td>

        <% If xblnGyotaiUse Then %>
        <td class="cell_tab <% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE, "cell_tab_on", "cell_tab_off")) %> cell_center" id="idTabGyotai" onclick="afChangeTab('Gyotai')" style="position:relative;left:-10px;z-index:2">
            <img src=<% cwStr(P_CON_IMG_TAB_GYOTAI_NOUSE) %>  style="vertical-align: bottom;" id="imgTabGyotai">
        </td>
        <% End If %>

        <td class="cell_tab <% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE, "cell_tab_on", "cell_tab_off")) %> cell_center" id="idTabTenpo" onclick="afChangeTab('Tenpo')" style="position:relative;left:<% cwStr(xstrMinusPositionTenpoTab) %>;z-index:1">
            <img src=<% cwStr(P_CON_IMG_TAB_TENPO_NOUSE) %>  style="vertical-align: bottom;" id="imgTabTenpo">
        </td>
        
    </tr>
    </table>
    <% '食材タブ' %>
    <div class="divTabMeisai" id="divTabShokuzai" style="display:<% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE, "block", "none")) %>">
        <%
        Call asCreateHtml_ShokuzaiBaseTab()
        %>
    </div>
    <% '業態タブ' %>
    <% If xblnGyotaiUse Then %>
    <div class="divTabMeisai" id="divTabGyotai" style="display:<% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE, "block", "none")) %>">
        <%
        Call asCreateHtml_GyotaiBaseTab()
        %>
    </div>
    <% End If %>
    <% '店舗タブ' %>
    <div class="divTabMeisai" id="divTabTenpo" style="display:<% cwStr(cfIIf(aplngInitKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE, "block", "none")) %>">
        <%
        Call asCreateHtml_TenpoBaseTab()
        %>
    </div>



	<input type="hidden" id="blnEnabledZaiko" value="<% cwStr(cfIIf(apblnEnabledZaiko, 1, 0)) %>">
	<%
	If Not apblnEnabledZaiko Then
	%>
	<input type="hidden" id="blnToriatsukai_Hacchu" value="1">
	<input type="hidden" id="blnToriatsukai_Zaiko" value="0">
	<%
	End If
	If Not apblnEnabledOBKubun Then
	%>
	<input type="hidden" id="intOrderbookKubun" value="<% cwStr(P_CON_ORDERBOOK_KUBUN_ANY) %>">
	<%
	End If
	%>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"              name="Select_Common_Mode"               value="<% cwStr(aplngFcMode) %>">
	<input type="hidden" id="idSelect_Common_MstReferType"      name="Common_MstReferType"              value="<% cwStr(apintMstReferType) %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"      name="Select_Common_LogonKigyoCd"       value="<% cwStr(aplngLogonKigyoCd) %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"       name="Select_Common_LogonUserId"        value="<% cwStr(apstrLogonUserId) %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd" name="Select_Common_LogonShiiresakiCd"  value="<% cwStr(aplngLogonShiiresakiCd) %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   name="Select_Common_LogonEigyoshoCd"    value="<% cwStr(aplngLogonEigyoshoCd) %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"        name="Select_Common_TenpoKubun"         value="<% cwStr(aplngTenpoKbn) %>">
	<input type="hidden" id="idSelect_Common_KitenDay"          name="Select_Common_KitenDay"           value="<% cwStr(apstrKitenDay) %>">
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"				value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />

    <% 'リクエストパラメタの保存領域：必要分のみ' %>
    <input type="hidden" id="hidKensakuKijunKubun"	    value="<% cwStr(aplngRequest_KensakuKijunKubun) %>" />
    <input type="hidden" id="hidPopupMotoId"	        value="<% cwStr(apstrRequest_PopupMotoId) %>" />
    
    <% 'その他初期値' %>
    <input type="hidden" id="hidSearchOptionDisplay"    value="inline" /> <% '表示部分のDisplay状態（基本は表示の「inline」' %>
    <input type="hidden" id="hidSiyoShokuzaiKubun"       value="-1">
    <input type="hidden" id="hidSiyoShokuzaiKubunGyotai"  value="-1">
    <input type="hidden" id="hidSiyoShokuzaiKubunTenpo"   value="-1">
    <input type="hidden" id="hidGyotaiEndSiyoKubun"       value="-1">
    <input type="hidden" id="hidGyotaiEndSiyoKubunGyotai" value="-1">
    <input type="hidden" id="hidGyotaiEndSiyoKubunTenpo"  value="-1">

</div>
</form>

<% '食材終了設定用form %>
<form name="frmOpenTMFK00" action="../tmfk00/default.asp" target="WindowTMFK00" method="post">
    <input type="hidden" name="hidKensakuKijunKubun" />
    <input type="hidden" name="hidKigyoCd" />
    <input type="hidden" name="hidKigyoShokuzaiCd" />
    <input type="hidden" name="hidGyotaiCd" />
    <input type="hidden" name="hidTenpoCd" />
    <input type="hidden" name="hidPopupMotoMotoId" />
    <input type="hidden" name="hidGyotaiOptionCount" />
    <input type="hidden" name="hidSearchExecuteFlg" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<% '企業食材用form %>
<form name="frmOpenTMF430" action="<%= LOAD_MAPPATH_2 %>/food/master/tmf430" target="WindowTMF430" method="post">
    <input type="hidden" name="hidKigyoCd" />
    <input type="hidden" name="hidKigyoShokuzaiCd" />
    <input type="hidden" name="hidShiiresakiCd" />
    <input type="hidden" name="hidGyoshaShokuzaiCd" />
    <input type="hidden" name="hidShokuzaiId" />
    <input type="hidden" name="hidShokuzaiStatus" />
    <input type="hidden" name="hidTankaFlg" />
    <input type="hidden" name="hidReadOnly" />
    <input type="hidden" name="hidPopupMotoId" />
    <input type="hidden" name="hidShoriMode" />
    <input type="hidden" name="hideCommandConfirmSetting" value="1" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<form name="frmOpenTMF310" action="../tmf310/default.asp" target="WindowTMF310" method="post">
   <input type="hidden" name="hidSearchExecuteFlg" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>


<% '業者食材用form %>
<form name="frmOpenTMF210" action="<%= LOAD_MAPPATH_2 %>/food/master/TMF210" target="WindowRegistTMF210" method="post">
    <input type="hidden" name="shokuzaiId" />
    <input type="hidden" name="shoriMode" />
    <input type="hidden" name="hideCommandConfirmSetting" value="1" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<% 'OBマスタform %>
<form name="frmOpenTMFA20" action="../tmfa20/default.asp" target="WindowTMFA20" method="post">
    <input type="hidden" name="hidOB_KigyoCd" />
    <input type="hidden" name="hidOB_KsyokuzaiCd" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<% '企業仕入先マスタform %>
<form name="frmOpenTMF400" action="../tmf400/default.asp" target="WindowTMF400" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<% '店舗仕入先選択form %>
<form name="frmOpenTMF350" action="../tmf350/default.asp" target="WindowTMF350" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<% '店舗価格マスタform %>
<form name="frmOpenTMFG20" action="<%=LOAD_MAPPATH_2%>/food/master/tmfg20" target="WindowTMFG20" method="get">
    <input type="hidden" name="popup" id="popup" value="" />
</form>


<% 'CSVファイルダウンロード用フォーム' %>
<form name="frmCsvDownload" id="frmCsvDownload" action="../tmfk20/csvDownload_ShokuzaiConfig.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName"	                id="hidLogName"	                value="<% cwStr(agstrLogName) %>" />
	<input type="hidden" name="strWorkCreateDate_CSV"       id="strWorkCreateDate_CSV"      value="" />
	<input type="hidden" name="hidKensakuKijunKubun_CSV"    id="hidKensakuKijunKubun_CSV"   value="" />
	<input type="hidden" name="hidEnabledZaiko_CSV"	        id="hidEnabledZaiko_CSV"	    value="" />
	<input type="hidden" name="hidSortOrder_CSV"	        id="hidSortOrder_CSV"	        value="" />
	<input type="hidden" name="hidOutputCondition_CSV"	    id="hidOutputCondition_CSV"	    value="" />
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
Call asCallEachHtmlLayer()

'--------------------------------------------------
' 設定内容詳細レイヤ
'--------------------------------------------------
Call asCreateHtml_DetailInformation()


End Sub
%>

<%
Sub asCreateHtml_ShokuzaiBaseTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShokuzaiBaseTab()
'*  機能概要    : 食材基準検索のタブ
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xIdx

%>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;">
	<tr>
		<td class="cell_header cell_center" colspan="5">
			表示条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="2" >
			表示件数
		</td>
		<td class="cell_field" colspan="3" style="width:auto">
			<select id="lngDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>

	<% If apstrWkComType <> CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search <% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "KigyoShokuzaiSearchAreaOpener_Param", "KigyoShokuzaiSearchAreaOpener_Shiiresaki")) %>" colspan="2">
			食材指定
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			<img src="<% cwStr( G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_Label"  value="strKigyoShokuzaiLabel" />
			<input type="hidden" aspitignore="true" class="Id_Value"  value="strKigyoShokuzaiCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
			<input type="hidden" aspitignore="true" class="ExcludeHanseihinHacchuDisabled" value="1" />
			<input type="hidden" aspitignore="true" class="Id_Siire"  value="strSiiresakiCd" />
			<input type="hidden" aspitignore="true" class="Id_GyoshaShokuzaiName"  value="strGyoshaShokuzaiLabel" />
			<input type="hidden" aspitignore="true" class="Id_GyoshaShokuzai"  value="strGyoshaShokuzaiCd" />

		</td>
		<td class="cell_field" colspan="3">
			<span id="strKigyoShokuzaiLabel"><% cwStr(apstrShokuzaiName) %></span>
            <span id="strGyoshaShokuzaiLabel"></span>
			<input type="hidden" id="strKigyoShokuzaiCd" value="<% cwStr(apstrInitKigyoShokuzaiCd_Shokuzai) %>" />
            <% '隠し項目：企業食材が無いとき使用' %>
			<input type="hidden" id="strSiiresakiCd"        value="" />
			<input type="hidden" id="strGyoshaShokuzaiCd"   value="" />
		</td>
	</tr>
	<% End If %>

    <% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" colspan="2">
			企業指定
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngKigyoCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngKigyoCd" class="sel_100per" size="1">
			</select>
			<input type="hidden" aspitignore="true" id="lngKigyoCd_FlagNoSelect"  value="0">
			<input type="hidden" aspitignore="true" id="lngKigyoCd_InitValue"  value="<% cwStr(aplngInitKigyoCd_Shokuzai) %>">

		</td>
	</tr>
	<% End If %>

	<tr>
		<td class="cell_header_search <% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "TenpoSearchAreaOpener", "TenpoSearchAreaOpener_Shiiresaki")) %>" colspan="2">
		    店舗名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngTenpoCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCd" />
            <% End If %>
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngTenpoCd" class="sel_100per" size="5" multiple="multiple">
			</select>
			<input type="hidden" aspitignore="true" id="lngTenpoCd_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngTenpoCd_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
			<input type="hidden" aspitignore="true" id="lngTenpoCd_InitValue"  value="<% cwStr(aplngInitTenpoCd_Shokuzai) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" id="lngTenpoCd_IdKigyoSelect" value="lngKigyoCd" />
            <% End If %>		</td>
	</tr>

	<% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search <% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "KigyoShokuzaiSearchAreaOpener_Param", "KigyoShokuzaiSearchAreaOpener_Shiiresaki")) %>" colspan="2">
			食材指定
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_Label"  value="strKigyoShokuzaiLabel" />
			<input type="hidden" aspitignore="true" class="Id_Value"  value="strKigyoShokuzaiCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
			<input type="hidden" aspitignore="true" class="Id_Kigyo"  value="lngKigyoCd" />
			<input type="hidden" aspitignore="true" class="Id_Siire"  value="strSiiresakiCd" />
			<input type="hidden" aspitignore="true" class="Id_GyoshaShokuzaiName"  value="strGyoshaShokuzaiLabel" />
			<input type="hidden" aspitignore="true" class="Id_GyoshaShokuzai"  value="strGyoshaShokuzaiCd" />
		</td>
		<td class="cell_field" colspan="3">
			<span id="strKigyoShokuzaiLabel"><% cwStr(apstrShokuzaiName) %></span>
			<span id="strGyoshaShokuzaiLabel"></span>
			<input type="hidden" id="strKigyoShokuzaiCd" value="<% cwStr(apstrInitKigyoShokuzaiCd_Shokuzai) %>" />
            <% '隠し項目：企業食材が無いとき使用' %>
			<input type="hidden" id="strSiiresakiCd"        value="" />
			<input type="hidden" id="strGyoshaShokuzaiCd"   value="" />
		</td>
	</tr>
	<% End If %>

	<tr>
		<td class="cell_header2" colspan="2">
			表示順
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
            <% If  apstrWkComType = CON_SIIRE Then %>
			<label for="intSortOrder_<% cwStr(P_CON_SORT_EIGYOSHO_TENPO_CD) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_EIGYOSHO_TENPO_CD) %>"
				 value="<% cwStr(P_CON_SORT_EIGYOSHO_TENPO_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_EIGYOSHO_TENPO_CD)) %>
				 />営業所CD、店舗CD順
			</label>
            &nbsp;
            <% End If %>
			<label for="intSortOrder_<% cwStr(P_CON_SORT_GYOTAI_TENPO_CD) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_GYOTAI_TENPO_CD) %>"
				 value="<% cwStr(P_CON_SORT_GYOTAI_TENPO_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_GYOTAI_TENPO_CD)) %>
				 />業態CD、店舗CD順
			</label>
            &nbsp;
			<label for="intSortOrder_<% cwStr(P_CON_SORT_CHIKU_TENPO_CD) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_CHIKU_TENPO_CD) %>"
				 value="<% cwStr(P_CON_SORT_CHIKU_TENPO_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_CHIKU_TENPO_CD)) %>
				 />地区CD、店舗CD順
			</label>
            &nbsp;
			<label for="intSortOrder_<% cwStr(P_CON_SORT_TENPO_CD) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_TENPO_CD) %>"
				 value="<% cwStr(P_CON_SORT_TENPO_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_TENPO_CD)) %>
				 />店舗CD順
			</label>
            &nbsp;
            <% If  apstrWkComType = CON_HONBU Then %>
			<label for="intSortOrder_<% cwStr(P_CON_SORT_TENPO_NAME) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_TENPO_NAME) %>"
				 value="<% cwStr(P_CON_SORT_TENPO_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_TENPO_NAME)) %>
				 />店舗名順
			</label>
            &nbsp;
			<label for="intSortOrder_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>">
				<input type="radio" name="intSortOrder"
				 id="intSortOrder_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 value="<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Shokuzai(P_CON_SORT_SHIIRESAKI_NAME)) %>
				 />仕入先名順
			</label>
            <% End If %>
		</td>
	</tr>

	<tr>
		<td class="cell_header cell_center" colspan="5">
            <table style="width:100%">
                <tr>
                    <td style="width:33%">
                    </td>
                    <td style="width:auto;color:white;text-align:center">
            			詳細条件
                    </td>
                    <td style="width:33%;text-align:right">
                        <img src="<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_CLOSE) %>" alt="検索オプションを閉じる" id="imgSearchOption" name="imgSearchOption" class="img_button" style="display:inline"/>
                    </td>
                </tr>
            </table>
		</td>
	</tr>
    </table>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;display:block" id="tblSearchOption">
	<tr>
		<td class="cell_header cell_center" colspan="5">
            店舗絞込条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="2">
			基準日
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
			<select id="dateKijunDate_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKijunDay), NULL) %>
			</select>年
			<select id="dateKijunDate_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKijunDay), NULL) %>
			</select>月
			<select id="dateKijunDate_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKijunDay), NULL) %>
			</select>日
			<span id="dateKijunDate_W">　</span>
			<img id="imgKijunDate_Calender" name="imgKijunDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgKijunDate_Calender_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
		</td>
	</tr>	

	<% If apstrWkComType = CON_SIIRE Then %>
    <% '営業所' %>
    <tr>
		<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki" colspan="2">
			営業所
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngEigyoshoCd" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngEigyoshoCd" name="selEigyosho" class="sel_100per">
			</select>
			<input type="hidden" id="lngEigyoshoCd_InitValue"    value="0">
			<input type="hidden" id="lngEigyoshoCd_FlagNoSelect" value="1">
			<input type="hidden" id="lngEigyoshoCd_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>">
		</td>
    </tr>
	<% End If %>

	<tr>
		<td class="cell_header_search GyotaiSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="2">
			業態名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngGyotaiCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCd" />
            <% End If %>
		</td>
		<td class="cell_field" style="padding: 3px;" style="width:250px">
			<select id="lngGyotaiCd" name="lngGyotaiCd" class="sel_100per" size="5" multiple>
			</select>
            <input type="hidden" aspitignore="true" id="lngGyotaiCd_InitValue"     value="<% cwStr(aplngInitGyotaiCd_Shokuzai) %>">
			<input type="hidden" aspitignore="true" id="lngGyotaiCd_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngGyotaiCd_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
			<input type="hidden" aspitignore="true" id="lngGyotaiCd_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE, G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" id="lngGyotaiCd_IdKigyoSelect" value="lngKigyoCd" />
            <% End If %>
		</td>
		<td class="cell_header_search ChikuSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" style="width:150px">
			地区名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngChikuCd" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCd" />
            <% End If %>
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="lngChikuCd" name="lngChikuCd" class="sel_100per" size="5" multiple>
			</select>
            <input type="hidden" aspitignore="true" id="lngChikuCd_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngChikuCd_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngChikuCd_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU) %>">
			<input type="hidden" aspitignore="true" id="lngChikuCd_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, G_CON_CHIKU_SELECT_VALUE_TYPE_CODE, G_CON_S_CHIKU_SELECT_VALUE_TYPE_CODE)) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" id="lngChikuCd_IdKigyoSelect" value="lngKigyoCd" />
            <% End If %>
		</td>
	</tr>

    <% 
    Dim xlngRowSpanSize
    Dim xstrHacchuTitle
    Dim xstrOBTitle
    If apstrWkComType = CON_HONBU Then
        xstrHacchuTitle = "発注・仕入"
        xstrOBTitle     = "OB登録（発注）"
        If apblnEnabledZaiko Then
            xlngRowSpanSize = 2
        Else
            xlngRowSpanSize = 1
        End If
    Else
        xstrHacchuTitle = "発注"
        xstrOBTitle     = "OB登録（発注）"
        If aplngLogonEigyoshoCd <> 0 Then
            xlngRowSpanSize = 2
        Else
            '営業所のないログイン時は、「自営業所と取引のある、、、」のチェックボックス自体非表示のため
            xlngRowSpanSize = 1
        End If
    End If 

    %>

    <tr>
        <td class="cell_header2" rowspan="<% cwStr(xlngRowSpanSize) %>"  style="text-align:center;width:98px" nowrap>
            店舗絞込条件
        </td>
        <td class="cell_header2 cell_header_color_child" style="width:98px">
            <% cwStr(xstrHacchuTitle) %>
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHacchuShiire_0">
				<input type="radio" name="intHacchuShiire"
				 id="intHacchuShiire_0"
				 value="0"
				 checked
				 />全店舗
			</label>
            &nbsp;
            <label for="intHacchuShiire_1">
				<input type="radio" name="intHacchuShiire"
				 id="intHacchuShiire_1"
				 value="1"
				 />利用可能店舗のみ
			</label>
            &nbsp;
            <label for="intHacchuShiire_2">
				<input type="radio" name="intHacchuShiire"
				 id="intHacchuShiire_2"
				 value="2"
				 />利用不可店舗のみ
			</label>
            （
            <input type="checkbox" id="chkNoTrade" />
            <label for="chkNoTrade">取引がない店舗を出力しない</label>
            ）
        </td>
    </tr>
    <% If apblnEnabledZaiko Then %>
    <tr>
        <td class="cell_header2 cell_header_color_child">
            在庫・棚卸
        </td>
        <td class="cell_field" colspan="3">
            <label for="intZaikoTanaoroshi_0">
				<input type="radio" name="intZaikoTanaoroshi"
				 id="intZaikoTanaoroshi_0"
				 value="0"
				 checked
				 />全店舗
			</label>
            &nbsp;
            <label for="intZaikoTanaoroshi_1">
				<input type="radio" name="intZaikoTanaoroshi"
				 id="intZaikoTanaoroshi_1"
				 value="1"
				 />利用可能店舗のみ
			</label>
            &nbsp;
            <label for="intZaikoTanaoroshi_2">
				<input type="radio" name="intZaikoTanaoroshi"
				 id="intZaikoTanaoroshi_2"
				 value="2"
				 />利用不可店舗のみ
			</label>
            
        </td>
    </tr>
    <% End If %>

    <% If apstrWkComType = CON_SIIRE And aplngLogonEigyoshoCd <> 0 Then %>
    <tr>
        <td class="cell_header2 cell_header_color_child" >
            営業所
        </td>
        <td class="cell_field" colspan="3">
            <input type="checkbox" id="chkTradeOnTenpo" checked="checked"/>
            <label for="chkTradeOnTenpo">自営業所と取引のある店舗のみ表示</label>
        </td>
    </tr>
    <% End If %>
        
    <% If apstrWkComType = CON_HONBU Then %>
    <tr>
        <td class="cell_header2" colspan="2">
            FC区分
        </td>
        <td class="cell_field" colspan="3">
            <label for="intFCKubun_<% cwStr(P_CON_FC_KUBUN_ALL) %>">
				<input type="radio" name="intFCKubun"
				 id="intFCKubun_<% cwStr(P_CON_FC_KUBUN_ALL) %>"
				 value="<% cwStr(P_CON_FC_KUBUN_ALL) %>"
				 checked
				 />全店
			</label>
            &nbsp;
            <label for="intFCKubun_<% cwStr(P_CON_FC_KUBUN_DIRECT) %>">
				<input type="radio" name="intFCKubun"
				 id="intFCKubun_<% cwStr(P_CON_FC_KUBUN_DIRECT) %>"
				 value="<% cwStr(P_CON_FC_KUBUN_DIRECT) %>"
				 />直営
			</label>
            &nbsp;
            <label for="intFCKubun_<% cwStr(P_CON_FC_KUBUN_FC) %>">
				<input type="radio" name="intFCKubun"
				 id="intFCKubun_<% cwStr(P_CON_FC_KUBUN_FC) %>"
				 value="<% cwStr(P_CON_FC_KUBUN_FC) %>"
				 />FC
			</label>
        </td>
    </tr>
    <% End If %>

	<tr>
		<td class="cell_header cell_center" colspan="5">
            オーダーブック絞込条件
		</td>
	</tr>
    <tr>
        <td class="cell_header2" colspan="2">
            <% cwStr(xstrOBTitle) %>
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBHacchu_0">
				<input type="radio" name="intOBHacchu"
				 id="intOBHacchu_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全店舗
			</label>
            &nbsp;
            <label for="intOBHacchu_1">
				<input type="radio" name="intOBHacchu"
				 id="intOBHacchu_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある店舗のみ
			</label>
            &nbsp;
            <label for="intOBHacchu_2">
				<input type="radio" name="intOBHacchu"
				 id="intOBHacchu_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない店舗のみ
			</label>
        </td>
    </tr>
    <% If apblnEnabledZaiko Then %>
    <tr>
        <td class="cell_header2" colspan="2">
            OB登録（在庫棚卸）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBZaiko_0">
				<input type="radio" name="intOBZaiko"
				 id="intOBZaiko_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全店舗
			</label>
            &nbsp;
            <label for="intOBZaiko_1">
				<input type="radio" name="intOBZaiko"
				 id="intOBZaiko_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある店舗のみ
			</label>
            &nbsp;
            <label for="intOBZaiko_2">
				<input type="radio" name="intOBZaiko"
				 id="intOBZaiko_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない店舗のみ
			</label>
        </td>
    </tr>
    <% End If %>

	</table>

	<div style="width: 100%">
		<img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>

<%
End Sub
 %>


<%
Sub asCreateHtml_GyotaiBaseTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_GyotaiBaseTab()
'*  機能概要    : 業態基準検索のタブ
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xlngColSpanMax
    Dim xlngColSpanLeft
    Dim xlngColSpan_DaiBunrui

    If apstrWkComType = CON_HONBU Then
        xlngColSpanMax = 5
        xlngColSpanLeft = 2
    Else
        xlngColSpanMax = 4
        xlngColSpanLeft = 1
    End If

    If apblnIsExistsChuBunrui Then
        '中分類がある場合
        xlngColSpan_DaiBunrui = 1
    Else 
        '中分類が無い場合、大分類の「colspan」のサイズが変わる
        xlngColSpan_DaiBunrui = 3
    End If

%>  
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;">
	<tr>
		<td class="cell_header cell_center" colspan="<% cwStr(xlngColSpanMax) %>">
			表示条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>" >
			表示件数
		</td>
		<td class="cell_field" colspan="3" style="width:auto">
			<select id="lngDisplayCountGyotai" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>

    <% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" colspan="<% cwStr(xlngColSpanLeft) %>">
			企業指定
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngKigyoCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngKigyoCdGyotai" class="sel_100per" size="1">
			</select>
			<input type="hidden" aspitignore="true" id="lngKigyoCdGyotai_FlagNoSelect"  value="0">
			<input type="hidden" aspitignore="true" id="lngKigyoCdGyotai_InitValue"  value="<% cwStr(aplngInitKigyoCd_Gyotai) %>">

		</td>
	</tr>
	<% End If %>

	<tr>
		<td class="cell_header_search GyotaiSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    業態指定
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngGyotaiCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCdGyotai" />
            <% End If %>
		</td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngGyotaiCdGyotai" name="lngGyotaiCdGyotai" class="sel_100per">
			</select>
            <input type="hidden" aspitignore="true" id="lngGyotaiCdGyotai_InitValue"     value="<% cwStr(aplngInitGyotaiCd_Gyotai) %>">
			<input type="hidden" aspitignore="true" id="lngGyotaiCdGyotai_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="lngGyotaiCdGyotai_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI) %>">
            <input type="hidden" aspitignore="true" id="lngGyotaiCdGyotai_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE, G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" id="lngGyotaiCdGyotai_IdKigyoSelect" value="lngKigyoCdGyotai" />
            <% End If %>
		</td>
	</tr>

    <% If apstrWkComType = CON_HONBU Then %>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    仕入先名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngShiiresakiCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngShiiresakiCdGyotai" name="lngShiiresakiCdGyotai" class="sel_100per" multiple size="5">
			</select>
            <input type="hidden" aspitignore="true" id="lngShiiresakiCdGyotai_InitValue"     value="<% cwStr(aplngInitShiirsakiCd_Gyotai) %>">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdGyotai_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdGyotai_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdGyotai_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE, G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)) %>">
		</td>
	</tr>
    <% End If %>

	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
			表示順
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>"
				 value="<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_SHOKUZAI_CD)) %>
				 />食材CD順
			</label>
            &nbsp;
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>"
				 value="<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_SHOKUZAI_NAME)) %>
				 />食材名順
			</label>
            &nbsp;
            <% If apstrWkComType = CON_HONBU Then %>
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>"
				 value="<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_DAI_CHU_SHOKUZAI_CD)) %>
				 />
                <% If apblnIsExistsChuBunrui Then %>
                    大分類CD、中分類CD、食材CD順
                <% Else %>
                    大分類CD、食材CD順
                <% End If %>
			</label>
            &nbsp;
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 value="<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_SHIIRESAKI_NAME)) %>
				 />仕入先名順
			</label>
            &nbsp;
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_OB_PRIORITY) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_OB_PRIORITY) %>"
				 value="<% cwStr(P_CON_SORT_OB_PRIORITY) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_OB_PRIORITY)) %>
				 />オーダーブック、優先順位順
			</label>
            &nbsp;
            <% End If %>
            <% If apstrWkComType = CON_SIIRE Then %>
			<label for="intSortOrderGyotai_<% cwStr(P_CON_SORT_UPDATE_DATE) %>">
				<input type="radio" name="intSortOrderGyotai"
				 id="intSortOrderGyotai_<% cwStr(P_CON_SORT_UPDATE_DATE) %>"
				 value="<% cwStr(P_CON_SORT_UPDATE_DATE) %>"
				 <% cwStr(aplngInitOrderByChecked_Gyotai(P_CON_SORT_UPDATE_DATE)) %>
				 />更新日順
			</label>
            &nbsp;
            <% End If %>
		</td>
	</tr>

	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
            <table style="width:100%">
                <tr>
                    <td style="width:33%">
                    </td>
                    <td style="width:auto;color:white;text-align:center">
            			詳細条件
                    </td>
                    <td style="width:33%;text-align:right">
                        <img src="<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_CLOSE) %>" alt="検索オプションを閉じる" id="imgSearchOptionGyotai" name="imgSearchOptionGyotai" class="img_button" style="display:inline"/>
                    </td>
                </tr>
            </table>
		</td>
	</tr>
    </table>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;display:block" id="tblSearchOptionGyotai">
	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
            食材絞込条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
			基準日
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
			<select id="dateKijunDateGyotai_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKijunDay), NULL) %>
			</select>年
			<select id="dateKijunDateGyotai_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKijunDay), NULL) %>
			</select>月
			<select id="dateKijunDateGyotai_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKijunDay), NULL) %>
			</select>日
			<span id="dateKijunDateGyotai_W">　</span>
			<img id="imgKijunDate_CalenderGyotai" name="imgKijunDate_CalenderGyotai" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgKijunDate_CalenderGyotai_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
		</td>
	</tr>	

    <% If apstrWkComType = CON_HONBU Then %>
	<tr>
		<td class="cell_header_search DaiBunruiSearchAreaOpener"  colspan="<% cwStr(xlngColSpanLeft) %>">
			大分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngDaiBunruiCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;width:auto;" colspan="<% cwStr(xlngColSpan_DaiBunrui) %>">
			<select id="lngDaiBunruiCdGyotai" name="lngGyotaiCd" style="width:300px">
			</select>
            <input type="hidden" aspitignore="true" id="lngDaiBunruiCdGyotai_InitValue"     value="<% cwStr(aplngRequest_DaiBunruiCd) %>">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdGyotai_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdGyotai_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI) %>">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdGyotai_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
		</td>

        <% If apblnIsExistsChuBunrui Then  %>
		<td class="cell_header_search ChuBunruiSearchAreaOpener" style="width:120px">
			中分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngChuBunruiCdGyotai" />
			<input type="hidden" aspitignore="true" class="Id_DaiBunrui" value="lngDaiBunruiCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
			<input type="hidden" aspitignore="true" class="FlagNoSelect"  value="2" />
			<input type="hidden" aspitignore="true" class="ValueType" value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="lngChuBunruiCdGyotai" name="lngChikuCd" class="sel_100per">
			</select>
            <input type="hidden" aspitignore="true" id="lngChuBunruiCdGyotai_InitValue"     value="<% cwStr(aplngRequest_ChuBunruiCd) %>">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdGyotai_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdGyotai_IdDaiBunrui"   value="lngDaiBunruiCdGyotai">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdGyotai_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI) %>">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdGyotai_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
		</td>
        <% End If %>
	</tr>
    <% End If %>

    <tr>
        <td class="cell_header2"  colspan="<% cwStr(xlngColSpanLeft) %>">
            食材CD
        </td>
        <td class="cell_field" style="width:300px">
            <table class="tbl_radius tbl_shadow" style="width:300px">
                <tr>
                    <td>
                        <input type="text" class="txtNum13 txt_left" maxlength="13" id="strKigyoShokuzaiCdFromGyotai" value="<% cwStr(apstrRequest_SyokuzaiSearchCdFrom) %>"/>
                    </td>
                    <td>
                        ～
                    </td>
                    <td>
                        <input type="text" class="txtNum13 txt_left" maxlength="13" id="strKigyoShokuzaiCdToGyotai" value="<% cwStr(apstrRequest_SyokuzaiSearchCdTo) %>"/>
                    </td>
                </tr>
            </table>
        </td>
        <td class="cell_header2" style="width:120px">
            食材名
        </td>
        <td class="cell_field" style="width:230px">
            ＊<input type="text" style="width:200px" maxlength="50" id="strKigyoShokuzaiNameGyotai" value="<% cwStr(apstrRequest_SyokuzaiSearchNm) %>"/>＊
        </td>
    </tr>

    <%
    Dim xlngRowSpanSize
    If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngRowSpanSize = 2
        Else
            xlngRowSpanSize = 1
        End If
    Else
        xlngRowSpanSize = 2
    End If 
    %>

    <% If apstrWkComType = CON_HONBU Then %>
    <tr>
        <td class="cell_header2 cell_center" rowspan="<% cwStr(xlngRowSpanSize) %>" style="width:98px">
            食材絞込条件
        </td>
        <td class="cell_header2 cell_header_color_child" style="width:98px">
            発注・仕入
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHacchuShiireGyotai_0">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_0"
				 value="0"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intHacchuShiireGyotai_1">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_1"
				 value="1"
				 />利用可能食材のみ
			</label>
            &nbsp;
            <label for="intHacchuShiireGyotai_2">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_2"
				 value="2"
				 />利用不可食材のみ
			</label>
        </td>
    </tr>
        <% If apblnEnabledZaiko Then %>
        <tr>
            <td class="cell_header2 cell_header_color_child">
                在庫・棚卸
            </td>
            <td class="cell_field" colspan="3">
                <label for="intZaikoTanaoroshiGyotai_0">
				    <input type="radio" name="intZaikoTanaoroshiGyotai"
				     id="intZaikoTanaoroshiGyotai_0"
				     value="0"
				     checked
				     />全食材
			    </label>
                &nbsp;
                <label for="intZaikoTanaoroshiGyotai_1">
				    <input type="radio" name="intZaikoTanaoroshiGyotai"
				     id="intZaikoTanaoroshiGyotai_1"
				     value="1"
				     />利用可能食材のみ
			    </label>
                &nbsp;
                <label for="intZaikoTanaoroshiGyotai_2">
				    <input type="radio" name="intZaikoTanaoroshiGyotai"
				     id="intZaikoTanaoroshiGyotai_2"
				     value="2"
				     />利用不可食材のみ
			    </label>
            </td>
        </tr>
        <% End If %>

    <% ElseIf apstrWkComType = CON_SIIRE Then %>
    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>" style="width:205px">
            食材絞込条件（発注）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHacchuShiireGyotai_0">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_0"
				 value="0"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intHacchuShiireGyotai_1">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_1"
				 value="1"
				 />利用可能食材のみ
			</label>
            &nbsp;
            <label for="intHacchuShiireGyotai_2">
				<input type="radio" name="intHacchuShiireGyotai"
				 id="intHacchuShiireGyotai_2"
				 value="2"
				 />利用不可食材のみ
			</label>
        </td>

    </tr>
    <% End If %>

	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
			オーダーブック絞込条件
		</td>
	</tr>

    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            OB登録（発注）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBHacchuGyotai_0">
				<input type="radio" name="intOBHacchuGyotai"
				 id="intOBHacchuGyotai_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intOBHacchuGyotai_1">
				<input type="radio" name="intOBHacchuGyotai"
				 id="intOBHacchuGyotai_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある食材のみ
			</label>
            &nbsp;
            <label for="intOBHacchuGyotai_2">
				<input type="radio" name="intOBHacchuGyotai"
				 id="intOBHacchuGyotai_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない食材のみ
			</label>
        </td>
    </tr>

    <% If apblnEnabledZaiko Then %>
    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            OB登録（在庫棚卸）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBZaikoGyotai_0">
				<input type="radio" name="intOBZaikoGyotai"
				 id="intOBZaikoGyotai_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intOBZaikoGyotai_1">
				<input type="radio" name="intOBZaikoGyotai"
				 id="intOBZaikoGyotai_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある食材のみ
			</label>
            &nbsp;
            <label for="intOBZaikoGyotai_2">
				<input type="radio" name="intOBZaikoGyotai"
				 id="intOBZaikoGyotai_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない食材のみ
			</label>
        </td>
    </tr>
    <% End If %>

    <tr>
        <td id="tdHacchuBunruiCdGyotai" class="cell_header cell_header_search HacchuBunruiGyotai_tmfk20_SearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    オーダーブック
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngHacchuBunruiCdGyotai" />
			<input type="hidden" aspitignore="true" class="Id_GyotaiSelect" value="lngGyotaiCdGyotai" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCdGyotai" />
            <% End If %>
        </td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngHacchuBunruiCdGyotai" name="lngHacchuBunruiCdGyotai" class="sel_100per" multiple size="5">
			</select>
            <input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_IdKigyoSelect"  value="lngKigyoCdGyotai">
            <% End If %>
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_IdGyotaiSelect"  value="lngGyotaiCdGyotai">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdGyotai_ValueType"     value="0">
        </td>
    </tr>

    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            出力条件
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngOutputConditionGyotai_0">
				<input type="radio" name="lngOutputConditionGyotai"
				 id="lngOutputConditionGyotai_0"
				 value="<% cwStr(P_CON_OUTPUT_CONDITION_SHOKUZAI) %>"
				 checked
				 />食材単位
			</label>
            &nbsp;
            <label for="lngOutputConditionGyotai_1">
				<input type="radio" name="lngOutputConditionGyotai"
				 id="lngOutputConditionGyotai_1"
				 value="<% cwStr(P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI) %>"
				 />オーダーブック、食材単位
			</label>
            &nbsp;
        </td>
    </tr>

    </table>
	<div style="width: 100%">
		<img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgResetGyotai" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
<%
End Sub
%>


<%
Sub asCreateHtml_TenpoBaseTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TenpoBaseTab()
'*  機能概要    : 店舗基準検索のタブ
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xlngColSpanMax
    Dim xlngColSpanLeft
    Dim xlngColSpan_DaiBunrui

    If apstrWkComType = CON_HONBU Then
        xlngColSpanMax = 5
        xlngColSpanLeft = 2
    Else
        xlngColSpanMax = 4
        xlngColSpanLeft = 1
    End If

    If apblnIsExistsChuBunrui Then
        '中分類がある場合
        xlngColSpan_DaiBunrui = 1
    Else 
        '中分類が無い場合、大分類の「colspan」のサイズが変わる
        xlngColSpan_DaiBunrui = 3
    End If

%>  
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;">
	<tr>
		<td class="cell_header cell_center" colspan="<% cwStr(xlngColSpanMax) %>">
			表示条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>" >
			表示件数
		</td>
		<td class="cell_field" colspan="3" style="width:auto">
			<select id="lngDisplayCountTenpo" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>

    <% If apstrWkComType = CON_SIIRE Then %>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener_Shiiresaki" colspan="<% cwStr(xlngColSpanLeft) %>">
			企業指定
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngKigyoCdTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="lngKigyoCdTenpo" class="sel_100per" size="1">
			</select>
			<input type="hidden" aspitignore="true" id="lngKigyoCdTenpo_FlagNoSelect"  value="0">
			<input type="hidden" aspitignore="true" id="lngKigyoCdTenpo_InitValue"  value="<% cwStr(aplngInitKigyoCd_Tenpo) %>">

		</td>
	</tr>
	<% End If %>

	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    店舗指定
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngTenpoCdTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCdTenpo" />
            <% End If %>
		</td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngTenpoCdTenpo" name="lngTenpoCdTenpo" class="sel_100per">
			</select>
            <input type="hidden" aspitignore="true" id="lngTenpoCdTenpo_InitValue"     value="<% cwStr(aplngInitTenpoCd_Tenpo) %>">
			<input type="hidden" aspitignore="true" id="lngTenpoCdTenpo_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngTenpoCdTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI) %>">
			<input type="hidden" aspitignore="true" id="lngTenpoCdTenpo_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, 0, G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE)) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    			<input type="hidden" aspitignore="true" id="lngTenpoCdTenpo_IdKigyoSelect" value="lngKigyoCdTenpo" />
            <% End If %>
		</td>
	</tr>

    <% If apstrWkComType = CON_HONBU Then %>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    仕入先名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngShiiresakiCdTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngShiiresakiCdTenpo" name="lngShiiresakiCdTenpo" class="sel_100per" multiple size="5">
			</select>
            <input type="hidden" aspitignore="true" id="lngShiiresakiCdTenpo_InitValue"     value="<% cwStr(aplngInitShiirsakiCd_Tenpo) %>">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdTenpo_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI) %>">
			<input type="hidden" aspitignore="true" id="lngShiiresakiCdTenpo_ValueType"     value="<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE, G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)) %>">
		</td>
	</tr>
    <% End If %>

	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
			表示順
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>"
				 value="<% cwStr(P_CON_SORT_SHOKUZAI_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_SHOKUZAI_CD)) %>
				 />食材CD順
			</label>
            &nbsp;
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>"
				 value="<% cwStr(P_CON_SORT_SHOKUZAI_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_SHOKUZAI_NAME)) %>
				 />食材名順
			</label>
            &nbsp;
            <% If apstrWkComType = CON_HONBU Then %>
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>"
				 value="<% cwStr(P_CON_SORT_DAI_CHU_SHOKUZAI_CD) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_DAI_CHU_SHOKUZAI_CD)) %>
				 />
                <% If apblnIsExistsChuBunrui Then %>
                    大分類CD、中分類CD、食材CD順
                <% Else %>
                    大分類CD、食材CD順
                <% End If %>
			</label>
            &nbsp;
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 value="<% cwStr(P_CON_SORT_SHIIRESAKI_NAME) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_SHIIRESAKI_NAME)) %>
				 />仕入先名順
			</label>
            &nbsp;
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_OB_PRIORITY) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_OB_PRIORITY) %>"
				 value="<% cwStr(P_CON_SORT_OB_PRIORITY) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_OB_PRIORITY)) %>
				 />オーダーブック、優先順位順
			</label>
            &nbsp;
            <% End If %>
            <% If apstrWkComType = CON_SIIRE Then %>
			<label for="intSortOrderTenpo_<% cwStr(P_CON_SORT_UPDATE_DATE) %>">
				<input type="radio" name="intSortOrderTenpo"
				 id="intSortOrderTenpo_<% cwStr(P_CON_SORT_UPDATE_DATE) %>"
				 value="<% cwStr(P_CON_SORT_UPDATE_DATE) %>"
				 <% cwStr(aplngInitOrderByChecked_Tenpo(P_CON_SORT_UPDATE_DATE)) %>
				 />更新日順
			</label>
            &nbsp;
            <% End If %>
		</td>
	</tr>

	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
            <table style="width:100%">
                <tr>
                    <td style="width:33%">
                    </td>
                    <td style="width:auto;color:white;text-align:center">
            			詳細条件
                    </td>
                    <td style="width:33%;text-align:right">
                        <img src="<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_CLOSE) %>" alt="検索オプションを閉じる" id="imgSearchOptionTenpo" name="imgSearchOptionTenpo" class="img_button" style="display:inline"/>
                    </td>
                </tr>
            </table>
		</td>
	</tr>
    </table>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="border-top:hidden;display:block" id="tblSearchOptionTenpo">
	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
            食材絞込条件
		</td>
	</tr>
	<tr>
		<td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
			基準日
		</td>
		<td class="cell_field" colspan="3" style="width:730px">
			<select id="dateKijunDateTenpo_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKijunDay), NULL) %>
			</select>年
			<select id="dateKijunDateTenpo_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKijunDay), NULL) %>
			</select>月
			<select id="dateKijunDateTenpo_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKijunDay), NULL) %>
			</select>日
			<span id="dateKijunDateTenpo_W">　</span>
			<img id="imgKijunDate_CalenderTenpo" name="imgKijunDate_CalenderTenpo" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
			 /><img id="imgKijunDate_CalenderTenpo_Disabled" src="<% cwStr(G_CON_IMG_CALENDER_DIS) %>" class="imgCalender nodisp" />
		</td>
	</tr>	

    <% If apstrWkComType = CON_HONBU Then %>
	<tr>
		<td class="cell_header_search DaiBunruiSearchAreaOpener"  colspan="<% cwStr(xlngColSpanLeft) %>">
			大分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngDaiBunruiCdTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
		</td>
		<td class="cell_field" style="padding: 3px;width:auto;" colspan="<% cwStr(xlngColSpan_DaiBunrui) %>">
			<select id="lngDaiBunruiCdTenpo" name="lngTenpoCd" style="width:300px">
			</select>
            <input type="hidden" aspitignore="true" id="lngDaiBunruiCdTenpo_InitValue"     value="<% cwStr(aplngRequest_DaiBunruiCd) %>">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdTenpo_FlagNoSelect"  value="1">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI) %>">
			<input type="hidden" aspitignore="true" id="lngDaiBunruiCdTenpo_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
		</td>

        <% If apblnIsExistsChuBunrui Then %>
		<td class="cell_header_search ChuBunruiSearchAreaOpener" style="width:120px">
			中分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngChuBunruiCdTenpo" />
			<input type="hidden" aspitignore="true" class="Id_DaiBunrui" value="lngDaiBunruiCdTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
			<input type="hidden" aspitignore="true" class="FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" class="ValueType" value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="lngChuBunruiCdTenpo" name="lngChikuCd" class="sel_100per">
			</select>
            <input type="hidden" aspitignore="true" id="lngChuBunruiCdTenpo_InitValue"     value="<% cwStr(aplngRequest_ChuBunruiCd) %>">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdTenpo_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdTenpo_IdDaiBunrui"   value="lngDaiBunruiCdTenpo">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI) %>">
			<input type="hidden" aspitignore="true" id="lngChuBunruiCdTenpo_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
		</td>
        <% End If %>
	</tr>
    <% End If %>

    <tr>
        <td class="cell_header2"  colspan="<% cwStr(xlngColSpanLeft) %>">
            食材CD
        </td>
        <td class="cell_field" style="width:300px">
            <table class="tbl_radius tbl_shadow" style="width:300px">
                <tr>
                    <td>
                        <input type="text" class="txtNum13 txt_left" maxlength="13" id="strKigyoShokuzaiCdFromTenpo" value="<% cwStr(apstrRequest_SyokuzaiSearchCdFrom) %>"/>
                    </td>
                    <td>
                        ～
                    </td>
                    <td>
                        <input type="text" class="txtNum13 txt_left" maxlength="13" id="strKigyoShokuzaiCdToTenpo" value="<% cwStr(apstrRequest_SyokuzaiSearchCdTo) %>"/>
                    </td>
                </tr>
            </table>
        </td>
        <td class="cell_header2" style="width:120px">
            食材名
        </td>
        <td class="cell_field" style="width:230px">
            ＊<input type="text" style="width:200px" maxlength="50" id="strKigyoShokuzaiNameTenpo" value="<% cwStr(apstrRequest_SyokuzaiSearchNm) %>"/>＊
        </td>
    </tr>

    <%
    Dim xlngRowSpanSize
    If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngRowSpanSize = 2
        Else
            xlngRowSpanSize = 1
        End If
    Else
        xlngRowSpanSize = 2
    End If 
    %>
    <% If apstrWkComType = CON_HONBU Then %>
    <tr>
        <td class="cell_header2 cell_center" rowspan="<% cwStr(xlngRowSpanSize) %>" style="width:98px">
            食材絞込条件
        </td>
        <td class="cell_header2 cell_header_color_child" style="width:98px">
            発注・仕入
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHacchuShiireTenpo_0">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_0"
				 value="0"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intHacchuShiireTenpo_1">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_1"
				 value="1"
				 />利用可能食材のみ
			</label>
            &nbsp;
            <label for="intHacchuShiireTenpo_2">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_2"
				 value="2"
				 />利用不可食材のみ
			</label>
        </td>
    </tr>
        <% If apblnEnabledZaiko Then %>
        <tr>
            <td class="cell_header2 cell_header_color_child">
                在庫・棚卸
            </td>
            <td class="cell_field" colspan="3">
                <label for="intZaikoTanaoroshiTenpo_0">
				    <input type="radio" name="intZaikoTanaoroshiTenpo"
				     id="intZaikoTanaoroshiTenpo_0"
				     value="0"
				     checked
				     />全食材
			    </label>
                &nbsp;
                <label for="intZaikoTanaoroshiTenpo_1">
				    <input type="radio" name="intZaikoTanaoroshiTenpo"
				     id="intZaikoTanaoroshiTenpo_1"
				     value="1"
				     />利用可能食材のみ
			    </label>
                &nbsp;
                <label for="intZaikoTanaoroshiTenpo_2">
				    <input type="radio" name="intZaikoTanaoroshiTenpo"
				     id="intZaikoTanaoroshiTenpo_2"
				     value="2"
				     />利用不可食材のみ
			    </label>
            </td>
        </tr>
        <% End If %>
    <% ElseIf apstrWkComType = CON_SIIRE Then %>
    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>" style="width:205px">
            食材絞込条件（発注）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intHacchuShiireTenpo_0">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_0"
				 value="0"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intHacchuShiireTenpo_1">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_1"
				 value="1"
				 />利用可能食材のみ
			</label>
            &nbsp;
            <label for="intHacchuShiireTenpo_2">
				<input type="radio" name="intHacchuShiireTenpo"
				 id="intHacchuShiireTenpo_2"
				 value="2"
				 />利用不可食材のみ
			</label>
        </td>

    </tr>
    <% End If %>

	<tr>
		<td class="cell_header cell_center"  colspan="<% cwStr(xlngColSpanMax) %>">
			オーダーブック絞込条件
		</td>
	</tr>

    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            OB登録（発注）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBHacchuTenpo_0">
				<input type="radio" name="intOBHacchuTenpo"
				 id="intOBHacchuTenpo_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intOBHacchuTenpo_1">
				<input type="radio" name="intOBHacchuTenpo"
				 id="intOBHacchuTenpo_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある食材のみ
			</label>
            &nbsp;
            <label for="intOBHacchuTenpo_2">
				<input type="radio" name="intOBHacchuTenpo"
				 id="intOBHacchuTenpo_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない食材のみ
			</label>
        </td>
    </tr>

    <% If apblnEnabledZaiko Then %>
    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            OB登録（在庫棚卸）
        </td>
        <td class="cell_field" colspan="3">
            <label for="intOBZaikoTenpo_0">
				<input type="radio" name="intOBZaikoTenpo"
				 id="intOBZaikoTenpo_0"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>"
				 checked
				 />全食材
			</label>
            &nbsp;
            <label for="intOBZaikoTenpo_1">
				<input type="radio" name="intOBZaikoTenpo"
				 id="intOBZaikoTenpo_1"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER) %>"
				 />登録がある食材のみ
			</label>
            &nbsp;
            <label for="intOBZaikoTenpo_2">
				<input type="radio" name="intOBZaikoTenpo"
				 id="intOBZaikoTenpo_2"
				 value="<% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER) %>"
				 />登録がない食材のみ
			</label>
        </td>
    </tr>
    <% End If %>

    <tr>
        <td id="tdHacchuBunruiCdTenpo" class="cell_header cell_header_search HacchuBunruiTenpo_tmfk20_SearchAreaOpener<% cwStr(cfIIf(apstrWkComType <> CON_SIIRE, "", "_Shiiresaki")) %>" colspan="<% cwStr(xlngColSpanLeft) %>">
		    オーダーブック
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="lngHacchuBunruiCdTenpo" />
            <% If apstrWkComType = CON_SIIRE Then %>
		    	<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="lngKigyoCdTenpo" />
            <% End If %>
			<input type="hidden" aspitignore="true" class="Id_TenpoSelect" value="lngTenpoCdTenpo" />
			<input type="hidden" aspitignore="true" class="_FlagNoSelect" value="2" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
        </td>
		<td class="cell_field" style="padding: 3px;" style="width:250px" colspan="3">
			<select id="lngHacchuBunruiCdTenpo" name="lngHacchuBunruiCdTenpo" class="sel_100per" multiple size="5">
			</select>
            <input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_InitValue"     value="0">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>">
            <% If apstrWkComType = CON_SIIRE Then %>
    		<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_IdKigyoSelect" value="lngKigyoCdTenpo" />
            <% End If %>
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_IdTenpoSelect"  value="lngTenpoCdTenpo">
			<input type="hidden" aspitignore="true" id="lngHacchuBunruiCdTenpo_ValueType"     value="0">
        </td>
    </tr>

    <tr>
        <td class="cell_header2" colspan="<% cwStr(xlngColSpanLeft) %>">
            出力条件
        </td>
        <td class="cell_field" colspan="3">
            <label for="lngOutputConditionTenpo_0">
				<input type="radio" name="lngOutputConditionTenpo"
				 id="lngOutputConditionTenpo_0"
				 value="<% cwStr(P_CON_OUTPUT_CONDITION_SHOKUZAI) %>"
				 checked
				 />食材単位
			</label>
            &nbsp;
            <label for="lngOutputConditionTenpo_1">
				<input type="radio" name="lngOutputConditionTenpo"
				 id="lngOutputConditionTenpo_1"
				 value="<% cwStr(P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI) %>"
				 />オーダーブック、食材単位
			</label>
            &nbsp;
        </td>
    </tr>

    </table>
	<div style="width: 100%">
		<img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgResetTenpo" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
<%
End Sub
%>



<%
Sub asCallEachHtmlLayer()
'************************************************************************
'*  関数名      : Sub asCallEachHtmlLayer()
'*  機能概要    : 各HTMLレイヤのCall
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    Select Case apstrWkComType
    Case CON_HONBU
        Call csCreateKigyoSearchLayerHtml_Param(false)
        Call csCreateGyotaiSearchLayerHtml_Param(false)
        Call csCreateChikuSearchLayerHtml_Param(false)
        Call csCreateTenpoSearchLayerHtml_Param(false)
        Call csCreateDaiBunruiSearchLayerHtml_Param(false)
        Call csCreateChuBunruiSearchLayerHtml_Param(false)
        Call csCreateShiiresakiSearchLayerHtml_Param(false)
        Call csCreateHacchuBunruiGyotai_tmfk20_SearchLayerHtml_Param(false)
        Call csCreateHacchuBunruiTenpo_tmfk20_SearchLayerHtml_Param(false)
        Call csCreateKigyoShokuzaiSearchLayerHtml_Param(false)
    Case CON_SIIRE
        Call csCreateKigyoSearchLayerHtml_Shiiresaki(false)
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(false)
        Call csCreateGyotaiSearchLayerHtml_Shiiresaki(false)
        Call csCreateChikuSearchLayerHtml_Shiiresaki(false)
        Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(false)
        Call csCreateHacchuBunruiGyotai_tmfk20_SearchLayerHtml_Shiiresaki(false)
        Call csCreateHacchuBunruiTenpo_tmfk20_SearchLayerHtml_Shiiresaki(false)
        Call csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki(false)
    End Select

End Sub    
%>


<%
Sub asCreateHtml_DetailInformation()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DetailInformation()
'*  機能概要    : 設定内容詳細レイヤの表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="divDetailLayer" class="PopupWrapper common_search_background">
    <div>
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    </div>
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <table class="tbl_radius tbl_shadow" style="width:80%">
                <tr>
                    <td>
                        <div class="divTitleBox3" style="text-align:left;width:300px" >設定内容の詳細を確認</div>
                    </td>
                    <td class="cell_right">
                        <img src="<% cwStr(P_CON_IMG_REFRESH_LAYER) %>" alt="再表示" title="再表示" class="img_button" id="imgRefresh_DetailLayer" name="imgRefresh_DetailLayer">
                    </td>
                </tr>
            </table>
        </div>

    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Detail" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Detail" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Detail" style="margin-top: 10px;">
    <form id="frmDetail" name="frmDetail">
        <div id="divVariableField">

        </div>
        <input type="hidden" id="idRefreshRowNumber" />
    </form>
    </div>
</div>

<%
End Sub
%>