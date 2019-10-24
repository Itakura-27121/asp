<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.12.18 meisai_layer_ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->

<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/HaisoPatternSelect.asp"-->
<!--#INCLUDE FILE="../tmf880/HaisoPatternSelect_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_layer_ajax.asp
'*  機能概要    : 新規登録検索画面レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	
	''xDataMap
	Dim xReqYear  ''request("xYear")       
	Dim xReqMonth ''request("xMonth")   
	Dim xReqDay   ''request("xDay")   
	Dim xReqEigyoshoCD ''request("xEigyoshoCD")
	Dim xReqEigyoshoName ''request("xEigyoshoName")   
	Dim xReqKigyoCD ''request("xKigyoCD")
	Dim xReqKigyoName ''request("xKigyoName")  
	Dim xReqTenpoCD ''request("xTenpoCD")
	Dim xReqTenpoName ''request("xTenpoName")   
    Dim xReqHaisoCD ''request("xHaisoCD")
    Dim xReqHaisoName ''request("xHaisoName")
    
    Dim xReqFromCal     ''request("xFromCal")
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	'Rev 13.11.21
	'Dim apstrKitenDay				'基点日
	'Dim apintKessanDay				'決算日
	'Dim apintGatsudoFlg			'月度ﾌﾗｸﾞ
	'Dim apstrGatsudo				'月度
	'Dim apstrEndDay				'月度終了日
	'Dim apstrSysDate               'Ajax用システム日付
	'Dim apstrSysDateTime           'Ajax用システム日時
	
	Dim apDisYear
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日
    
    'apstrSysDate = Format(cfSetDatetime(), "YYYY/MM/DD")    ''実際にはxDatamap
	'apstrSysDateTime = cfSetDatetime()                      ''実際にはxDatamap
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName = cfRequestToCStr("strLogName")
	xReqYear        = cfRequestToCStr("xYear")
	xReqMonth       = cfRequestToCStr("xMonth")
	xReqDay         = cfRequestToCStr("xDay")
	'xReqEigyoshoCD  = cfRequestToCLng("xEigyoshoCD", 0)
	xReqEigyoshoCD  = Split(cfRequestToCStr("xEigyoshoCD"),",")
	xReqEigyoshoName= cfRequestToCStrWithBASP("xEigyoshoName", objBASP)
	xReqKigyoCD     = cfRequestToCLng("xKigyoCD", 0)
	xReqKigyoName   = cfRequestToCStrWithBASP("xKigyoName", objBASP)
	'xReqTenpoCD     = cfRequestToCLng("xTenpoCD", 0)
	xReqTenpoCD     = Split(cfRequestToCStr("xTenpoCD"),",")
	xReqTenpoName   = cfRequestToCStrWithBASP("xTenpoName", objBASP)
    xReqHaisoCD     = cfRequestToCLng("xHaisoCD", 0)
    xReqHaisoName   = cfRequestToCStrWithBASP("xHaisoName", objBASP)
    
    xReqFromCal     = cfRequestToCLng("xFromCal", 0)
    
    apstrSysDateTime = cfRequestToCStr("xNowtime")
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    apDisYear = Mid(apstrSysDate,1,4)
    apYear	= xReqYear
    apMonth	= xReqMonth
    apDay	= xReqDay
    
    'xintKensaku      = cfRequestToCInt("intKensaku", P_CON_MEISAI_KENSAKU_SUCCESS)
	Set objBASP = Nothing
	
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	'Select Case xintKensaku
	'Case P_CON_MEISAI_KENSAKU_ERROR
		'エラー発生
	'	Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	'Case P_CON_MEISAI_KENSAKU_NONE
		'検索結果無し
	'	Call asCreateHtml_CreateMessageHtml(MSG_INF007)
	'Case P_CON_MEISAI_KENSAKU_SUCCESS
		'検索成功
	Call asCreateHtml_Meisai_layer()
	'End Select
	
Sub asCreateSelectBox()

    '営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector_Ajax", apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector_Ajax", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector_Ajax", apblnConst_DebugMode)
	'配送パターンセレクトボックスを利用
	Call csIncludeHaisoPatternSelectHeader_Shiiresaki("idHaisouSelector_Ajax", apblnConst_DebugMode)

	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
end Sub
	
Sub asCreateHtml_Meisai_layer()
'レイヤ内HTMLを作成
%>
<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div id="divAjaxMain" align="left" style="margin-left: 20px;">

<div id="idLayer1">
<%'▼▼▼ 設定範囲指定 ▼▼▼%>
<form name="frmLayer" id="idFrmLayer">
<table style="width: 800px;">
	<colgroup>
	    <col width="90px" />
	    <col width="240px" />
	    <col width="90px" />
	    <col width="360px" />
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">設定範囲指定</td>
    </tr>
	<tr>
		<td class="cell_header2 cell_left">設定</td>
		<td class="cell_field">
			<input type="radio" id="rdoSetting0_s" name="rdoSetting_Ajax" value="1" checked><label for="rdoSetting0_s">配送</label>
			<input type="radio" id="rdoSetting1_s" name="rdoSetting_Ajax" value="2" 	    ><label for="rdoSetting1_s">締時間</label>
		</td>
		<td class="cell_header2" nowrap id="idLabelDate">納品日</td>
        <td class="cell_field" style="padding: 3px;">
            <% '--- From年 %>
            <select id="idSelKensakuYearFrom_Ajax" name="selYearFrom_Ajax" class="selNum5" onchange="afGetYoubiFrom_Ajax()">
                <% Call csMakeNumberListStep(apDisYear, apDisYear + 2, 1, 4, Cstr(apYear), Null, false) %>
            </select>
            <input type="hidden" id="idSelKensakuResetYearFrom_Ajax" name="selResetYearFrom_Ajax" value="">
            年
            <% '--- From月 %>
            <select id="idSelKensakuMonthFrom_Ajax" name="selMonthFrom_Ajax" class="selNum3" onchange="afGetYoubiFrom_Ajax()">
                <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apMonth, 2), Null, false) %>
            </select>
            <input type="hidden" id="idSelKensakuResetMonthFrom_Ajax" name="selResetMonthFrom_Ajax" value="">
            月
            <% '--- From日 %>
            <select id="idSelKensakuDayFrom_Ajax" name="selDayFrom_Ajax" class="selNum3" onchange="afGetYoubiFrom_Ajax()">
                <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apDay, 2), Null, false) %>
            </select>
            <input type="hidden" id="idSelKensakuResetDayFrom_Ajax" name="selResetDayFrom_Ajax" value="">
            日
            <% '--- From曜日、カレンダ %>
            <span id="idSelKensakuYoubiFrom_Ajax">&nbsp;（）</span>&nbsp;
            <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
                onclick="csSetCalender('idSelKensakuYearFrom_Ajax','idSelKensakuMonthFrom_Ajax','idSelKensakuDayFrom_Ajax','配送：納品日、締時間：受注日','',afGetYoubiFrom_Ajax,'<%= Cint(apYear) %>','<%= Cint(apYear) + 2%>',10,100);">
        </td>
    </tr>
	<tr>
	    <!--企業名 -->
		<td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" nowrap>
            企業名
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle; cursor:pointer">
            <input type="hidden" class="Id_SelectBox" value="idKigyoSelector_Ajax" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idKigyoSelector_Ajax" name="selKigyo" class="sel_100per">
            </select>
            <input type="hidden" id="idKigyoSelector_Ajax_InitValue" value="<% = 0 %>">
            <input type="hidden" id="idKigyoSelector_Ajax_FlagNoSelect" value="1">
            <input type="hidden" id="idKigyoSelector_Ajax_NoSelectLabelType" value="3">
        </td>
        <!--配送パターン -->
		<td class="cell_header2">
            配送パターン
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idHaisouSelector_Ajax" name="selHaiso" class="sel_100per">     
            </select> 
            <input type="hidden" id="idHaisouSelector_Ajax_InitValue" value="<% = 0 %>">
            <input type="hidden" id="idHaisouSelector_Ajax_ValueType" value="<% = G_CON_S_HAISOPATTERN_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden" id="idHaisouSelector_Ajax_IdKigyoSelect" value="idKigyoSelector_Ajax">
            <input type="hidden" id="idHaisouSelector_Ajax_FlagNoSelect" value="1">
            <input type="hidden" id="idHaisouSelector_Ajax_NoneSelectedBool" value="0">
        </td>
    </tr>
	<tr>
	    <!--営業所名 -->
		<td class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki" nowrap>
            営業所名
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;  cursor:pointer">
            <input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector_Ajax" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idEigyoshoSelector_Ajax" name="selEigyosho" class="sel_100per"  size="5" multiple>
            </select>
            <input type="hidden" id="idEigyoshoSelector_Ajax_InitValue" value="<% = Session("wk_BrcCD") %>">
            <input type="hidden" id="idEigyoshoSelector_Ajax_FlagNoSelect" value="1">
            <input type="hidden" id="idEigyoshoSelector_Ajax_NoSelectLabelType" value="4">
        </td>
        <!--店舗 -->
		<td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" nowrap>
            店舗名
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;  cursor:pointer">
            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_Ajax" />
            <input type="hidden" class="LayerTop" value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="idTenpoSelector_Ajax" name="selTenpo" size="5" multiple style="width:99%;">
            </select>
            <input type="hidden" id="idTenpoSelector_Ajax_InitValue" value="<% = 0 %>">
            <input type="hidden" id="idTenpoSelector_Ajax_FlagNoSelect" value="1">
            <input type="hidden" id="idTenpoSelector_Ajax_ValueType" value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO %>">
            <input type="hidden" id="idTenpoSelector_Ajax_IdKigyoSelect" value="idKigyoSelector_Ajax">
        </td>
    </tr>
    <tr>
        <!-- 表示区分 -->
		<td class="cell_header2 cell_left">表示区分</td>
		<td class="cell_field" colspan="3">
			<input type="radio" id="rdoKubun0" name="rdoKubun_Ajax" value="1" checked><label for="rdoKubun0">全て</label>
			<input type="radio" id="rdoKubun1" name="rdoKubun_Ajax" value="2" 				><label for="rdoKubun1">店舗非表示</label>
			<input type="radio" id="rdoKubun2" name="rdoKubun_Ajax" value="3" 				><label for="rdoKubun2">企業、店舗非表示</label>
	    </td>
    </tr>
	</table>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType" name="Common_MstReferType"
        value="<%= apintMstReferType %>">
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" name="Select_Common_LogonShiiresakiCd"
        value="<%= aplngLogonShiiresakiCd %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun" name="Select_Common_TenpoKubun"
        value="<%= apintTenpoKbn %>">
    <input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay"
        value="<%= apstrSysDate %>">
    <input type="hidden" id="idSelect_Common_FormId" value="idLayer1" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS" value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="idSelKensakuYearFrom_Ajax_Reset" value="<%=apYear%>" />
    <input type="hidden" id="idSelKensakuMonthFrom_Ajax_Reset" value="<%=cfZeroFmt(apMonth, 2)%>" />
    <input type="hidden" id="idSelKensakuDayFrom_Ajax_Reset" value="<%=cfZeroFmt(apDay, 2)%>" />
    
    <br />
    <img class="img_button" name="Kensaku" style="margin-right: 140px; cursor:pointer;" alt="検索" align="right" src="<%=G_CON_IMG_BTN_SUB_SEARCH%>">
    <img class="img_button" name="nameImgCmdKensakuReset" style="margin-right: 20px; cursor:pointer;" alt="クリア" align="right" src="<%=G_CON_IMG_BTN_SUB_CLEAR%>">
</form>
</div><!-- idLayer1 -->

<div id="idLayer2" style="display:none;">
</div><!-- idLayer2 -->

</div><!-- divAjaxMain -->


<% If xReqFromCal = 1 Then %>
<!--引継ぐ値-->
<script>
    
    //営業所CD
    $("#idEigyoshoSelector_Ajax_InitValue").val($("#idEigyoshoSelector").val().join(","));
    //企業CD
    $("#idKigyoSelector_Ajax_InitValue").val($("#idKigyoSelector").val());
    //店舗CD
    $("#idTenpoSelector_Ajax_InitValue").val($("#idTenpoSelector").val().join(","));
    //配送ﾊﾟﾀｰﾝCD
    $("#idHaisouSelector_Ajax_InitValue").val($("#idHaisouSelector").val());

</script>

<% end if %>

<%
Call asCreateSelectBox()

End Sub
%>
