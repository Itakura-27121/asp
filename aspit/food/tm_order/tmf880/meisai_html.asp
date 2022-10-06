<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*              : Rev 20.12.17 【保守対応】No.217 臨時配送の設定文言追加対応 by tamura
'*              : Rev 21.12.23 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応（s-1103） by 吉村
'*  　　　　    : Rev 22.9.29  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	Dim xIdx
	
	Dim apYear
	Dim apMonth
	Dim apDay
	
	apYear	= Year(apstrSysDateTime)
    apMonth	= Month(apstrSysDateTime)
    apDay	= Day(apstrSysDateTime)
    
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height: auto; width: 800px">
<form name="frmKensaku" id="idFrmKensaku">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="20%">
            <col width="*">
        </colgroup>
        <!--対象期間-->
        <tr>
            <td class="cell_header2" nowrap>
                対象期間
            </td>
            <td class="cell_field" style="padding: 3px;">
                <% '--- From年 %>
                <select id="idSelKensakuYearFrom" name="selYearFrom" class="selNum5" onchange="afGetYoubiFrom()">
                    <% Call csMakeNumberListStep(apYear - 2, apYear + 2, 1, 4, Cstr(apYear), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetYearFrom" name="selResetYearFrom" value="<%=apYear%>">
                年
                <% '--- From月 %>
                <select id="idSelKensakuMonthFrom" name="selMonthFrom" class="selNum3" onchange="afGetYoubiFrom()">
                    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apMonth, 2), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetMonthFrom" name="selResetMonthFrom" value="<%=apMonth%>">
                月
                <% '--- From日 %>
                <select id="idSelKensakuDayFrom" name="selDayFrom" class="selNum3" onchange="afGetYoubiFrom()">
                    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apDay, 2), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetDayFrom" name="selResetDayFrom" value="<%=apDay%>">
                日
                <% '--- From曜日、カレンダ %>
                <span id="idSelKensakuYoubiFrom"></span>&nbsp;
                <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
                    onclick="csSetCalender('idSelKensakuYearFrom','idSelKensakuMonthFrom','idSelKensakuDayFrom','対象期間','',afGetYoubiFrom,'<%= Cint(apYear) - 2 %>','<%= Cint(apYear) + 2%>',10,100);">
                <label>
                    を含む６週間</label>
            </td>
        </tr>
        <!--営業所名 -->
        <tr>
            <td class="cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki" nowrap>
                営業所名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idEigyoshoSelector" name="selEigyosho" size="5" multiple style="width:99%;">
                </select>
                <input type="hidden" id="idEigyoshoSelector_InitValue" value="<% = 0 %>">
                <input type="hidden" id="idEigyoshoSelector_FlagNoSelect" value="1">
            </td>
        </tr>
        <!--企業名 -->
        <tr>
            <td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki" nowrap>
                企業名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idKigyoSelector" name="selKigyo" class="sel_MeisaiTenpo">
                </select>
                <input type="hidden" id="idKigyoSelector_InitValue" value="<% = 0 %>">
                <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
            </td>
        </tr>
        <!--店舗 -->
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" nowrap>
                店舗名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idTenpoSelector" name="selTenpo" class="" size="5" multiple style="width:99%;">
                </select>
                <input type="hidden" id="idTenpoSelector_InitValue" value="<% = 0 %>">
                <input type="hidden" id="idTenpoSelector_FlagNoSelect" value="1">
                <input type="hidden" id="idTenpoSelector_ValueType" value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO %>">
                <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
            </td>
        </tr>
        <!--配送パターン -->
        <tr>
            <td class="cell_header2">
                配送パターン
            </td>
            <td class="cell_field" style="padding: 3px;">
                <select id="idHaisouSelector" name="selHaiso" class="sel_MeisaiTenpo">
                </select>
                <input type="hidden" id="idHaisouSelector_InitValue" value="<% = 0 %>">
                <input type="hidden" id="idHaisouSelector_ValueType" value="<% = G_CON_S_HAISOPATTERN_SELECT_VALUE_TYPE_CODE %>">
                <input type="hidden" id="idHaisouSelector_IdKigyoSelect" value="idKigyoSelector">
                <input type="hidden" id="idHaisouSelector_NoneSelectedBool" value="1">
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
    <input type="hidden" id="idSelect_Common_FormId" value="divKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS" value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="idSelKensakuYearFrom_Reset" value="<%=apYear%>" />
    <input type="hidden" id="idSelKensakuMonthFrom_Reset" value="<%=cfZeroFmt(apMonth, 2)%>" />
    <input type="hidden" id="idSelKensakuDayFrom_Reset" value="<%=cfZeroFmt(apDay, 2)%>" />
    
    <!-- 14.04.09 add -->
    <input type="hidden" id="idhidInterval" />
   
    <table width="100%">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="nameImgCmdMeisaiReset" id="nameImgCmdMeisaiReset"/>
			</td>
		</tr>
	</table>
</form>
</div>

<br />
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
<div id="divMeisai" style="height: auto; width:800px;">
</div>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 1000px;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="idLayerClose" name="nameLayerClose" class="img_right" style="cursor:pointer;" onclick="">
    <div class = "common_search_div_title">
        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
        <div class="divTitleBox3">休日・追加配送・締時間設定</div>
    </div>
    <div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
    </div>
    
</div>

<%' 受注日設定 ##########################################################################################%>
<div id="idSet1" class="PopupWrapperSecond" style="width:600px;">
    <div style="margin-top:10px; margin-right:0px">
	    <IMG name="idJuchuCloseImg" class="" alt="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
	    <div class = "common_search_div_title">
	        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	        <div class="divTitleBox3" style="text-align:left">受注日設定</div>
	    </div>
    </div>	
	
    <table style="width: 450px; margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header cell_center" style="width:300px;">受注日</td>
		    <td class="cell_header cell_center">締時間</td>
	    </tr>
	    <tr>
            <td class="cell_field cell_center" style="padding: 3px;">
                <% '--- From年 %>
                <select id="idSelKensakuYearFrom_JuchuAjax" name="selYearFrom_JuchuAjax" class="selNum5" onchange="afGetYoubiFrom_JuchuAjax()">
                    <% Call csMakeNumberListStep(Cint(apYear), Cint(apYear) + 2, 1, 4, Cint(apYear), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetYearFrom_JuchuAjax" name="selResetYearFrom_JuchuAjax" value="">
                年
                <% '--- From月 %>
                <select id="idSelKensakuMonthFrom_JuchuAjax" name="selMonthFrom_JuchuAjax" class="selNum3" onchange="afGetYoubiFrom_JuchuAjax()">
                    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apMonth, 2), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetMonthFrom_JuchuAjax" name="selResetMonthFrom_JuchuAjax" value="">
                月
                <% '--- From日 %>
                <select id="idSelKensakuDayFrom_JuchuAjax" name="selDayFrom_JuchuAjax" class="selNum3" onchange="afGetYoubiFrom_JuchuAjax()">
                    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apDay, 2), Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetDayFrom_JuchuAjax" name="selResetDayFrom_JuchuAjax" value="">
                日
                <% '--- From曜日、カレンダ %>
                <span id="idSelKensakuYoubiFrom_JuchuAjax"></span>&nbsp;
            </td>
	        <td class="cell_field cell_center" style="padding: 3px;">
	            <select id="idKensakuJuchuDate" name="selYearFrom" class="selNum5" style="width:110px;">
	                <option value="emptyData"></option>
	                <option value="04:30">04:30</option>
                    <option value="05:00">05:00</option>
                    <option value="07:00">07:00</option>
                    <option value="07:30">07:30</option>
                    <option value="08:00">08:00</option>
                    <option value="08:30">08:30</option>
                    <option value="09:00">09:00</option>
                    <option value="09:30">09:30</option>
                    <option value="10:00">10:00</option>
                    <option value="10:30">10:30</option>
                    <option value="11:00">11:00</option>
                    <option value="11:30">11:30</option>
                    <option value="12:00">12:00</option>
                    <option value="12:30">12:30</option>
                    <option value="13:00">13:00</option>
                    <option value="13:30">13:30</option>
                    <option value="14:00">14:00</option>
                    <option value="14:30">14:30</option>
                    <option value="15:00">15:00</option>
                    <option value="15:30">15:30</option>
                    <option value="16:00">16:00</option>
                    <option value="16:30">16:30</option>
                    <option value="17:00">17:00</option>
                    <option value="17:30">17:30</option>
                    <option value="18:00">18:00</option>
                    <option value="18:30">18:30</option>
                    <option value="19:00">19:00</option>
                    <option value="19:30">19:30</option>
                    <option value="20:00">20:00</option>
                    <option value="20:30">20:30</option>
                    <option value="21:00">21:00</option>
                    <option value="21:30">21:30</option>
                    <option value="22:00">22:00</option>
                    <option value="22:30">22:30</option>
                    <option value="23:00">23:00</option>
                    <option value="23:30">23:30</option>
                    <option value="00:00">24:00（00:00）</option>
                    <option value="00:30">24:30（00:30）</option>
                    <option value="01:00">25:00（01:00）</option>
                    <option value="01:30">25:30（01:30）</option>
                    <option value="02:00">26:00（02:00）</option>
                    <option value="02:30">26:30（02:30）</option>
                    <option value="03:00">27:00（03:00）</option>
                    <option value="03:30">27:30（03:30）</option>
                    <option value="04:00">28:00（04:00）</option>
	            </select>
	            
	        </td>
	    </tr>
    </table>
    
    <input type="hidden" id="idKensakuJuchuDate-TempID" value="" />

    <div style="float:left; margin-left:10px; margin-top:10px; padding:0px;">
        <img name="idKensakuJuchuDateSettingImg" id="idKensakuJuchuDateSettingImg" class="" alt="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="" style="cursor:pointer;">
    </div>
    <div style="clear:both; float:left; width:400px; margin-top:-20px; margin-left:-5px;"><span class="Attention">※基本の締時間を使用する場合は、空白で設定してください。</span></div>
    <div style="clear:both; float:left; width:400px; margin-top:-6px; margin-left:-5px;"><span class="Attention">　　※締の対象納品日の最大日数は、4週間(28日)となっております。</span></div>

</div><!-- idSet1 -->
<%' 締時間設定 ##########################################################################################%>
<div id="idSet2" class="PopupWrapperSecond" style="width:400px;">
    <div style="margin-top:10px; margin-right:10px">
	    <IMG name="idShimeCloseImg" class="" alt="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
        <div class = "common_search_div_title">
            <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
            <div class="divTitleBox3" style="text-align:left">締時間設定</div>
        </div>
    </div>	
	
    <table style="margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header cell_center" colspan="3">締時間</td>
	    </tr>
	    <tr>
	        <td class="cell_field" style="padding: 3px;" colspan="3">
	            <select id="idKensakuShimeTime" name="selYearFrom" class="selNum5" style="width:110px;">
	                <option value="emptyData"></option>
	                <option value="04:30">04:30</option>
                    <option value="05:00">05:00</option>
                    <option value="07:00">07:00</option>
                    <option value="07:30">07:30</option>
                    <option value="08:00">08:00</option>
                    <option value="08:30">08:30</option>
                    <option value="09:00">09:00</option>
                    <option value="09:30">09:30</option>
                    <option value="10:00">10:00</option>
                    <option value="10:30">10:30</option>
                    <option value="11:00">11:00</option>
                    <option value="11:30">11:30</option>
                    <option value="12:00">12:00</option>
                    <option value="12:30">12:30</option>
                    <option value="13:00">13:00</option>
                    <option value="13:30">13:30</option>
                    <option value="14:00">14:00</option>
                    <option value="14:30">14:30</option>
                    <option value="15:00">15:00</option>
                    <option value="15:30">15:30</option>
                    <option value="16:00">16:00</option>
                    <option value="16:30">16:30</option>
                    <option value="17:00">17:00</option>
                    <option value="17:30">17:30</option>
                    <option value="18:00">18:00</option>
                    <option value="18:30">18:30</option>
                    <option value="19:00">19:00</option>
                    <option value="19:30">19:30</option>
                    <option value="20:00">20:00</option>
                    <option value="20:30">20:30</option>
                    <option value="21:00">21:00</option>
                    <option value="21:30">21:30</option>
                    <option value="22:00">22:00</option>
                    <option value="22:30">22:30</option>
                    <option value="23:00">23:00</option>
                    <option value="23:30">23:30</option>
                    <option value="00:00">24:00（00:00）</option>
                    <option value="00:30">24:30（00:30）</option>
                    <option value="01:00">25:00（01:00）</option>
                    <option value="01:30">25:30（01:30）</option>
                    <option value="02:00">26:00（02:00）</option>
                    <option value="02:30">26:30（02:30）</option>
                    <option value="03:00">27:00（03:00）</option>
                    <option value="03:30">27:30（03:30）</option>
                    <option value="04:00">28:00（04:00）</option>
	            </select>
	        </td>
	    </tr> 
    </table>
    <input type="hidden" id="idKensakuShimeTime-TempID" value="" />
    <div style="float:left; margin-left:10px; margin-top:10px; padding:0px;">
        <img name="idKensakuShimeTimeSettingImg" id="idKensakuShimeTimeSettingImg" class="img_button" alt="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="" style="cursor:pointer;">
    </div>
</div><!-- idSet2 -->
<%' 休日設定 ##########################################################################################%>
<div id="idSet3" class="PopupWrapperSecond">

    <div style="margin-top:10px; margin-right:0px">
	    <IMG name="idQjitsuCloseImg" class="" alt="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
	    <div class = "common_search_div_title">
	        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	        <div class="divTitleBox3" style="text-align:left">休日設定</div>
	    </div>
    </div>	
	
    <table style="width: 470px; margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header cell_center" style="width:350px; padding-left:50px;" colspan="1">休日期間</td>
	    </tr>
	    <tr>
            <td class="cell_field" style="padding: 3px;">
                &nbsp;&nbsp;&nbsp;<span id="idQjitsuNohinbi" style="font-size:13px;"></span>
                <% '--- From年 %>
                <select id="idSelKensakuYearFrom_QjitsuAjax" name="selYearFrom_QjitsuAjax" class="selNum5" onchange="afGetYoubiFrom_QjitsuAjax()">
                </select>
                <input type="hidden" id="idSelKensakuResetYearFrom_QjitsuAjax" name="selResetYearFrom_QjitsuAjax" value="">
                年
                <% '--- From月 %>
                <select id="idSelKensakuMonthFrom_QjitsuAjax" name="selMonthFrom_QjitsuAjax" class="selNum3" onchange="afGetYoubiFrom_QjitsuAjax()">
                    <% Call csMakeNumberListStep(1, 12, 1, 2, Null, Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetMonth_QjitsuAjax" name="selResetMonthFrom_QjitsuAjax" value="">
                月
                <% '--- From日 %>
                <select id="idSelKensakuDayFrom_QjitsuAjax" name="selDayFrom_QjitsuAjax" class="selNum3" onchange="afGetYoubiFrom_QjitsuAjax()">
                    <% Call csMakeNumberListStep(1, 31, 1, 2, Null, Null, false) %>
                </select>
                <input type="hidden" id="idSelKensakuResetDay_QjitsuAjax" name="selResetDayFrom_QjitsuAjax" value="">
                日
                <% '--- From曜日、カレンダ %>
                <span id="idSelKensakuYoubiFrom_QjitsuAjax"></span>&nbsp;
            </td>
	    </tr>
    </table>
    <input type="hidden" id="idKensakuQjitsu-TempID" value="" />
    <input type="hidden" id="idKensakuQjitsu-NohinBi" value="" />

    <div style="float:left; margin-left:10px; margin-top:10px; padding:0px;">
        <img name="idKensakuQjitsuSettingImg" id="idKensakuQjitsuSettingImg" class="" alt="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="" style="cursor:pointer;">
    </div>
</div><!-- idSet3 -->

<input type="hidden" id="idhidUpDownJuchuDate" value="" />
<input type="hidden" id="idhidUpdatedShimeTime" value="" />
<input type="hidden" id="hidShimejikan1" value="" />
<input type="hidden" id="hidShimejikan2" value="" />
<input type="hidden" id="hidShimejikan3" value="" />
<input type="hidden" id="hidShimejikan4" value="" />
<input type="hidden" id="hidShimejikan5" value="" />
<input type="hidden" id="hidShimejikan6" value="" />
<input type="hidden" id="hidShimejikan7" value="" />

<div class="nodisp">
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_KYUJITSU_GRAY) %>" src="<%=G_CON_IMG_ICON_TMF_KYUJITSU%>" />
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_KYUJITSU) %>" src="<%=G_CON_IMG_ICON_TMF_KYUJITSU_GRAY%>" />
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY) %>" src="<%=G_CON_IMG_ICON_TMF_TUIKAHAISO%>" />
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_TUIKAHAISO) %>" src="<%=G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY%>" />
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_SHIMETIME_GRAY) %>" src="<%=G_CON_IMG_ICON_TMF_SHIMETIME%>" />
    <img id="<%= afGetImgId(G_CON_IMG_ICON_TMF_SHIMETIME) %>" src="<%=G_CON_IMG_ICON_TMF_SHIMETIME_GRAY%>" />
</div>

<%
End Sub

Function afGetImgId(ByVal vSrc)
'************************************************************************
'*  関数名      : Function afGetImgId()
'*  機能概要    : 画像IDの取得
'*  引数        : ByVal vSrc 画像ソース
'*  戻り値      : 画像ID
'*  備考        : 
'*  更新履歴    : Rev 21.12.23 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応（s-1103） by 吉村
'************************************************************************
Dim xLngStart
Dim xFileName
    xLngStart = InStrRev(vSrc, "/") + 1
    xFileName = Mid(vSrc, xLngStart)
    afGetImgId = "idImg_" & Mid(xFileName, 1, Len(xFileName) - 4)
End Function


Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
%>
