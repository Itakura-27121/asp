<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xIdx
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="20%">
		<col width="*">
	</colgroup>
	<tr>
        <td class="cell_header_tm2" nowrap>
            対象期間
        </td>
		<td class="cell_field_tm" style="padding: 3px;">
			<select id="dateTaishoKikan_Y" aspitdate="true" class="selNum5 selheight_22">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoKikan), NULL) %>
			</select>年
			<select id="dateTaishoKikan_M" aspitdate="true" class="selNum3 selheight_22">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoKikan), NULL) %>
			</select>月
			<select id="dateTaishoKikan_D" aspitdate="true" class="selNum3 selheight_22">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoKikan), NULL) %>
			</select>日
			<span id="dateTaishoKikan_W">　</span>
			<img name="imgTaishoKikan_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		    を含む６週間
		</td>
	</tr>
	<!--配送部門名 -->
    <%If apstrWkComType <> CON_TENPO Then
        '※店舗（配送部門）ログイン時は、非表示%>
	    <tr>
		    <td class="cell_header_tm2 nowrap">
			    配送部門名
		    </td>
		    <td class="cell_field_tm" style="padding: 3px;">
			    <select id="idHaisoBumonSelector" name="selHaisoBumon" class="sel_MeisaiTenpo">
			    </select>
			    <input type="hidden" aspitignore="true" id="idHaisoBumonSelector_InitValue"       value="<% = 0 %>">
			    <input type="hidden" aspitignore="true" id="idHaisoBumonSelector_FlagNoSelect"    value="0">
			    <input type="hidden" aspitignore="true" id="idHaisoBumonSelector_ValueType"       value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" aspitignore="true" id="idHaisoBumonSelector_ThisTenpoKubun"  value="<% = G_CON_TENPO_KBN_HAISOU %>">
		    </td>
	    </tr>
    <%End If %>
	<!--地区名 -->
	<tr>
		<td class="cell_header_tm2">
			地区名
		</td>
		<td class="cell_field_tm" style="padding: 3px;">
		    <select id="idChikuSelector" name="selChiku" style="width:250px;" size="4" multiple>
		    </select>
		    <input type="hidden" aspitignore="true" id="idChikuSelector_InitValue"       value="0">
		    <input type="hidden" aspitignore="true" id="idChikuSelector_FlagNoSelect"    value="1">
		    <input type="hidden" aspitignore="true" id="idChikuSelector_ValueType"       value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idChikuName" value="" />
	    </td>
    </tr>
	<!--店舗名 -->
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpenerSecond" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field_tm" style="padding: 3px;">
		    <select id="idTenpoSelector" name="selTenpo" style="width:250px;" size="4" multiple>
		    </select>
			<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"        value="0">
			<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"     value="1">
			<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" aspitignore="true" id="idTenpoSelector_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
			<input type="hidden" id="idTenpoName" value="" />
		</td>
    </tr>
	<!--配送パターン -->
	<tr>
		<td class="cell_header_tm2">
			配送パターン
		</td>
		<td class="cell_field_tm" style="padding: 3px;">
			<select id="idHaisoSelector" name="selHaiso" class="sel_MeisaiTenpo">
                <%For xIdx = 0 to UBound(aparrHaiso_Pattern, 2) %>
                    <%If CStr(aparrHaiso_Pattern(1, xIdx)) = "0" Then %>
                        <option value="<%= aparrHaiso_Pattern(1, xIdx) %>" selected><%= aparrHaiso_Pattern(2, xIdx) %></option>
                    <%Else %>
                        <option value="<%= aparrHaiso_Pattern(1, xIdx) %>" ><%= aparrHaiso_Pattern(2, xIdx) %></option>
                    <%End If %>
                <%Next %>
			</select>
			<input type="hidden" id="idHaisoPatternName" value="" />
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<input type="hidden" aspitignore="true" id="idHaisoCdJoin"   value="<%=apstrHaiso_PatternCdJoin %>" />
	<input type="hidden" aspitignore="true" id="idHaisoNmJoin"   value="<%=apstrHaiso_PatternNmJoin %>" />
    
    <input type="hidden" id="hidSelectCalYear"  value="" />
    <input type="hidden" id="hidSelectCalMonth" value="" />
    <input type="hidden" id="hidSelectCalDay"   value="" />

    <input type="hidden" id="idhidInterval" />
    <input type="hidden" id="idhidKensakuCalYMD" />

    <%If apstrWkComType = CON_TENPO Then%>
        <input type="hidden" id="idHaisoBumonSelector" value="<%=xLoginHaisoBumonIdx %>" />
    <%End If %>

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
' レイヤー
'--------------------------------------------------
'新規登録レイヤー%>
<div id="idInsertLayer" class="PopupWrapper" style="width: 1000px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class = "common_search_div_title">
        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
        <div class="divTitleBox3">休日・追加配送・締時間設定</div>
    </div>
	<div id="idInsertLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
Dim xSysYear
Dim xSysMonth
Dim xSysDay

xSysYear       = cfYear(cfSetDatetime())
xSysMonth      = cfMonth(cfSetDatetime())
xSysDay        = cfDay(cfSetDatetime())

' 発注日設定 ##########################################################################################%>
<div id="idHacchubiSettei" class="PopupWrapperSecond" style="width:600px;">
    <div style="margin-top:10px; margin-right:0px">
	    <IMG name="idHacchuCloseImg" class="" alt="閉じる" title="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
	    <div class = "common_search_div_title">
	        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	        <div class="divTitleBox3" style="text-align:left">発注日設定</div>
	    </div>
    </div>	
	
    <table style="width: 450px; margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header_tm cell_center" style="width:300px;">発注日</td>
		    <td class="cell_header_tm cell_center">締時間</td>
	    </tr>
	    <tr>
            <td class="cell_field_tm cell_center" style="padding: 3px;">
                <% '--- 年 %>
                <select id="dateHacchubi_Y" class="selNum5 selheight_22">
                    <% Call csMakeNumberList(xSysYear, P_CON_MAX_YEAR, 4, xSysYear, Null) %>
                </select>
                年
                <% '--- 月 %>
                <select id="dateHacchubi_M" class="selNum3 selheight_22">
                    <% Call csMakeNumberList(1, 12, 2, xSysMonth, Null) %>
                </select>
                月
                <% '--- 日 %>
                <select id="dateHacchubi_D" class="selNum3 selheight_22">
                    <% Call csMakeNumberList(1, 31, 2, xSysDay, Null) %>
                </select>
                日
                <% '--- From曜日、カレンダ %>
                <span id="dateHacchubi_W">　</span>
                <!--再表示時の初期値用hidden-->
                <input type="hidden" id="hidDefaultSelYear" name="hidDefaultSelYear" value="<%=xSysYear %>"/>
                <input type="hidden" id="hidDefaultSelMonth" name="hidDefaultSelMonth" value="<%=xSysMonth %>"/>
                <input type="hidden" id="hidDefaultSelDay" name="hidDefaultSelDay" value="<%=xSysDay %>"/>
                <!--入力チェック用hidden-->
                <input type="hidden" id="hidHaisoShiteibi" name="hidHaisoShiteibi" value=""/>
                <!--WK更新用hidden-->
                <input type="hidden" id="hidSelKensakuHacchubi" name="selResetYearFrom_JuchuAjax" value=""/>
            </td>
	        <td class="cell_field_tm cell_center" style="padding: 3px;">
	            <select id="idKensakuHacchuShimejikan" class="selNum5 selheight_22" style="width:110px;">
	                <option value=""></option>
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
    
    <input type="hidden" id="idKensakuHacchuDate-TempID" value="" />
    <input type="hidden" id="idhidUpdatedShimeTime" value="" />
    <input type="hidden" id="hidShimejikanData" value="" />

    <div style="float:left; margin-left:10px; margin-top:10px; padding:0px;">
        <img name="idKensakuHacchuDateSettingImg" id="idKensakuHacchuDateSettingImg" class="" alt="設定" title="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="asSetLayerDisplay(this);" style="cursor:pointer;">
    </div>
    <div style="clear:both; float:left; width:400px; margin-top:-10px; margin-bottom:5px;"><span class="Attention">※基本の締時間を使用する場合は、空白で設定してください。</span></div>
</div><!-- idHacchubiSettei -->

<%' 締時間設定 ##########################################################################################%>
<div id="idShimejikanSettei" class="PopupWrapperSecond" style="width:400px;">
    <div style="margin-top:10px; margin-right:10px">
	    <IMG name="idShimeCloseImg" class="" alt="閉じる" title="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
        <div class = "common_search_div_title">
            <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
            <div class="divTitleBox3" style="text-align:left">締時間設定</div>
        </div>	
    </div>	
	
    <table style="margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header_tm cell_center" colspan="3">締時間</td>
	    </tr>
	    <tr>
	        <td class="cell_field_tm" style="padding: 3px;" colspan="3">
	            <select id="idKensakuShimeTime" name="selYearFrom" class="selNum5 selheight_22" style="width:110px;">
	                <option value=""></option>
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
        <img name="idKensakuShimeTimeSettingImg" id="idKensakuShimeTimeSettingImg" class="img_button" alt="設定" title="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="asSetLayerDisplay(this);">
    </div>
</div><!-- idShimejikanSettei -->

<%' 休日設定 ##########################################################################################%>
<div id="idKyujituSettei" class="PopupWrapperSecond">

    <div style="margin-top:10px; margin-right:0px">
	    <IMG name="idQjitsuCloseImg" class="" alt="閉じる" title="閉じる" align="right" src="<%=G_CON_IMG_BTN_CLOSE_LAYER%>" style="cursor:pointer;" onclick="cfClosePopupSecond();"> 
	    <div class = "common_search_div_title">
	        <div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	        <div class="divTitleBox3" style="text-align:left">休日設定</div>
	    </div>	
    </div>	
	
    <table style="width: 470px; margin-left:30px; margin-top:10px; float:left;">
	    <tr>
		    <td class="cell_header_tm cell_center" style="width:350px; padding-left:50px;" colspan="1">休日期間</td>
	    </tr>
	    <tr>
            <td class="cell_field_tm">
                <span class="selheight_22" id="idLblKyujitsuNohinbi" ></span>
                <% '--- 年 %>
                <select id="dateKyujitu_Y" class="selNum5 selheight_22">
                </select>
                年
                <% '--- 月 %>
                <select id="dateKyujitu_M" class="selNum3 selheight_22">
                    <% Call csMakeNumberList(1, 12, 2, xSysMonth, Null) %>
                </select>
                月
                <% '--- 日 %>
                <select id="dateKyujitu_D" class="selNum3 selheight_22">
                    <% Call csMakeNumberList(1, 31, 2, xSysDay, Null) %>
                </select>
                日
                <% '--- 曜日%>
                <span id="dateKyujitu_W"></span>&nbsp;
                <!--入力チェック用hidden-->
                <input type="hidden" id="hidKyujituShiteibi" name="hidKyujituShiteibi" value="" />
            </td>
	    </tr>
    </table>
    <input type="hidden" id="idKensakuKyujitsu-TempID" value="" />
    <input type="hidden" id="idKensakuKyujitsu-Kikan" value="" />

    <div style="float:left; margin-left:10px; margin-top:10px; padding:0px;">
        <img name="idKensakuKyujitsuSettingImg" id="idKensakuKyujitsuSettingImg" class="" alt="設定" title="設定" src="<%=G_CON_IMG_BTN_SUB_SETTEI %>" onclick="asSetLayerDisplay(this);" style="cursor:pointer;">
    </div>
</div><!-- idKyujituSettei -->

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(true)

End Sub
%>
