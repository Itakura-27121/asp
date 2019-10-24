<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・単位追加・CInt→CLng by 吉村
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xIdx
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div class="global-main">


<div id="divKensaku" name="divKensaku">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="15%">
		<col width="*">
	</colgroup>
	<!--表示件数 -->
	<tr>
		<td colspan="2" align="center" class="cell_searchtitle">
			検索条件
		</td>
	</tr>
	<tr>
	    <td class="cell_header">
		    表示件数
	    </td>
	    <td class="cell_field">
		    <select style="width:80px;" id="idSelKensu" name="selKensu">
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
    <!--出荷確定 -->
    <tr>
		<td class="cell_header">
			出荷確定
		</td>
		<td class="cell_field">
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_KISAI %>"   value="<%=P_CON_KAKUTEI_KISAI %>" checked><label for="rdoShukka_<%=P_CON_KAKUTEI_KISAI %>">済</label>
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_MISAI %>"   value="<%=P_CON_KAKUTEI_MISAI %>"        ><label for="rdoShukka_<%=P_CON_KAKUTEI_MISAI %>">未</label>
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_ALL %>"     value="<%=P_CON_KAKUTEI_ALL %>"          ><label for="rdoShukka_<%=P_CON_KAKUTEI_ALL %>"  >全て</label>
		</td>
    </tr>
    <!--伝票区分 -->
    <tr>
        <td class="cell_header">
	        伝票区分
        </td>
        <td class="cell_field" colspan="3">
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"      value="<%=P_CON_DENPYO_ALL %>" checked><label for="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"    >全て</label>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_HENPIN %>"   value="<%=P_CON_DENPYO_HENPIN %>"     ><label for="rdoDenpyo_<%=P_CON_DENPYO_HENPIN %>" >返品分</label>
	        <br />
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"    value="<%=P_CON_DENPYO_SINKI %>"      ><label for="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"  >新規分</label>
        </td>
    </tr>


	<!--仕入日 -->
    <tr>
		<td class="cell_header">
			仕入日
	        <input type="button" name="btnShiteinashi" id="idbtnShiteinashi" value="指定無し" style="width:100px; height:30px; margin:5px;" onclick="afShiteinashi()" />
		</td>
		<td class="cell_field">
			<table align="left">
			<tr>
				<td>
			        <% '--- 年 %>
			        <% if Trim(CStr(Session("ComType"))) = 1 then %>
                        <input type="text" id="idSelYear" name="selYear" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi();" style="width:75px;">
			        <%Else %>
			            <select id="idSelYear" name="selYear"  style="WIDTH: 75px" onchange="afGetYoubi()">
			                <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), "", false) %>
			            </select>
			        <%End If %>
			        年
			        <% '--- 月 %>
			        <select id="idSelMonth" name="selMonth" style="WIDTH: 60px" onchange="afGetYoubi()">
				        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), "", false) %>
			        </select>
			        月
			        <% '--- 日 %>
			        <select id="idSelDay" name="selDay" style="WIDTH: 60px" onchange="afGetYoubi()">
				        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), "", false) %>
			        </select>
			        日
			        <% '--- 曜日、カレンダ %>
			        <font id="idYoubi"></font>&nbsp;
			        <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender"
				        onclick="csSetCalender('idSelYear','idSelMonth','idSelDay','仕入日','',afGetYoubi,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>');">
		        </td>
			</tr>
			<tr>
				<td colspan="2" valign="middle" style="padding:5px;">
				    <span class="CheckBoxFramePhone">
    			    <input type="checkbox" name="chkIzen" id="idchkIzen" checked></span><label for="idchkIzen">以前を含む</label>
				</td>
			</tr>
		    </table>
		</td>
	</tr>
    <!--店舗名(店舗ログイン時以外) -->
	<%If apstrWkComType <> CON_TENPO Then %>
        <tr>
            <td class="cell_header_search GyotaiSearchAreaOpener" style="cursor:pointer;" nowrap>
	            業態名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idGyotaiSelector" name="selGyotai" style="width:100%;">
	            </select>
	            <input type="hidden" id="idGyotaiSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idGyotaiSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idGyotaiSelector_ValueType"        value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
	            <input type="hidden" id="idGyotaiSelector_NoSelectLabelType"     value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search ChikuSearchAreaOpener" style="cursor:pointer;" nowrap>
	            地区名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idChikuSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idChikuSelector" name="selChiku" style="width:100%;">
	            </select>
	            <input type="hidden" id="idChikuSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idChikuSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idChikuSelector_ValueType"        value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
	            <input type="hidden" id="idChikuSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpener" style="cursor:pointer;" nowrap>
	            店舗名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idTenpoSelector" name="selTenpo" style="width:100%;">
	            </select>
	            <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                <input type="hidden" id="idTenpoSelector_IdGyotaiSelect"   value="idGyotaiSelector">
                <input type="hidden" id="idTenpoSelector_IdChikuSelect"    value="idChikuSelector">
                <input type="hidden" id="idTenpoSelector_DisableAutoLinkage" value="1">
	            <input type="hidden" id="idTenpoSelector_NoSelectLabelType"  value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO %>">
            </td>
        </tr>
    <%Else %>
        <!--店舗ログイン時以外-->
        <tr>
            <td class="cell_header" nowrap>
                店舗名
            </td>
            <td class="cell_field">
                <%=Session("wk_BrcName")%>
            </td>
        </tr>
    <%End If %>
    <!--部門名 -->
    <tr>
	    <td class="cell_header nowrap">
		    部門名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idBumonSelector" name="selBumon" style="width:100%;">
		    </select>
		    <input type="hidden" id="idBumonSelector_InitValue"       value="<% = 0 %>">
		    <input type="hidden" id="idBumonSelector_ValueType"       value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
	        <input type="hidden" id="idBumonSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON %>">
	    </td>
    </tr>
    <!--仕入先名 -->
    <tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" style="cursor:pointer;" nowrap>
		    仕入先名
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" style="width:100%;">
			</select>
		    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
	        <input type="hidden" id="idShiiresakiSelector_NoSelectLabelType"    value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI %>">
        </td>
    </tr>
    <!--配送パターン名 -->
    <tr>
	    <td class="cell_header nowrap">
		    配送ﾊﾟﾀｰﾝ名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idHaisouPatternSelector" name="selHaisouPattern" style="width:100%;">
		    </select>
		    <input type="hidden" id="idHaisouPatternSelector_InitValue"         value="<% = -999 %>">
		    <input type="hidden" id="idHaisouPatternSelector_FlagNoSelect"      value="2">
		    <input type="hidden" id="idHaisouPatternSelector_ValueType"         value="0">
		    <input type="hidden" id="idHaisouPatternSelector_IdShiiresakiSelect"  value="idShiiresakiSelector">
		    <input type="hidden" id="idHaisouPatternSelector_CouplingType"      value=0>
		    <input type="hidden" id="idHaisouPatternSelector_SpecialValueType"  value=1>
	        <input type="hidden" id="idHaisouPatternSelector_SpecialValueLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN %>">
	    </td>
    </tr>
    <!--伝票番号 -->
	<tr>
		<td class="cell_header">
	        伝票番号
            <span id="imgCmdDenpyo" name="imgCmdDenpyo" class="img_button">
                <br />
                <img src="<%= G_CON_IMG_BTN_DENPYO_DISP_S %>" style="width:90px;height:auto;cursor:pointer;">
			</span>
		</td>
        <td class="cell_field">
            <span style="width:150px;">
	            <textarea id="idDenpyoNo" name="txtDenpyoNo" cols="8" rows="3" style="display:none;text-align: right;ime-mode: disabled;width:70px;"></textarea>
                <input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >

                <input type="text" id="idDenpyoNo_From" name="txtDenpyoNo_From" class="txtNum8" maxlength="8" style="vertical-align: middle;">
            </span>

            <span style="vertical-align: top;">
		        &nbsp;～&nbsp;
                <input type="text" id="idDenpyoNo_To" name="txtDenpyoNo_To" class="txtNum8" maxlength="8" style="vertical-align: top;">
	        </span>
	        <br />
            <span style="vertical-align: top;">
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>"  value="<%= P_CON_DENPYO_VALUE %>" checked><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>" >値指定</label>
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>" value="<%= P_CON_DENPYO_VALUES %>"       ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>">複数指定</label>
	            <br />
	            <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>"  value="<%= P_CON_DENPYO_RANGE %>"    	  ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>" >範囲指定</label>
            </span>
        </td>
    </tr>
    <!--摘要(摘要フラグがONの時のみ表示) -->
    <%If apintTekiyoFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            摘要
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>"  value="<%=P_CON_TEKIYO_ALL %>" checked><label for="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>" >全て</label>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"   value="<%=P_CON_TEKIYO_ON %>"         ><label for="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"  >有</label>
	            <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>"  value="<%=P_CON_TEKIYO_OFF %>"        ><label for="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>" >無</label>
            </td>
        </tr>
    <%End If %>
    <!--備考(備考フラグがONの時のみ表示) -->
    <%If apintBikoFlg = 1 Then %>
        <tr>
            <td class="cell_header" nowrap>
	            備考
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ALL %>"  value="<%=P_CON_BIKO_ALL %>" checked><label for="rdoBiko_<%=P_CON_BIKO_ALL %>" >全て</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ON %>"   value="<%=P_CON_BIKO_ON %>"         ><label for="rdoBiko_<%=P_CON_BIKO_ON %>"  >有</label>
	            <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_OFF %>"  value="<%=P_CON_BIKO_OFF %>"        ><label for="rdoBiko_<%=P_CON_BIKO_OFF %>" >無</label>
            </td>
        </tr>
    <%End If %>
    <!--発注差異 -->
    <tr>
        <td class="cell_header" nowrap>
	        発注差異
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ALL %>"  value="<%=P_CON_HACCHU_ALL %>" checked><label for="rdoHacchu_<%=P_CON_HACCHU_ALL %>" >全て</label>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ON %>"   value="<%=P_CON_HACCHU_ON %>"         ><label for="rdoHacchu_<%=P_CON_HACCHU_ON %>"  >有</label>
	        <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_OFF %>"  value="<%=P_CON_HACCHU_OFF %>"        ><label for="rdoHacchu_<%=P_CON_HACCHU_OFF %>" >無</label>
        </td>
    </tr>
    <!--検索/クリアボタン-->
    <tr>
		<td colspan="4" align="right" class="cell_searchtitle" style="padding:5px 5px 5px 5px;">

			<table align="right">
			<tr>
				<td align="right">
					<table width="95px" class="tblResetBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_RESET %>"></td>
						<td>クリア</td>
					</tr>
					</table>
				</td>
				<td>
					<table width="95px" class="tblSearchBtn" align="right">
					<tr>
						<td><img src="<%= G_CON_IMG_ICON_MARK_SEARCH %>" style="width:auto;height:auto;"></td>
						<td>検 索</td>
					</tr>
					</table>
				</td>
			</tr>
			<%If apintDataButtonFlg = 1 Then %>
			<tr>
				<td></td>
				<td align="right">
					<table width="95px" class="tblDataOutputBtn_S" onclick="asExeDataOutput(this);" align="right">
					<tr>
						<td>データ出力</td>
					</tr>
					</table>
				</td>			
			</tr>
			<% End If %>
			</table>
			
		</td>
    </tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"         name="Select_Common_LogonKigyoCd"	   value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">

    <%'店舗ログイン時以外のみ %>
    <%If apstrWkComType <> CON_TENPO Then %>
        <input type="hidden" id="idBumonSelector_IdTenpoSelect"         value="idTenpoSelector">
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" 	value="idTenpoSelector">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
	<%Else %>
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
    <%End If %>
    
    <%'検索条件の非表示フラグ %>
	<input type="hidden" id="hidTekiyoFlg"      value="<%= apintTekiyoFlg %>">
	<input type="hidden" id="hidBikoFlg"        value="<%= apintBikoFlg %>">
	<input type="hidden" id="hidInitDispFlg"    value="0" >
	<input type="hidden" id="hidPatternCd"    value="<%= apPatternCd %>" >
</form>
</div>



<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message_SmartPhone
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; width:100%;">
</div>

<div id="divDenpyo" style="height:auto; width:auto;">
</div>

<div id="divResult" style="height:auto; width:100%;">
</div>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_NoFrame_Param(False)
Call csCreateShiiresakiSearchLayerHtml_NoFrame_Param_TSF030(False)
Call csCreateGyotaiSearchLayerHtml_NoFrame_Param(False)
Call csCreateChikuSearchLayerHtml_NoFrame_Param(False)



'***** common_t用背景div *****
Call csCommonDivHtml_NoFrame()
%>
</div>
<%
End Sub

Sub asCreateHtml_Common_Message_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message_Tablet() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 
'*  備考        :
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:100%; height:200px; vertical-align:middle; text-align:center;"></div>
</div>
<%
End Sub
%>
