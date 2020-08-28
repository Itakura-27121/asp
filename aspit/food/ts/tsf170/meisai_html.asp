<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai(ByVal vDisplayMode)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : ByVal vDisplayMode 検索条件表示モード…0: 対象期間項目なし1:対象期間項目あり 2:対象期間項目あり(DL後、戻る押下時) 
'*  備考        : 
'*  更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 15.8.7    出力項目選択レイヤ追加 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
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

	Call asCreateChushutsuConfigHtml(vDisplayMode)
 %>

</div>

</form>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 800px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<div id="idKoumokuSelectLayer" class="PopupWrapper" style="width: 830px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">出力項目選択</div>
		</div>
	</div>
	<div id="idKoumokuSelectLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<div id="divDownloadExecuteHistoryLayer" class="PopupWrapper" style="width: 800px;">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">ダウンロード実行履歴</div>
        </div>
    </div>
    <div id="idDownloadExecuteHistoryMeisai" style="margin-top: 10px;">
    </div>
</div>

<%

End Sub


Sub asCreateChushutsuConfigHtml(ByVal vDisplayMode)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : ByVal vDisplayMode 
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'*              : Rev 17.2.16  IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 17.8.22  No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'*              : Rev 17.8.22  No.17_039 セレクトボックスの横幅を可変から固定に変更 by 松尾
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************

	Dim xDLFileName
	Dim xArchiveType
	Dim xDateType
	Dim xDateKbn
	Dim xDenpyoKbn			'[M_仕入実績DL_検索条件_選択地区].[伝票区分]
	Dim xSelectKigyo		'[M_仕入実績DL_検索条件_選択地区].[選択企業CD]
	Dim xSelectChiku		'[M_仕入実績DL_検索条件_選択地区].[選択地区CD]
	Dim xSelectGyotai		'[M_仕入実績DL_検索条件_選択業態].[選択業態CD]	
	Dim xSelectTenpo		'[M_仕入実績DL_検索条件_選択店舗].[選択店舗CD]
	Dim xSelectBumon		'[M_仕入実績DL_検索条件_選択部門].[選択部門CD]
	Dim xSelectShiiresaki	'[M_仕入実績DL_検索条件_選択仕入先].[選択仕入先CD]
	Dim xSelectKamoku		'[M_仕入実績DL_検索条件_選択科目].[選択科目CD]
	Dim xSelectDaiBunrui	'[M_仕入実績DL_検索条件_選択大分類].[選択大分類CD]
	Dim xSelectChuBunrui	'[M_仕入実績DL_検索条件_選択中分類].[選択中分類CD]
	Dim xTenpoReverse		'[M_仕入実績DL_検索条件].[店舗条件反転フラグ_通常]
	Dim xShokuzaiCodeKubun
	Dim xShokuzaiCodeFrom
	Dim xShokuzaiCodeTo
	Dim xShokuzaiCodeMulti	
	Dim xShokuzaiName
	Dim xShokuzaiBunrui
    Dim xJishaKanriKoumoku
    Dim xTeikyoTimeCode
	Dim xIdx
	apintFcMode = CLng(Right(SESSION("PROCID"),1))

	If vDisplayMode <> P_CON_DISPLAY_PERIOD_OFF Then
        xDateType				    = cfNullToDefault(Request("hidDateType"),2)
	    xDateKbn				    = cfNullToDefault(Request("hidDateKbn"),2)
		apdateTargetDateFrom		= cfNullToDefault(Request("hidDLTargetDateFrom"),cfSetDateTime())
		apdateTargetDateTo			= cfNullToDefault(Request("hidDLTargetDateTo"),cfSetDateTime())
	End If

	If apSearchConfigListFlg = 0 Then
		xArchiveType				= P_CON_PRESS_CAB
		xDenpyoKbn					= 1
		xSelectChiku				= 0
		xSelectGyotai				= 0
		xSelectTenpo				= 0
		xSelectBumon				= 0
		xSelectShiiresaki			= 0
		xSelectKamoku				= 0
		xSelectDaiBunrui			= 0
		xSelectChuBunrui			= 0
		xTenpoReverse				= 0
		xShokuzaiCodeKubun			= 1
		xShokuzaiCodeFrom			= ""
		xShokuzaiCodeTo				= ""
		xShokuzaiName				= ""
		xShokuzaiCodeMulti			= ""
        xJishaKanriKoumoku          = ""
        xTeikyoTimeCode             = 0
	Else
		If vDisplayMode = P_CON_DISPLAY_PERIOD_ON Then
			xArchiveType			= cfNullToDefault(aparrDownloadPatternTbl(3,apintPatternCd_Idx),P_CON_PRESS_CAB)
		ElseIf vDisplayMode = P_CON_DISPLAY_BACK Then
			apintPatternCd_Idx		= cfNullToZero(Request("hidPatternCd_Idx"))
			xDLFileName				= Request("hidDLFileName")
			xArchiveType			= Request("hidArchiveType")

		End If
		xSelectChiku				= cfNullToZero(apSearchConfigListTbl(0,0))
		xSelectGyotai				= cfNullToZero(apSearchConfigListTbl(1,0))
		xSelectTenpo				= cfNullToZero(apSearchConfigListTbl(2,0))
		xSelectBumon				= cfNullToZero(apSearchConfigListTbl(3,0))
		xSelectShiiresaki			= cfNullToZero(apSearchConfigListTbl(4,0))
		xSelectKamoku				= cfNullToZero(apSearchConfigListTbl(5,0))
		xSelectDaiBunrui			= cfNullToZero(apSearchConfigListTbl(6,0))
		xSelectChuBunrui			= cfNullToZero(apSearchConfigListTbl(7,0))
		If xSelectDaiBunrui = "0" Then
			If xSelectChuBunrui = "0" Then
				xShokuzaiBunrui = "0"
			Else
				xShokuzaiBunrui = xSelectChuBunrui
			End If
		Else
			If xSelectChuBunrui = "0" Then
				xShokuzaiBunrui = xSelectDaiBunrui
			Else
				xShokuzaiBunrui = xSelectDaiBunrui & "," & xSelectChuBunrui
			End If		
		End If
		xTenpoReverse				= cfNullToZero(apSearchConfigListTbl(8,0))
		xDenpyoKbn					= cfNullToDefault(apSearchConfigListTbl(9,0),1)
		xShokuzaiCodeKubun			= cfIIF(apSearchConfigListTbl(10,0) = "0","1",apSearchConfigListTbl(10,0))
		xShokuzaiCodeFrom			= apSearchConfigListTbl(11,0)
		xShokuzaiCodeTo				= apSearchConfigListTbl(12,0)
		xShokuzaiName				= apSearchConfigListTbl(13,0)
		xShokuzaiCodeMulti			= cfNullToDefault(apSearchConfigListTbl(14,0),"")
		xSelectKigyo				= cfNullToZero(apSearchConfigListTbl(15,0))
        xJishaKanriKoumoku          = cfNullToDefault(apSearchConfigListTbl(16,0),"")
        xTeikyoTimeCode             = cfNullToZero(apSearchConfigListTbl(17,0))
	End If
%>

<div id="divDownloadConfig" style="width:900px">
	<%If apintPatternMode = 0 Then %>
	<table  class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;width:900px;">
	<colgroup>
		<col width="180px">
		<col width="270px">
		<col width="180px">
		<col width="270px">
	</colgroup>	
	<tr>
		<td class="cell_header cell_center" colspan = "4">
			ダウンロードファイル指定
		</td>
	</tr>	
	<tr>
		<td class="cell_header">
			ダウンロードパターン
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDownLoadPattern" name="selDownLoadPattern" style="width:640px;" onchange="asChangeDownloadPattern(this.value);">
			<% Call csMakeTblList(aparrDownloadPatternTbl, aparrDownloadPatternCnt, 0, 1, apintPatternCd) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			ダウンロードファイル名
		</td>
		<td class="cell_field" colspan="3">
            <input type="text" name="txtDLFileName" id="txtDLFileName" size="30" maxlength="50" value="<%=xDLFileName %>"/>
            <label>(<%=aparrDownloadPatternTbl(2,apintPatternCd_Idx) %>)</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			圧縮形式
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="<%=P_CON_PRESS_CAB %>" name="rdoPressFormat" id="rdoPressFormat_Cab" <% =cfCompareToChecked(P_CON_PRESS_CAB,xArchiveType)%>>
			<label for="rdoPressFormat_Cab" id="lblPressFormat_<%=P_CON_PRESS_CAB %>">CAB形式</label>
			<input type="radio" value="<%=P_CON_PRESS_ZIP %>" name="rdoPressFormat" id="rdoPressFormat_Zip" style="display:none" <% =cfCompareToChecked(P_CON_PRESS_ZIP,xArchiveType)%>>
			<label for="rdoPressFormat_Zip" id="lblPressFormat_<%=P_CON_PRESS_ZIP %>" style="display:none">ZIP形式</label>			
			<input type="radio" value="<%=P_CON_PRESS_OFF %>" name="rdoPressFormat" id="rdoPressFormat_Off" <% =cfCompareToChecked(P_CON_PRESS_OFF,xArchiveType)%>>
			<label for="rdoPressFormat_Off" id="lblPressFormat_<%=P_CON_PRESS_OFF %>">非圧縮</label>			
		</td>
	</tr>
	</table>
	<%End If %>
	
    <div id="divDownloadOption" style="width:900px;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;width:900px;">
		<colgroup>
			<col width="180px">
			<col width="270px">
			<col width="180px">
			<col width="270px">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan = "4">
				ダウンロードデータ抽出条件
			</td>
		</tr>
		<%If vDisplayMode <> P_CON_DISPLAY_PERIOD_OFF Then %>	
		<tr>
			<td class="cell_header">
				対象日付
			</td>
			<td class="cell_field" colspan="3">
				<input type="radio" value="1" name="rdoDateType" id="rdoDateType_1"  <% =cfCompareToChecked(1,xDateType)%>/>
				<label for="rdoDateType_1" id="lblDateType_1">発注日</label>				
				<input type="radio" value="2" name="rdoDateType" id="rdoDateType_2"  <% =cfCompareToChecked(2,xDateType)%>/>
				<label for="rdoDateType_2" id="lblDateType_2"><%=apstrRabel %></label>
				<input type="radio" value="3" name="rdoDateType" id="rdoDateType_3"  <% =cfCompareToChecked(3,xDateType)%>/>
				<label for="rdoDateType_3" id="lblDateType_3">精算仕入日</label>	
                <% If Not apblnUseSoftMerit And apblnDisplayUseDate Then %>
				    <input type="radio" value="4" name="rdoDateType" id="rdoDateType_4"  <% =cfCompareToChecked(4,xDateType)%>/>
				    <label for="rdoDateType_4" id="lblDateType_4">使用日</label>   
                <% End If %>             		
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="2">
				対象期間
			</td>
			<td class="cell_field" colspan="3">
				<input type="radio" value="1" name="rdoDateMode" id="rdoDateMode_1"  <% =cfCompareToChecked(1,xDateKbn)%>/>
				<label for="rdoDateMode_1">単日指定</label>
				<input type="radio" value="2" name="rdoDateMode" id="rdoDateMode_2"  <% =cfCompareToChecked(2,xDateKbn)%>/>
				<label for="rdoDateMode_2">範囲指定</label>				
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<div id="divYearFrom"  style="float:left;" >
	            <% If apstrComType = CON_ASPIT Then %>
    	        <input type="text"  id="dateTargetDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	            maxlength="4"  value="<%=cfYear(apdateTargetDateFrom) %>">年
	            <% Else %>
				<select id="dateTargetDateFrom_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateFrom), NULL) %>
				</select>年
		        <% End If %>	
		        </div>			
				<div id="divDate" style="float:left;">
				<select id="dateTargetDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateFrom), NULL) %>
				</select>月				
				</div>
				<div id="divDateFrom" style="float:left;">
				<select id="dateTargetDateFrom_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateFrom), NULL) %>
				</select>日
				<span id="dateTargetDateFrom_W">　</span>
				<img name="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　	</div>
			　	<div id="divDateTo" style="float:left;">
			　	  ～　
	            <% If apstrComType = CON_ASPIT Then %>
    	        <input type="text"  id="dateTargetDateTo_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	            maxlength="4"  value="<%=cfYear(apdateTargetDateTo) %>">年
	            <% Else %>
				<select id="dateTargetDateTo_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateTo), NULL) %>
				</select>年
		        <% End If %>
				<select id="dateTargetDateTo_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateTo), NULL) %>
				</select>月
				<select id="dateTargetDateTo_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateTo), NULL) %>
				</select>日
				<span id="dateTargetDateTo_W">　</span>
				<img name="imgUpdateDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
				</div>
			</td>		
		</tr>
		<%End If %>	

		<tr>
			<td class="cell_header">
				伝票
			</td>
			<td class="cell_field" colspan="3">
				<input type="radio" value="1" name="rdoDenpyoKbn" id="rdoDenpyoKbn_1"  <% =cfCompareToChecked(1,xDenpyoKbn)%>/>
				<label for="rdoDenpyoKbn_1" id="lblDenpyoKbn_1">全伝票</label>				
				<input type="radio" value="2" name="rdoDenpyoKbn" id="rdoDenpyoKbn_2"  <% =cfCompareToChecked(2,xDenpyoKbn)%>/>
				<label for="rdoDenpyoKbn_2" id="lblDenpyoKbn_2">発注入力分</label>
				<input type="radio" value="3" name="rdoDenpyoKbn" id="rdoDenpyoKbn_3"  <% =cfCompareToChecked(3,xDenpyoKbn)%>/>
				<label for="rdoDenpyoKbn_3" id="lblDenpyoKbn_3">新規伝票(追加伝票+返品伝票)</label>						
				<input type="radio" value="4" name="rdoDenpyoKbn" id="rdoDenpyoKbn_4"  <% =cfCompareToChecked(4,xDenpyoKbn)%>/>
				<label for="rdoDenpyoKbn_4" id="lblDenpyoKbn_4">追加伝票</label>
				<input type="radio" value="5" name="rdoDenpyoKbn" id="rdoDenpyoKbn_5"  <% =cfCompareToChecked(5,xDenpyoKbn)%>/>
				<label for="rdoDenpyoKbn_5" id="lblDenpyoKbn_5">返品伝票</label>	
			</td>
		</tr>
	    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
	    <tr>
		    <td class="cell_header">
				<%If apintFcMode = G_CON_FC_MODE_SEE Then %>
			    企業（R）
			    <%Else %>
			    企業（E）
			    <%End If %>
		    </td>
		    <td class="cell_field" style="padding: 3px;" colspan="3">

			    <select id="idKigyoSelector" name="selKigyo" class="sel_100per">
			    </select>
			    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = xSelectKigyo %>">
			    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
		    </td>
	    </tr>	
	    <% End If %>

	    <tr>
		    <%If Trim(Session("wk_ComType")) <> CON_TENPO Then%>    
		    <td class="cell_header_search" id="idChikuSearch" >
			    地区
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idChikuSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />			    
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idChikuSelector" name="selChiku" size="4" multiple="multiple" style="width:280px">
			    </select>
			    <input type="hidden" id="idChikuSelector_InitValue"     value="<% = xSelectChiku %>">
			    <input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>">
			    <input type="hidden" id="idChikuSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
		    <td class="cell_header_search" id="idGyotaiSearch">
		        業態
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />			 
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idGyotaiSelector" name="selGyotai" size="4" multiple="multiple" style="width:280px">
			    </select>
			    <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = xSelectGyotai %>">
			    <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			    <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">					
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search" id="idTenpoSearch">
			    店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idTenpoSelector" name="selTenpo" size="4" multiple="multiple" style="width:280px">
			    </select>
			    <input type="hidden" id="idTenpoSelector_InitValue"         value="<% = xSelectTenpo %>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
			    <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
			    
			    <input type="checkbox" id="chkSelectTenpo_Reverse" name="chkSelectTenpo_Reverse" value="1" <% =cfCompareToChecked(1,xTenpoReverse)%>>
			    <label for="chkSelectTenpo_Reverse" >選択店舗以外を抽出</label>
		    </td>
		    <%End If %>
		    <td class="cell_header_search" id="idBumonSearch" >
		        部門
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idBumonSelector" />
			    <input type="hidden" class="Id_TenpoSelect" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />			  
		    </td>

		    <td class="cell_field cell_select_field" colspan="3">
                <% If Trim(Session("wk_ComType")) = CON_TENPO Then %>
			        <select id="idBumonSelector" name="selBumon" size="5" multiple="multiple" style="width:100%">
                <% Else %>
                    <select id="idBumonSelector" name="selBumon" size="5" multiple="multiple" style="width:280px">
                <% End If %>
			    </select>
			    <input type="hidden" id="idBumonSelector_InitValue"     value="<% = xSelectBumon %>">
			    <input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>">
			    <input type="hidden" id="idBumonSelector_IdKigyoSelect" value="idKigyoSelector">				
		    </td>	
	    </tr>	
	    <tr>
		    <td class="cell_header_search" id="idShiiresakiSearch" >
			    仕入先
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idShiiresakiSelector" name="selShiiresaki" size="4" multiple="multiple" style="width:280px">
			    </select>
			    <input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = xSelectShiiresaki %>">
			    <input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
		    <td class="cell_header_search" id="idKamokuSearch" >
		        科目
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idKamokuSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />		        
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idKamokuSelector" name="selKamoku" size="4" multiple="multiple" style="width:280px">
			    </select>		
			    <input type="hidden" id="idKamokuSelector_InitValue"     value="<% = xSelectKamoku %>">
			    <input type="hidden" id="idKamokuSelector_ValueType"     value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>">
				<input type="hidden" id="idKamokuSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
	    </tr>				
	    <tr>
	        <td class="cell_header_search" id="idDaiChuBunruiSearch">
	            食材大分類【中分類】
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idDaiChuBunruiSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />		
	        </td>
	        <td class="cell_field" colspan="3">
			    <select id="idDaiChuBunruiSelector" name="idDaiChuBunruiSelector" class="sel_100per" size="4" multiple="multiple" >
			    </select>
				<input type="hidden" id="idDaiChuBunruiSelector_InitValue"    value="<% = xShokuzaiBunrui%>">
				<input type="hidden" id="idDaiChuBunruiSelector_FlagNoSelect" value="1">	        
				<input type="hidden" id="idDaiChuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
	        </td>

	    </tr>
	    <tr>
	        <td class="cell_header">
	            食材コード
	        </td>
	        <td class="cell_field" colspan="3">
	            <input type="text" id="txtShokuzaiCodeFrom" name="txtShokuzaiCodeFrom" style="ime-mode: disabled;" size="20" maxlength ="13" value="<%=xShokuzaiCodeFrom %>"/>
	            <textarea id="txtShokuzaiCodeMulti" name="txtShokuzaiCodeMulti" style="ime-mode: disabled; display:none;" rows="3" cols="16" ><%=Replace(xShokuzaiCodeMulti,",",vbCrLf) %></textarea>
	            ～
	            <input type="text" id="txtShokuzaiCodeTo" name="txtShokuzaiCodeTo" style="ime-mode: disabled;" size="20" maxlength ="13" value="<%=xShokuzaiCodeTo %>"/> 
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_VALUE%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_1" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_VALUE,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_1">値指定</label>
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_MULTI%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_2" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_MULTI,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_2">複数指定</label>
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_MATCH%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_3" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_MATCH,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_3">前方一致</label>	
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_RANGE%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_4" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_RANGE,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_4">範囲指定</label>		    
	        </td>	    
	    </tr>
	    <tr>
	        <td class="cell_header">
	            食材名
	        </td>
	        <td class="cell_field" colspan ="3">
                ＊<input type="text" id="txtShokuzaiName" name="txtShokuzaiName" size ="60" maxlength="50" value="<% = xShokuzaiName%>"/>＊
	        </td>
	    </tr>		
        <% If apblnUseSoftMerit Then %>
        <tr>
            <td class="cell_header">
                メーカー名
            </td>
            <td class="cell_field" colspan ="3">
                ＊<input type="text" id="strJishaKanriKoumoku" name="strJishaKanriKoumoku" size="60" maxlength="50" value="<% cwStr(xJishaKanriKoumoku) %>"/>＊
            </td>
        </tr>
        <%If vDisplayMode <> P_CON_DISPLAY_PERIOD_OFF Then %>
        <tr>
            <td class="cell_header">
                実施日
            </td>
            <td class="cell_field" colspan ="3">
                <% If apstrComType = CON_ASPIT Then %>
                <input type="text" id="dateJisshiDateFrom_Y" aspitdate="true" class="txtNum4" style="vertical-align:middle;" maxlength="4" value=""/>年
                <% Else %>
                <select id="dateJisshiDateFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, "", "") %>
                </select>年
                <% End If %>
                <select id="dateJisshiDateFrom_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, "", "") %>
                </select>月
                <select id="dateJisshiDateFrom_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, "", "") %>
                </select>日
                <span id="dateJisshiDateFrom_W">　</span>
                <img name="imgJisshiDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                　～　
                <% If apstrComType = CON_ASPIT Then %>
                <input type="text" id="dateJisshiDateTo_Y" aspitdate="true" class="txtNum4" style="vertical-align:middle;" maxlength="4" value=""/>年
                <% Else %>
                <select id="dateJisshiDateTo_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, "", "") %>
                </select>年
                <% End If %>
                <select id="dateJisshiDateTo_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, "", "") %>
                </select>月
                <select id="dateJisshiDateTo_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, "", "") %>
                </select>日
                <span id="dateJisshiDateTo_W">　</span>
                <img name="imgJisshiDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <%End If %>
        <tr>
            <td class="cell_header">
                提供時間
            </td>
            <td class="cell_field" colspan ="3">
                <select id="lngTeikyoTime" name="lngTeikyoTime" class="sel_100per">
                <% Call csMakeTblList3(apTeikyoTimeDBResult.RecordTbl, apTeikyoTimeDBResult.RecordCnt, 0, 1, xTeikyoTimeCode, "0", "選択無し") %>
                </select>
            </td>
        </tr>
        <% End If %>
	</table>
	
    <div style="width:900px;">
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
	<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = Request("hidShoriMode") %>"/>
	<input type="hidden" id="hidComType" name="hidComType" value="<% = Trim(Session("wk_ComType")) %>"/>
    <%If apintFcMode = G_CON_FC_MODE_NORMAL Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngLogonKigyoCd %>"/>	    	
	<%ElseIf apintFcMode = G_CON_FC_MODE_SVR Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= 0 %>"/>	    	
    <%End If %>
	<%If apintPatternMode = 0 Then %>
	<%'ダウンロード実行用hidden %>
	<input type="hidden" name="hidDLPatternName" id="hidDLPatternName"/>
	<input type="hidden" name="txtDefaultDLFileName" id="txtDefaultDLFileName" value="<%=aparrDownloadPatternTbl(2,apintPatternCd_Idx) %>"/>
	<input type="hidden" name="hidPatternCd_Idx" id="hidPatternCd_Idx" value="<%=apintPatternCd_Idx%>"/>
	<input type="hidden" name="hidPressFormatName" id="hidPressFormatName"/>
	<input type="hidden" name="hidDateType" id="hidDateType"/>
	<input type="hidden" name="hidDateKbn" id="hidDateKbn"/>
    <input type="hidden" name="hidDLTargetDateFrom" id="hidDLTargetDateFrom"/>
	<input type="hidden" name="hidDLTargetDateTo" id="hidDLTargetDateTo"/>
	<input type="hidden" name="hidDLTargetDate" id="hidDLTargetDate"/>
	<input type="hidden" name="hidDenpyoKbn" id="hidDenpyoKbn"/>
	<input type="hidden" name="hidKigyoSelect" id="hidKigyoSelect"/>
	<input type="hidden" name="hidChikuSelect" id="hidChikuSelect"/>
	<input type="hidden" name="hidGyotaiSelect" id="hidGyotaiSelect"/>
	<input type="hidden" name="hidTenpoSelect" id="hidTenpoSelect"/>
	<input type="hidden" name="hidBumonSelect" id="hidBumonSelect"/>
	<input type="hidden" name="hidShiiresakiSelect" id="hidShiiresakiSelect"/>
	<input type="hidden" name="hidKamokuSelect" id="hidKamokuSelect"/>
	<input type="hidden" name="hidDaiChuBunruiSelect" id="hidDaiChuBunruiSelect"/>
	<input type="hidden" name="hidShokuzaiCode" id="hidShokuzaiCode"/>
	<input type="hidden" name="hidShokuzaiName" id="hidShokuzaiName"/>
    <input type="hidden" name="dateJisshiDateFrom" id="dateJisshiDateFrom"/>
	<input type="hidden" name="dateJisshiDateTo" id="dateJisshiDateTo"/>
	<input type="hidden" name="hidCreateDate" id="hidCreateDate"/>
    <input type="hidden" name="hidBlnItemSoftMerit" id="hidBlnItemSoftMerit" value="<%=cfIIf(apblnItemSoftMerit,1,0)%>"/>
    <%End If %>
    </div>
</div>

<%

End Sub

%>

