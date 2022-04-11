<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*              : Rev 15.1.14  データ修正不可時食材表示機能追加(不具合対応) by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*				: Rev 22.4.11   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
	Dim xIdx
	
	'【食材金額カンマ表示用】
	Dim xFurikaeKingaku
	'【ﾒﾆｭｰ金額カンマ表示用】
	Dim xBaika
	Dim xBaikaKingaku
	Dim xGenka
	Dim xGenkaKingaku
	
	''カレンダー非表示に利用
	Dim xDisabledClass
	Dim xLayerFMClass
	Dim xLayerMTClass
	Dim xLayerMSClass
		
	'初期表示日
    Dim xYear	'年
    Dim xMonth	'月
    Dim xDay	'日

	Dim xSelect
	Dim xDisplay

	Dim xGetsudo
	Dim xKitenDay
	Dim xEndDay
	Dim xTempDay

    Dim xMotoTenpoCd
    Dim xSakiTenpoCd

	Dim xMotoBumonCd
	Dim xSakiBumonCd
	xYear	= Year(apstrStartUpDateTime)
	xMonth	= Month(apstrStartUpDateTime)
    xDay	= Day(apstrStartUpDateTime)
    
    If xFurikaeDenpyouHFCnt <> 0 Then
	    xYear	= Year(xFurikaeDenpyouHFTbl(1,0))
	    xMonth	= Month(xFurikaeDenpyouHFTbl(1,0))
        xDay	= Day(xFurikaeDenpyouHFTbl(1,0))
	End If
  
	If xFurikaeDenpyouHFCnt <> 0 Then
		if CLng(xFurikaeDenpyouHFTbl(17,0))=2 then
			xDisplay="block"
		else  
			xDisplay="none"
		end if
	else
		xDisplay="none"
	end if

	xGetsudo=Left(DateAdd("m",2,apstrShimeNengetsu + "/01"),7)
	Call csGetGetudoDate(xGetsudo, apintKessanDay, apintGatsudoFlg, xTempDay, xEndDay)

	xGetsudo=Left(DateAdd("m",1,apstrShimeNengetsu + "/01"),7)
	Call csGetGetudoDate(xGetsudo, apintKessanDay, apintGatsudoFlg, xKitenDay, xTempDay)

    If xFurikaeDenpyouHFCnt <> 0 Then
        xMotoTenpoCd = xFurikaeDenpyouHFTbl(4,0)
        xSakiTenpoCd = xFurikaeDenpyouHFTbl(7,0)
    End If
	
	If xFurikaeDenpyouHFCnt <> 0 Then
		apstrMessage = ""
		if xKitenDay>xFurikaeDenpyouHFTbl(1,0) then
			apstrMessage = "在庫締済みの為、登録・修正できません"
		end if

		if xEndDay<xFurikaeDenpyouHFTbl(1,0) then
			apstrMessage = "在庫締対象期間外の為、登録・修正できません"
		end if
	end if

	response.write "<span style='color:red;'><b>" & apstrMessage & "</b></span>"
	
	If Request("TransitFlag") = "1" Then
		xMotoTenpoCd = cfRequestToCLng("MotoTenpo",0)
		xSakiTenpoCd = cfRequestToCLng("SakiTenpo",0)
		xMotoBumonCd = cfRequestToCLng("MotoBumon",0)
		xSakiBumonCd = cfRequestToCLng("SakiBumon",0)
		xYear	= Year(cfRequestToCStr("Furikaebi"))
		xMonth	= Month(cfRequestToCStr("Furikaebi"))
		xDay	= Day(cfRequestToCStr("Furikaebi"))		
	End If
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' Div④領域
'--------------------------------------------------
%>
<!--店舗区分-->
<Div id="idDivFurikaeMotoTenpoSelector_TenpoKbn" style="display:none"><input type="hidden" id="idFurikaeMotoTenpoSelector_TenpoKbn" value=""></div>

<!--店舗CD (振替元)-->
<Div id="idDivFurikaeMotoTenpoSelector_TenpoCd" style="display:none"><input type="hidden" id="idFurikaeMotoTenpoSelector_TenpoCd" value="<%=xMotoTenpoCd%>"></div>
<!--店舗CD (振替先)-->
<Div id="idDivFurikaeSakiTenpoSelector_TenpoCd" style="display:none"><input type="hidden" id="idFurikaeSakiTenpoSelector_TenpoCd" value="<%=xSakiTenpoCd%>"></div>


<!--振替先店舗変更時、判定用-->
<Div id="idDivHenkouMotoTenpoSelector_TenpoKbn" style="display:none">
    <!--店舗区分 (変更元)-->
    <input type="hidden" id="idHenkouMotoTenpoSelector_TenpoKbn">
    <!--FC区分 (変更元)-->
    <input type="hidden" id="idHenkouMotoTenpoSelector_FCKbn">
    <!--M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ(変更元)-->
    <input type="hidden" id="idFurikaeHonbuTankaHyoujiFlg">

</div>

<Div id="idDivHenkouSakiTenpoSelector_TenpoKbn" style="display:none">
    <!--店舗区分 (変更先)-->
    <input type="hidden" id="idHenkouSakiTenpoSelector_TenpoKbn">
    <!--FC区分 (変更先)-->
    <input type="hidden" id="idHenkouSakiTenpoSelector_FCKbn">
    <!--M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ(変更先)-->
    <input type="hidden" id="idFurikaeHonbuTankaHyoujiFlg">
</div>





<!-- 【tgf430】▼Div④振替伝票明細(ヘッダ部)▼<br> -->
<div id="idFurikaeDenpyouMeisai" class="FurikaeDenpyouMeisai" style="height:auto; width:900px;">

<%'備考欄reset %>
<input type="hidden" id="idFurikaeMokutekiBikouReset" value="" />

<form name="frmMeisai" id="idFrmMeisai" action="" method="POST" target="_self" onsubmit="return false">

    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
		    <td class="cell_header" width="150px">
			    伝票番号
		    </td>
		    <td class="cell_field"  width="600px" colspan="3">
		    <% If xFurikaeDenpyouHFCnt <> 0 Then %>
		        <% = xFurikaeDenpyouHFTbl(0,0)  %>
		        <% xDisabledClass = "display_none" %>
		        <% xLayerFMClass = "cursor_auto" %>
		        <% xLayerMTClass = "cursor_auto" %>
		        <% xLayerMSClass = "cursor_auto" %>
		        <input type="hidden" id="idhidDenpyuNumber" value="<%=xFurikaeDenpyouHFTbl(0,0)%>" />
		    <% Else %>
		        *
		        <% xDisabledClass = "display_inline" %>
		        <% xLayerFMClass = "FurikaeMokutekiSearchAreaOpener" %>
		        <% xLayerMTClass = "TenpoSearchAreaOpener" %>
		        <% xLayerMSClass = "TenpoSearchAreaOpener" %>
		    <% End If %> 
		    <input type="hidden" id="idhidBikoFirst" value="" />
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header" width="150px">
			    振替日
		    </td>
		    <td class="cell_field"  width="600px" colspan="3">
				<%If xFurikaeDenpyouHFCnt <> 0 Then %>
				<%= Cstr(xYear) & "年" & cfZeroFmt(xMonth, 2) & "月" & cfZeroFmt(xDay, 2) & "日"%><span id="idYoubiFrom"></span>&nbsp;
				<input type="hidden" id="idSelYearFrom"  name="selYearFrom"  value="<%= Cstr(xYear)%>">
				<input type="hidden" id="idSelMonthFrom" name="selMonthFrom" value="<%= cfZeroFmt(xMonth, 2)%>">
				<input type="hidden" id="idSelDayFrom"   name="selDayFrom"   value="<%= cfZeroFmt(xDay, 2)%>">
				<%Else%>
				<span id="id_DateFrom" style>
					<% '--- 開始年 %>
					<select id="idSelYearFrom" name="selYearFrom" class="selNum5" onchange="afChangeFurikaeDay()">
						<% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
					年
					<% '--- 開始月 %>
					<select id="idSelMonthFrom" name="selMonthFrom" class="selNum3" onchange="afChangeFurikaeDay()">
						<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="">
					月
					<% '--- 開始日 %>
					<select id="idSelDayFrom" name="selDayFrom" class="selNum3" onchange="afChangeFurikaeDay()">
						<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
					</select>
					<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="">
					日
					<% '--- 曜日、カレンダ %>
					<span id="idYoubiFrom"></span>&nbsp;
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point <%=xDisabledClass%>" alt="カレンダーを表示します"
						onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','振替日','',afChangeFurikaeDay,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
				</span>
				<%End If%>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search <%= xLayerFMClass %>" width="150px">
			    振替目的
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="<%=xDisabledClass%>">
			        <input type="hidden" class="Id_SelectBox" value="idSelFurikaeMokutekiSelector" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field" width="300px">
		        <% If xFurikaeDenpyouHFCnt <> 0 Then %>
		            
	            <% Else %>
	                <select id="idSelFurikaeMokutekiSelector" name="selFurikaeMokutekiSelector" style="width:100%;">
		                
		            </select>
	                <input type="hidden" id="idSelFurikaeMokutekiSelector_InitValue"     value="0">
	                <input type="hidden" id="idSelFurikaeMokutekiSelector_FlagNoSelect"  value="1">
	            <% End If %>
	            
	            <%For xIdx = 0 To UBound(xFurikaeMokutekiTbl, 2)%>
	                <input type="hidden" id="idFurikaeMokutekiKamokuseigyo_<%=xFurikaeMokutekiTbl(0,xIdx)%>"  value="<%=xFurikaeMokutekiTbl(1,xIdx)%>">
	                <input type="hidden" id="idFurikaeMokutekiKamokuCD_<%=xFurikaeMokutekiTbl(0,xIdx)%>"  value="<%=xFurikaeMokutekiTbl(2,xIdx)%>">
	                <input type="hidden" id="idFurikaeMokutekiTenpoBumonseigyo_<%=xFurikaeMokutekiTbl(0,xIdx)%>"  value="<%=xFurikaeMokutekiTbl(3,xIdx)%>">
	                <input type="hidden" id="idFurikaeMokutekiBumonCD_<%=xFurikaeMokutekiTbl(0,xIdx)%>"  value="<%=xFurikaeMokutekiTbl(4,xIdx)%>">
	                <input type="hidden" id="idFurikaeMokutekiTenpoCD_<%=xFurikaeMokutekiTbl(0,xIdx)%>"  value="<%=xFurikaeMokutekiTbl(5,xIdx)%>">
	            <%Next %>
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_FlagNoSelect"  value="0">
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_ValueType"     value="0">
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_IdKigyoSelect" value="">
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_FlagKeepSelected" value="0">
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_ComType value="<%= apstrComType%>" />
			    <input type="hidden" id="idSelFurikaeMokutekiSelector_HaisouFurikaeTenpoFlg" value="<%= apHaisouFurikaeTenpoFlg%>" />
			</td>
			<td class="cell_header" width="150px">
				備考
			</td>
			<td class="cell_field" width="300px">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
					<%	if apstrMessage="" then %>
				<input type="text" name="FurikaeMokutekiBikou" id="idFurikaeMokutekiBikou" value="<% = xFurikaeDenpyouHFTbl(2,0) %>" maxlength="50" style="width:305px;">
					<%	else %>
					<% = xFurikaeDenpyouHFTbl(2,0) %>
					<%	end if%>
				<% Else %>
				<input type="text" name="FurikaeMokutekiBikou" id="idFurikaeMokutekiBikou" value="" maxlength="50" style="width:305px;">
				<% End If %>
			</td>
		</tr>
	</table>
	
	<br>

	<table width="48%" class="tbl_radius tbl_shadow tbl_border" style="float:left">
	    <tr>
		    <td class="cell_header" width="148px">
			    振替元科目
		    </td>
		    <td class="cell_field" width="282px">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<%= xFurikaeDenpyouHFTbl(10,0) %>
				<input type="hidden" id="idFurikaeMotoKamokuSelector" name="selFurikaeMotoKamokuSelector" value="<%= xFurikaeDenpyouHFTbl(3,0) %>">
				<% Else %>
				<select id="idFurikaeMotoKamokuSelector" name="selFurikaeMotoKamokuSelector" style="width:95%;">
				</select>
				<input type="hidden" id="idFurikaeMotoKamokuSelector_InitValue" value="0">
				<input type="hidden" id="idFurikaeMotoKamokuSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idFurikaeMotoKamokuSelector_DisplayGyomuKubun"  value="0">
				<input type="hidden" id="idFurikaeMotoKamokuSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeMotoKamokuSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idFurikaeMotoKamokuSelector_SummaryKubun" value="0">
				<% End If %>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search <% =xLayerMTClass%>">
			    振替元店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="<%=xDisabledClass%>">
			        <input type="hidden" class="Id_SelectBox" value="idFurikaeMotoTenpoSelector" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<%= xFurikaeDenpyouHFTbl(11,0) %>
				<input type="hidden" id="idFurikaeMotoTenpoSelector" name="selFurikaeMotoTenpoSelector" value="<%= xFurikaeMotoTenpoIdx %>">
				<% Else %>
				<select id="idFurikaeMotoTenpoSelector" name="selFurikaeMotoTenpoSelector" style="width:95%;" onchange="afChangeMotoTenpoSelector();">
				</select>
				<input type="hidden" id="idFurikaeMotoTenpoSelector_InitValue"              value="<% = apintMotoTenpoIndex %>">
				<input type="hidden" id="idFurikaeMotoTenpoSelector_FlagNoSelect"           value="0">
				<input type="hidden" id="idFurikaeMotoTenpoSelector_ValueType"              value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeMotoTenpoSelector_IdKigyoSelect"          value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idFurikaeMotoTenpoSelector_HaisouFurikaeTenpoFlg"  value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idFurikaeMotoTenpoSelector_LogonTenpoCd"           value="<% cwStr(apLogonTenpoCd) %>">
				<% End If %>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    振替元部門
		    </td>
		    <td class="cell_field">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<%= xFurikaeDenpyouHFTbl(12,0) %>
				<input type="hidden" id="idFurikaeMotoBumonSelector" name="selFurikaemotoBumon" value="<%= xFurikaeDenpyouHFTbl(5,0)%>">
				<% Else %>
				<select id="idFurikaeMotoBumonSelector" name="selFurikaemotoBumon" style="width:95%;"  onchange="afChangeMotoBumonSelector();">
				</select>
				<input type="hidden" id="idFurikaeMotoBumonSelector_InitValue"              value="<% = xMotoBumonCd %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_FlagNoSelect"		    value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_NoSelectLabelType"	    value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_EnableNoConfig"	        value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 0, 1) %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_OneDataAutoSelected"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_ValueType"			    value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_IdTenpoSelect"  	    value="idFurikaeMotoTenpoSelector">
				<input type="hidden" id="idFurikaeMotoBumonSelector_BumonKitenDate"         value="<% cwStr(apstrZaikoShimeNextYMD) %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_HaisouFurikaeTenpoFlg"  value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idFurikaeMotoBumonSelector_LogonTenpoCd"           value="<% cwStr(apLogonTenpoCd) %>">
				<% End If %>
		    </td>
	    </tr>
	    <tr id="idTdHaisoPtnSelector" style="display:<%=xDisplay%>">
		    <td class="cell_header">
			    配送ﾊﾟﾀｰﾝ
		    </td>
		    <td class="cell_field">
		<% If apstrMessage="" then %>
				<select id="idHaisoPtnSelector" name="selHaisoPtn" style="width:95%;" >
	            <%For xIdx = 0 To UBound(xHaisoPtnTbl, 2)%>
<% 
					If xFurikaeDenpyouHFCnt <> 0 Then 
						if clng(xFurikaeDenpyouHFTbl(16,0))=clng(xHaisoPtnTbl(0,xIdx)) then
							xSelect="Selected"
						else
							xSelect=""
						end if
					else
						xSelect=""
					end if
%>
					<option value="<%=xHaisoPtnTbl(0,xIdx)%>" <%=xSelect%>><%=xHaisoPtnTbl(1,xIdx)%></option>
	            <%next%>
				</select>
		<% else %>
				<%= xFurikaeDenpyouHFTbl(18,0) %>
		<% end If %>

		    </td>
	    </tr>
	</table>
    <table width="4%"  style="float:left; height:100px;">
        <tr>
            <td align="center">>>
            </td>
	    </tr>
	</table>    

	<table width="48%" class="tbl_radius tbl_shadow tbl_border" style="float:right">
	    <tr>
		    <td class="cell_header" width="148px">
		        振替先科目
		    </td>
		    <td class="cell_field" width="282px">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<% = xFurikaeDenpyouHFTbl(13,0) %>
				<input type="hidden" id="idFurikaeSakiKamokuSelector" name="selFurikaeSakiKamokuSelector" value="<%= xFurikaeDenpyouHFTbl(6,0)%>">
				<% Else %>
				<select id="idFurikaeSakiKamokuSelector" name="selFurikaeSakiKamokuSelector" style="width:250px;">
				</select>
				<input type="hidden" id="idFurikaeSakiKamokuSelector_InitValue" value="">
				<input type="hidden" id="idFurikaeSakiKamokuSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idFurikaeSakiKamokuSelector_DisplayGyomuKubun"  value="0">
				<input type="hidden" id="idFurikaeSakiKamokuSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeSakiKamokuSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idFurikaeSakiKamokuSelector_SummaryKubun" value="0">
				<% End If %>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search <% =xLayerMSClass%>" id="idHeaderCell_FurikaeSakiTenpo">
		        振替先店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="<%=xDisabledClass%>" id="idSearchGlass_FurikaeSakiTenpo">
			    <input type="hidden" class="Id_SelectBox" value="idFurikaeSakiTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<% = xFurikaeDenpyouHFTbl(14,0) %>
				<input type="hidden" id="idFurikaeSakiTenpoSelector" name="selFurikaeSakiTenpoSelector" value="<%= xFurikaeSakiTenpoIdx %>">
				<% Else %>
				<select id="idFurikaeSakiTenpoSelector" name="selFurikaeSakiTenpoSelector" style="width:250px;" onchange="afChangeSakiTenpoSelector();">
				</select>
				<input type="hidden" id="idFurikaeSakiTenpoSelector_InitValue"             value="<% = apintSakiTenpoIndex %>">
				<input type="hidden" id="idFurikaeSakiTenpoSelector_FlagNoSelect"          value="0">
				<input type="hidden" id="idFurikaeSakiTenpoSelector_ValueType"             value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeSakiTenpoSelector_IdKigyoSelect"         value="<% = aplngLogonKigyoCd %>">
				<input type="hidden" id="idFurikaeSakiTenpoSelector_HaisouFurikaeTenpoFlg" value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idFurikaeSakiTenpoSelector_LogonTenpoCd"          value="<% cwStr(apLogonTenpoCd) %>">
		    	<% End If %>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
		        振替先部門
		    </td>
		    <td class="cell_field">
				<% If xFurikaeDenpyouHFCnt <> 0 Then %>
				<% = xFurikaeDenpyouHFTbl(15,0) %>
				<input type="hidden" id="idFurikaeSakiBumonSelector" name="selFurikaesakiBumon" value="<%= xFurikaeDenpyouHFTbl(8,0)%>">
				<% Else %>
				<select id="idFurikaeSakiBumonSelector" name="selFurikaesakiBumon" style="width:250px;">
				</select>
				<input type="hidden" id="idFurikaeSakiBumonSelector_InitValue"              value="<% = xSakiBumonCd %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_FlagNoSelect"		    value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_NoSelectLabelType"	    value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_EnableNoConfig" 	    value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 0, 1) %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_OneDataAutoSelected"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_ValueType"		  	    value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_IdTenpoSelect" 	        value="idFurikaeSakiTenpoSelector">
				<input type="hidden" id="idFurikaeSakiBumonSelector_BumonKitenDate"         value="<% cwStr(apstrZaikoShimeNextYMD) %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_HaisouFurikaeTenpoFlg"  value="<% cwStr(apHaisouFurikaeTenpoFlg) %>">
				<input type="hidden" id="idFurikaeSakiBumonSelector_LogonTenpoCd"           value="<% cwStr(apLogonTenpoCd) %>">
				<% End If %>
		    </td>
	    </tr>
	</table>
	
	<!--
	<table width="100%">
	    <tr>
		    <td>
			<% If xFurikaeDenpyouHFCnt = 0 Then %>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			<% End If %>
			</td>
		</tr>
	</table>
	-->
	
	<br>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'個別画面用hidden項目 %>
	<input type="hidden" id="idStartUpDateTime" value="<%= apstrStartUpDateTime %>" />
	<input type="hidden" id="idFirstFlg" value="0" />
	<input type="hidden" id="idFurikaeKingakuGoukei" value="0" />




<hr width="900px" color="#8B4513" />
<br />

</form>
    <table width="45%" class="tbl_radius tbl_shadow tbl_border" style="float:left">
	    <tr>
		    <td class="cell_header" width="15%">
			    入力方法
		    </td>
		    <td class="cell_field" width="30%">
		    <% If xFurikaeDenpyouHFCnt <> 0 Then %>
		        <% If xFurikaeDenpyouHFTbl(9,0) = "1" Then %>
			        <input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>" value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>" checked	><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>">食材/半製品</label>
				    <input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>" value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>"><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>">メニュー</label>
				<% Else %>
				    <input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>" value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>"><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>">食材/半製品</label>
				    <input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>" checked value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>"><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>">メニュー</label>
				<% End If %>
            <% Else %>
			    <input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>" value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>" checked	><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>">食材/半製品</label>
				<input type="radio" name="rdoNyuryokuHouhou" id="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>" value="<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>"><label for="rdoNyuryokuHouhou_<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>">メニュー</label>
			<% End If %>
		    </td>
	    </tr>
	</table>
</div>
<br>



<%
'--------------------------------------------------
' Div⑤領域
'--------------------------------------------------
%>
<!-- 【tgf430】▼Div⑤領域振替伝票明細(明細部)-1▼<br> -->
        <div id="idFurikaeDenpyouMeisai_syokuzai" class="tbl_radius tbl_shadow tbl_border" style="height:auto; width:900px;display:none">
        <form name="frmMeisaiShokuzai">
        <table width="900px" class="tbl_radius tbl_shadow tbl_border" id="idFurikaeDenpyouMeisai_ShokuzaiTbl">
		        <tr>
			        <td class="cell_header cell_left" width="100px" nowrap>食材コード</td>
			        <td class="cell_header cell_left" width="250px" nowrap>食材名</td>
			        <td class="cell_header cell_center"  width="70px" nowrap>振替数量</td>
			        <td class="cell_header cell_center" width="40px" nowrap>単位</td>
			        <td class="cell_header cell_center" width="60px" nowrap>単価</td>
			        <td class="cell_header cell_center" width="60px" nowrap>金額</td>
			        <td class="cell_header cell_center" width="220px" nowrap>摘要</td>
		        </tr>
		        <% If xFurikaeDenpyouHFCnt <> 0 Then %>
		            <% If xFurikaeDenpyouHFTbl(9,0) = "1" Then %>
		            <% If xFurikaeDenpyouMFCnt <> 0 Then %>
		                <%For xIdx = 0 To UBound(xFurikaeDenpyouMFTbl, 2)%>
		                    <tr class="meisai">
			                    <td class="cell_field" id="MeisaiSyokuzaiCode_<% = xIdx %>" name="<% = xIdx %>"><% = xFurikaeDenpyouMFTbl(0,xIdx) %></td>
			                    <td class="cell_field" id="MeisaiSyokuzaiMei_<% = xIdx %>" name="<% = xIdx %>"><% = xFurikaeDenpyouMFTbl(1,xIdx) %></td>
			                    <td class="cell_field cell_right" id="MeisaiSyokuzaiFurikaeSuryou_<% = xIdx %>" name="<% = xIdx %>">
							<%	if apstrMessage="" then %>
								<input class="MeisaiShokuzaiInput" type="text" name="<% = xIdx %>" id="idMeisaiSyokuzaiFurikaeSuryou_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(2,xIdx) %>" maxlength="11" size="12" style="ime-mode:disabled;width:100%;text-align:right">
							<%	else %>
								<% = xFurikaeDenpyouMFTbl(2,xIdx) %>
							<%	end if %></td>
			                    <td class="cell_field cell_center" id="MeisaiSyokuzaiTani_<% = xIdx %>" name="<% = xIdx %>"><% = xFurikaeDenpyouMFTbl(3,xIdx) %></td>
			                    <td class="cell_field cell_right" id="MeisaiSyokuzaiTanka_<% = xIdx %>" name="<% = xIdx %>">
							<%	if apstrMessage="" then %>
				                <%if Cstr(Session("Wk_ComType"))="3" then    %>
									    <input class="MeisaiShokuzaiInput" type="text" name="<% = xIdx %>" id="idMeisaiSyokuzaiTanka_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(4,xIdx) %>" maxlength="10" style="ime-mode:disabled;width:100%;text-align:right">
				                <%else	%>    
				                        <input type="hidden" name="<% = xIdx %>" id="idMeisaiSyokuzaiTanka_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(4,xIdx) %>" ><% = formatNumber(xFurikaeDenpyouMFTbl(4,xIdx),2,-1,0,-1) %>
				                <%end if %>    
							<%	else %>
								<% = xFurikaeDenpyouMFTbl(4,xIdx) %>
							<%	end if %></td>
			                    </td>
			                    
			                    <td class="cell_field cell_right" id="MeisaiSyokuzaiKingaku_<% = xIdx %>" name="<% = xIdx %>">
			                    <%
			                        xFurikaeKingaku = CLng(xFurikaeDenpyouMFTbl(5,xIdx))
			                        If xFurikaeKingaku = 0 Then
						                xFurikaeKingaku = "0"
					                Else
					                    If (xFurikaeKingaku - Fix(xFurikaeKingaku)) = 0 Then
						                    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0)
					                    Else
						                    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0) & "." & Mid((xFurikaeKingaku - Fix(xFurikaeKingaku)), 3)
						                End If
					                End If
			                      %>
			                    <% = xFurikaeKingaku %>
			                    </td>
			                    
			                    <td class="cell_field" id="MeisaiSyokuzaiTekiyou_<% = xIdx %>" name="<% = xIdx %>">
								<%	if apstrMessage="" then %>
			                        <input type="text" class="MeisaiShokuzaiInput" name="<% = xIdx %>" id="idMeisaiSyokuzaiTekiyou_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(6,xIdx) %>" maxlength="50" style="width:98%;">
								<%	else %>
									<% = xFurikaeDenpyouMFTbl(6,xIdx) %>
								<%	end if %>
			                    </td>
		                        <input type="hidden" id="MeisaiSyokuzaiGyouBangou_<% = xIdx %>" name="<%= xIdx %>" value="<%= xFurikaeDenpyouMFTbl(7,xIdx) %>" />
		                    </tr>
		                <% Next %>
		            <% End If %>
		            <% End If %>
		        <% End If %>
            </table>
            <input type="hidden" id="idExistFubi" value="" />
            <table width="100%">
		        <tr>
			        <td>
<% If apstrMessage="" then %>
				        <img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" alt="食材追加" class="img_button img_right" style="margin-top:5px;" name="imgSyokuzaiSearch" id="idSyokuzaiSearch"/>
<% end if %>
			        </td>
		        </tr>
	            </table>
	        </from>
        </div>

<!-- 【tgf430】▼Div⑤振替伝票明細(明細部)-2▼ -->
        <div id="idFurikaeDenpyouMeisai_menu" class="tbl_radius tbl_shadow tbl_border" style="height:auto; width:900px;display:none">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border"  id="idFurikaeDenpyouMeisai_MenuTbl">
		        <tr>
			        <td class="cell_header cell_left"    width="10%" nowrap>メニューコード</td>
			        <td class="cell_header cell_left"    width="30%" nowrap>メニュー名</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>振替数量</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>売価</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>売価金額</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>原価</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>原価金額</td>
			        <td class="cell_header cell_center"  width="10%" nowrap>食材表示</td>
		        </tr>
		        <% If xFurikaeDenpyouHFCnt <> 0 Then %>
		        <% If xFurikaeDenpyouHFTbl(9,0) = "2" Then %>
		        <% If xFurikaeDenpyouMFCnt <> 0 Then %>
		        <%For xIdx = 0 To UBound(xFurikaeDenpyouMFTbl, 2)%>
		            <tr class="meisai">
			            <td class="cell_field" id="MeisaiMenuCode_<% = xIdx %>" name="<% = xIdx %>"><% = xFurikaeDenpyouMFTbl(0,xIdx) %></td>
			            <td class="cell_field" id="MeisaiMenuMei_<% = xIdx %>" name="<% = xIdx %>"><% = xFurikaeDenpyouMFTbl(1,xIdx) %></td>
						<td class="cell_field cell_right MeisaiMenuInput" id="MeisaiMenuFurikaeSuryou_<% = xIdx %>" name="<% =xIdx %>">
						<%	if apstrMessage="" then %>
			            <input class='MeisaiMenuShokuzaiInput' type="text" name="txtMeisaiMenuFurikaeSuryou_<% = xIdx %>" id="idMeisaiMenuFurikaeSuryou_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(2,xIdx) %>" maxlength="11" style="ime-mode:disabled;width:100%;text-align:right">
						<%	else %>
						<input type="hidden" id="idMeisaiMenuFurikaeSuryou_<% = xIdx %>" value="<% = xFurikaeDenpyouMFTbl(2,xIdx) %>">
						<% = xFurikaeDenpyouMFTbl(2,xIdx) %>
						<%	end if %></td>
			            <td class="cell_field cell_right" id="MeisaiMenuBaika_<% = xIdx %>" name="<% = xIdx %>">
			                    <%
			                        xBaika = CLng(xFurikaeDenpyouMFTbl(3,xIdx))
			                        If xBaika = 0 Then
						                xBaika = "0"
					                Else
						                xBaika = CCur(xFurikaeDenpyouMFTbl(3,xIdx))
					                End If
			                      %>
			                    <% = xBaika %>
			            </td>
			            <td class="cell_field cell_right" id="MeisaiMenuBaikaKingaku_<% = xIdx %>" name="<% = xIdx %>">
			                    <%
			                        xBaikaKingaku = CLng(xFurikaeDenpyouMFTbl(4,xIdx))
			                        If xBaikaKingaku = 0 Then
						                xBaikaKingaku = "0"
					                Else
					                    If (xBaikaKingaku - Fix(xBaikaKingaku)) = 0 Then
						                    xBaikaKingaku = cfFormatCommaNumber((Fix(CCur(xBaikaKingaku))),0)
					                    Else
						                    xBaikaKingaku = cfFormatCommaNumber((Fix(CCur(xBaikaKingaku))),0) & "." & Mid((xBaikaKingaku - Fix(xBaikaKingaku)), 3)
						                End If
					                End If
			                      %>
			                    <% = xBaikaKingaku %>
			            </td>
			            <td class="cell_field cell_right" id="MeisaiMenuGenka_<% = xIdx %>" name="<% = xIdx %>">
			                    <%
			                        xGenka = CLng(xFurikaeDenpyouMFTbl(5,xIdx))
			                        If xGenka = 0 Then
						                xGenka = "0"
					                Else
						                xGenka = CCur(xFurikaeDenpyouMFTbl(5,xIdx))
					                End If
			                      %>
			                    <% = xGenka %>
			            </td>
			            <td class="cell_field cell_right" id="MeisaiMenuGenkaKingaku_<% = xIdx %>" name="<% = xIdx %>">
		                        <%
			                        xGenkaKingaku = CLng(xFurikaeDenpyouMFTbl(6,xIdx))
			                        If xGenkaKingaku = 0 Then
						                xGenkaKingaku = "0"
					                Else
					                    If (xGenkaKingaku - Fix(xGenkaKingaku)) = 0 Then
						                    xGenkaKingaku = cfFormatCommaNumber((Fix(CCur(xGenkaKingaku))),0)
					                    Else
						                    xGenkaKingaku = cfFormatCommaNumber((Fix(CCur(xGenkaKingaku))),0) & "." & Mid((xGenkaKingaku - Fix(xGenkaKingaku)), 3)
						                End If
					                End If
			                      %>
			                    <% = xGenkaKingaku %>
		                </td>
		                <td class="cell_field cell_center MeisaiMenuSyokuzaibetuHyouji" id="MeisaiMenuSyokuzaHyouji_<% = xIdx %>" name="<% = xIdx %>" ><img src="<%= G_CON_IMG_DISP_SYOKUZAI %>" alt="食材表示" class="img_button img_center" style="margin-top:5px;" name="imgMeisaiMenuSyokuzaibetuHyouji_<% =xIdx %>" id="idMeisaiMenuSyokuzaibetuHyouji_<% = xIdx %>"/></td>
		                <input type="hidden" id="MeisaiMenuGyouBangou_<% = xIdx %>" name="<%= xIdx %>" value="<%= xFurikaeDenpyouMFTbl(7,xIdx) %>" />
		            </tr>
		        <% Next %>
		        <% End If %>
		        <% End If %>
		        <% End If %>
		        <input type="hidden" id="idhidMenuShokuzaiCount" value="<%=xTempShokuzaiInfoCnt %>" />
		        <input type="hidden" id="idhidShokuzaiCount" value="<%=xRecShokuzaiCnt %>" />
            </table>
            <table width="100%">
		        <tr>
			        <td>
<% If apstrMessage="" then %>
				        <img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" alt="メニュー追加" class="img_button img_right" style="margin-top:5px;" name="imgMenuSearch" id="idMenuSearch"/>
<% end if %>
			        </td>
		        </tr>
	            </table>
        </div>
<input type="hidden" id="idLayerReadOnlyFlag" value="<%=cfIIf(apstrMessage="", 0, 1) %>" />

<br>








<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<!--【tgf430】▼明細表示部DIV▼<br> -->
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'<振替目的検索レイヤー>
Call asCreateFurikaeMokutekiSearchLayerHtml_Param(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'<食材検索レイヤー>
Call csCreateHtml_SyokuzaiSearchLayer(apintSelKensu)
Call asCreateHtml_MenuSearchLayer()
Call asCreateHtml_SyokuzaibetuHyoujiLayer()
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
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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
