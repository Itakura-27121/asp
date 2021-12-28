<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : download_View.asp
'*  機能概要    : 売上データダウンロード：ダウンロード画面HTML出力asp
'*  備考        : 
'*  更新履歴    : Rev 13.7.22  新規作成 by 佐藤
'*              : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218）by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*              : Rev 17.3.24  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*              : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Sub asCreateDownloadHtml()
'************************************************************************
'*  関数名      : Sub asCreateDownloadHtml
'*  機能概要    : ダウンロード画面のHTML出力
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.22  新規作成 by 佐藤
'*              : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218）by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*              : Rev 17.3.24  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*              : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tafa60/tafa60.css?20160901a">
<!-- デコード用 -->
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tafa60/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tafa60/title.asp"-->
	</div>

</div>

<%'Ajaxメッセージ用%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>

<div class="divMain">
<%
Dim xIdx
	If apblnIsError Then
		Call asMake_MessageHtml_Height(apstrMessage, "50px")
		Exit Sub
	End If
%>
<form name="frmJyoken" id="idFrmSearch" action="default.asp" method="post" target="_self">
	
	<div style="width:770px; margin-left:10px; ">
		<table class="tbl_radius tbl_border" width="770px">
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				DLファイル指定
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header" style="width:100px;">
				DLパターン
			</td>
			<td class="cell_field">
				<select id="selDLPattern" name="selDLPattern" class="sel_100per">
					<% Call csMakeTblList(apDLPatternListTbl, apDLPatternListCnt, P_CON_PATTERN_LIST_PATTERN_CODE, P_CON_PATTERN_LIST_PATTERN_NAME, apstrDLPattern) %>
				</select>
				<input type="hidden" id="hidSelected_TenpoDateCntControl" value="" />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				DLファイル名
			</td>
			<td class="cell_field">
				<input type="text" id="txtDLFileName" name="txtDLFileName" style="width:250px;" maxlength="30" value="<% = apstrDLFileName %>" />
				<span id="lblDLFileNameDefault"></span>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				圧縮形式
			</td>
			<td class="cell_field">
				<label for="rdoArchiveType_<% cwStr(P_CON_PRESS_CAB) %>">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_PRESS_CAB) %>" value="<% cwStr(P_CON_PRESS_CAB) %>" <% = cfCompareToChecked(apintArchiveType, P_CON_PRESS_CAB) %>>圧縮(CAB形式)
				</label>
				<%
				'Zip圧縮にはAPサーバーにvjlib.dllのインストールが必要な為、とりあえず選択不可
				'バッチ側はZip圧縮処理に対応
				If apblnDebugMode Then
				%>
				<label for="rdoArchiveType_<% cwStr(P_CON_PRESS_ZIP) %>">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_PRESS_ZIP) %>" value="<% cwStr(P_CON_PRESS_ZIP) %>" <% = cfCompareToChecked(apintArchiveType, P_CON_PRESS_ZIP) %>>ZIP形式
				</label>
				<%
				End If
				%>
				<label for="rdoArchiveType_<% cwStr(P_CON_PRESS_OFF) %>">
					<input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_PRESS_OFF) %>" value="<% cwStr(P_CON_PRESS_OFF) %>" <% = cfCompareToChecked(apintArchiveType, P_CON_PRESS_OFF) %>>非圧縮
				</label>
			</td>
		</tr>
		</table>


		<table class="tbl_radius tbl_border" width="770px" style="margin-top: 10px;">
		<tr>
			<td class="common_search_cell_header cell_center" colspan="4">
				DLデータ抽出条件
			</td>
		</tr>

		<tr>
			<td class="common_search_cell_header" rowspan="2" width="100px">
				対象期間
			</td>
			<td class="cell_field" width="220px">
                <span id="idDateJyokenArea">
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_NENDO) %>" name="rdoDateJyoken" id="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_NENDO) %>" <%= cfCompareToChecked(apintDateJyoken, P_CON_DATEKIKAN_DATEKUBUN_NENDO)%>>
		                <label for="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_NENDO) %>">年度</label>
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_GATSUDO) %>" name="rdoDateJyoken" id="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_GATSUDO) %>" <%= cfCompareToChecked(apintDateJyoken, P_CON_DATEKIKAN_DATEKUBUN_GATSUDO)%>>
		                <label for="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_GATSUDO) %>">月度</label>
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>" name="rdoDateJyoken" id="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>" <%= cfCompareToChecked(apintDateJyoken, P_CON_DATEKIKAN_DATEKUBUN_WEEK)%>>
		                <label for="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>">週</label>
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_DATE) %>" name="rdoDateJyoken" id="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_DATE) %>" <%= cfCompareToChecked(apintDateJyoken, P_CON_DATEKIKAN_DATEKUBUN_DATE)%>>
		                <label for="rdoDateJyoken_<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_DATE) %>">日</label>
                </span>
			</td>
			<td class="cell_field" colspan="2">
                <span id="spanTaishoDateFrom_Y">
                    <% If Not apblnIsAspit Then %>
                        <select id="dateTaishoDateFrom_Y" aspitdate="true"  onchange="afLoadWeek();">
                            <% Call csMakeNumberList(apstrMinFromDate, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoDateFrom), NULL) %>
                        </select>
                    <% Else %>
                        <input type="text" id="dateTaishoDateFrom_Y" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateTaishoDateFrom)%>">
                    <% End If %>
                    <span id="lblTaishoDateFrom_Y">年</span>
                </span>
                <span id="spanTaishoDateFrom_M">
                    <select id="dateTaishoDateFrom_M" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoDateFrom), NULL) %>
                    </select>
                    <span id="lblTaishoDateFrom_M">月</span>
                </span>
	            <span id="spanTaishoDateFrom_WeekCount">
		            <input type="text" id="dateTaishoDateFrom_WeekCount" value="<% cwStr(Right(apstrDispShuCdF,2)) %>" maxlength="2" class="txtNum2" style="width:30px; ime-mode:disabled;" onchange="afLoadWeek();">週
                    <span id="lblTaishoDateFrom_WeekFirstDate" style="padding-left:10px;"></span>
                    <input type="hidden" id="hidTaishoDateFrom_WeekFirstDate" value="">
	            </span>
	            <span id="spanTaishoDateFrom_D">
                    <select id="dateTaishoDateFrom_D" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoDateFrom), NULL) %>
                    </select>
                    <span id="lblTaishoDateFrom_D">日</span>
                    <span id="dateTaishoDateFrom_W">　</span>
                    <img id="imgTaishoDateFrom_Calender" name="imgTaishoDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
	            </span>
                <span id="lblTaishoDate_Tilde" style="padding-left:3px;">～</span>
			</td>
            <input type="hidden" id="hidTaishoDateFrom_DefaultNendo" value="<% cwStr(apstrDispNendoF) %>" />
            <input type="hidden" id="hidTaishoDateFrom_DefaultGatsudo" value="<% cwStr(apstrDispGatsudoF) %>" />
            <input type="hidden" id="hidTaishoDateFrom_DefaultSyuCd" value="<% cwStr(apstrDispShuCdF) %>" />
            <input type="hidden" id="hidTaishoDateFrom_DefaultDay" value="<% cwStr(apdateTaishoDateFrom) %>" />
		</tr>
		
		<tr>
			<td class="cell_field">
                <span id="idDateKikanArea">
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>" name="rdoDateKikan" id="rdoDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>" <%= cfCompareToChecked(apintKikanType, P_CON_DATEKIKAN_TANJITSU)%>>
		                <label id="lblDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>" for="rdoDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>">単日指定</label>
	                <input type="radio" value="<% cwStr(P_CON_DATEKIKAN_HANNI) %>" name="rdoDateKikan" id="rdoDateKikan_<% cwStr(P_CON_DATEKIKAN_HANNI) %>" <%= cfCompareToChecked(apintKikanType, P_CON_DATEKIKAN_HANNI)%>>
		                <label id="lblDateKikan_<% cwStr(P_CON_DATEKIKAN_HANNI) %>" for="rdoDateKikan_<% cwStr(P_CON_DATEKIKAN_HANNI) %>">範囲指定</label>
                </span>
			</td>
			<td class="cell_field" colspan="2">
                <span id="spanTaishoDateTo_Y">
                    <% If Not apblnIsAspit Then %>
                        <select id="dateTaishoDateTo_Y" name="dateTaishoDateTo" aspitdate="true" onchange="afLoadWeek();">
                            <% Call csMakeNumberList(apstrMinFromDate, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoDateTo), NULL) %>
                        </select>
                    <% Else %>
                        <input type="text" id="dateTaishoDateTo_Y" name="dateTaishoDateTo" aspitdate="true" class="txtNum4" maxlength="4" value="<%= cfYear(apdateTaishoDateTo)%>">
                    <% End If %>
                    <span id="lblTaishoDateTo_Y">年</span>
                </span>
                <span id="spanTaishoDateTo_M">
                    <select id="dateTaishoDateTo_M" name="dateTaishoDateTo" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoDateTo), NULL) %>
                    </select>
                    <span id="lblTaishoDateTo_M">月</span>
                </span>
	            <span id="spanTaishoDateTo_WeekCount">
		            <input type="text" id="dateTaishoDateTo_WeekCount" name="dateTaishoDateTo" value="<% cwStr(Right(apstrDispShuCdT,2)) %>" maxlength="2" class="txtNum2" style="width:30px; ime-mode:disabled;" onchange="afLoadWeek();">週
                    <span id="lblTaishoDateTo_WeekLastDate" style="padding-left:10px;"></span>
                    <input type="hidden" id="hidTaishoDateTo_WeekLastDate" value="">
	            </span>
	            <span id="spanTaishoDateTo_D">
                    <select id="dateTaishoDateTo_D" name="dateTaishoDateTo" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoDateTo), NULL) %>
                    </select>
                    <span id="lblTaishoDateTo_D">日</span>
                    <span id="dateTaishoDateTo_W">　</span>
                    <img id="imgTaishoDateTo_Calender" name="imgTaishoDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		            <img id="imgTaishoDateTo_Calender_Disable" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none; margin-left:-4px;">
                </span>
			</td>	
            <input type="hidden" id="hidTaishoDateTo_DefaultNendo" value="<% cwStr(apstrDispNendoT) %>" />
            <input type="hidden" id="hidTaishoDateTo_DefaultGatsudo" value="<% cwStr(apstrDispGatsudoT) %>" />
            <input type="hidden" id="hidTaishoDateTo_DefaultSyuCd" value="<% cwStr(apstrDispShuCdT) %>" />	
            <input type="hidden" id="hidTaishoDateTo_DefaultDay" value="<% cwStr(apdateTaishoDateTo) %>" />	
		</tr>

        <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
        <tr>
            <td class="common_search_cell_header">
                企業名<% cwStr(cfIIf(aplngFcMode = G_CON_FC_MODE_SEE,"(R)","(E)"))%>
            </td>
            <td class="cell_field" colspan="3">
                <select id="idKigyoSelector" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"          value="0">
                <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"       value="1">
                <input type="hidden" aspitignore="true" id="idKigyoSelector_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
                <input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"          value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            </td>
        </tr>
        <% End If %>

		<% If apblnIsTenpo Then %>
			<input type="hidden" name="selTenpo" value="0">
			<input type="hidden" name="selChiku" value="0">
			<input type="hidden" name="selGyotai" value="0">
		<% Else %>

			<tr>
				<td class="cell_header_search GyotaiSearchAreaOpener">
					業態名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
					<input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="100" />
				</td>
				<td class="cell_field">
                    <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="3" multiple></select>
					<input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"         value="<% cwStr(apstrGyotai) %>">
					<input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"      value="1">
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
					<input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"         value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI) %>">
					<input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect"     value="idKigyoSelector">					
				</td>		
				<td class="cell_header_search TenpoSearchAreaOpener" nowrap rowspan="3" style="width:100px;">
					店舗名
					<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align: middle;width:40px;height:20px;">
					<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="100" />	
				</td>
				<td class="cell_field" nowrap rowspan="3" style="width:330px;">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="9" multiple></select>
					<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"          value="<% cwStr(apstrTenpo) %>">
					<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"       value="1">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
					<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"          value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">	
					<input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" 　   value="idKigyoSelector">									
				</td>
			</tr>
		
			<tr>
				<td class="cell_header_search ChikuSearchAreaOpener">
					地区名
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align: middle;width:40px;height:20px;">
                    <input type="hidden" class="Id_SelectBox" value="idChikuSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="100" />
				</td>
				<td class="cell_field">
					<select id="idChikuSelector" name="selChiku" class="sel_100per" size="3" multiple></select>
					<input type="hidden" aspitignore="true" id="idChikuSelector_InitValue"         value="<% cwStr(apstrChiku) %>">
					<input type="hidden" aspitignore="true" id="idChikuSelector_FlagNoSelect"      value="1">
                    <input type="hidden" aspitignore="true" id="idChikuSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU) %>">
					<input type="hidden" aspitignore="true" id="idChikuSelector_ValueType"         value="<% cwStr(G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU) %>">
					<input type="hidden" aspitignore="true" id="idChikuSelector_IdKigyoSelect"     value="idKigyoSelector">					
					
				</td>
			</tr>		
			<tr>
				<td class="common_search_cell_header">
					分析ｸﾞﾙｰﾌﾟ
				</td>
				<td class="cell_field">
					<select id="idBunsekiSelector" name="selBunseki" class="sel_100per" size="3" multiple>
					</select>
					<input type="hidden" id="idBunsekiSelector_InitValue"     value="<% cwStr(apstrBunseki) %>">
					<input type="hidden" id="idBunsekiSelector_FlagNoSelect"  value="1">
					<input type="hidden" id="idBunsekiSelector_ValueType"     value="<% cwStr(G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_KIGYO_BUNSEKI_GROUP) %>">
					<input type="hidden" id="idBunsekiSelector_IdKigyoSelect" value="idKigyoSelector">
				</td>
			</tr>			
		</table>		
		<% End If %>
		<span id="idTargetMenu" style="display:none;">
			<table class="tbl_radius tbl_border" width="770px">
			<tr>
				<td class="common_search_cell_header cell_center" colspan="4">
					ﾒﾆｭｰ抽出条件
				</td>
			</tr>

					
			<tr>
				<td class="common_search_cell_header" style="width:100px;">
					ﾒﾆｭｰｸﾞﾙｰﾌﾟ
				</td>
				<td class="cell_field" style="width:220px;">
					<select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="3" multiple></select>
					
					<input type="hidden" aspitignore="true" id="idMenuGroupSelector_InitValue"          value="<% cwStr(apstrMenuG) %>">
					<input type="hidden" aspitignore="true" id="idMenuGroupSelector_FlagNoSelect"       value="1">
                    <input type="hidden" aspitignore="true" id="idMenuGroupSelector_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_GROUP) %>">
					<input type="hidden" aspitignore="true" id="idMenuGroupSelector_ValueType"          value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT) %>">	
					<input type="hidden" aspitignore="true" id="idMenuGroupSelector_IdKigyoSelect"      value="idKigyoSelector">							
					
				</td>		
				<td class="common_search_cell_header" style="width:100px;">
					ﾒﾆｭｰ部門
				</td>
				<td class="cell_field" style="<% cwStr(cfIIf(Not apblnIsTenpo,"width:350px;","width:305px")) %>">
					<select id="idMenuBumonSelector" name="selMenuBumon" class="sel_100per" size="3" multiple></select>
					
					<input type="hidden" aspitignore="true" id="idMenuBumonSelector_InitValue"          value="<% cwStr(apstrMenuBumon) %>">
					<input type="hidden" aspitignore="true" id="idMenuBumonSelector_FlagNoSelect"       value="1">
                    <input type="hidden" aspitignore="true" id="idMenuBumonSelector_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUMON) %>">
					<input type="hidden" aspitignore="true" id="idMenuBumonSelector_ValueType"          value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT) %>">
					<input type="hidden" aspitignore="true" id="idMenuBumonSelector_GyotaiTenpoKubun"   value="<% cwStr(G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION) %>">				
					<input type="hidden" aspitignore="true" id="idMenuBumonSelector_IdKigyoSelect"      value="idKigyoSelector">					
				</td>
			</tr>		
			<tr>
				<td class="common_search_cell_header">
					ﾒﾆｭｰ分類1
				</td>
				<td class="cell_field">
					<select id="idMenuBunrui1Selector" name="selMenuBunrui1" class="sel_100per" size="3" multiple></select>
					
					<input type="hidden" aspitignore="true" id="idMenuBunrui1Selector_InitValue"         value="<% cwStr(apstrMenuBunrui1) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui1Selector_FlagNoSelect"      value="1">
                    <input type="hidden" aspitignore="true" id="idMenuBunrui1Selector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui1Selector_ValueType"         value="<% cwStr(G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui1Selector_IdKigyoSelect"     value="idKigyoSelector">									
				</td>		
				<td class="common_search_cell_header">
					ﾒﾆｭｰ分類2
				</td>
				<td class="cell_field">
					<select id="idMenuBunrui2Selector" name="selMenuBunrui2" class="sel_100per" size="3" multiple></select>
					<input type="hidden" aspitignore="true" id="idMenuBunrui2Selector_InitValue"         value="<% cwStr(apstrMenuBunrui2) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui2Selector_FlagNoSelect"      value="1">
                    <input type="hidden" aspitignore="true" id="idMenuBunrui2Selector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui2Selector_ValueType"         value="<% cwStr(G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
					<input type="hidden" aspitignore="true" id="idMenuBunrui2Selector_IdKigyoSelect"     value="idKigyoSelector">									
					
				</td>
			</tr>	
			<tr>
				<td class="common_search_cell_header">
					ﾒﾆｭｰｺｰﾄﾞ
				</td>
				<td class="cell_field" colspan="3">
					<div class="left" style="width:150px;padding-left:2px;">
						<textarea name="txtMenuCode" id="txtMenuCode" rows="3" style="display:none;width:150px; ime-mode:disabled;"><% = trim(apstrCodeFrom_area) %></textarea>
						<input type="text" name="txtMenuCode_From" id="txtMenuCode_From" value="<% = apstrCodeFrom %>" maxlength="20" style="width:145px; ime-mode:disabled;">
					</div>
					<div class="left" style="vertical-align: top;">
						&nbsp;～&nbsp;
						<input type="text" name="txtMenuCode_To" id="txtMenuCode_To" value="<% = apstrCodeTo %>" maxlength="20" style="width:145px; ime-mode:disabled;">
					</div>
                    <div class="left">
					    <input type="radio" value="<% = G_CON_SHITEI_METHOD_VALUE %>" name="rdoMenu" id="rdoMenu_<% = G_CON_SHITEI_METHOD_VALUE %>" checked>
					    <label for="rdoMenu_<% = G_CON_SHITEI_METHOD_VALUE %>">値指定</label>
					    <input type="radio" value="<% = G_CON_SHITEI_METHOD_MULTIPLE %>" name="rdoMenu" id="rdoMenu_<% = G_CON_SHITEI_METHOD_MULTIPLE %>">
					    <label for="rdoMenu_<% = G_CON_SHITEI_METHOD_MULTIPLE %>">複数指定</label>
					    <input type="radio" value="<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>" name="rdoMenu" id="rdoMenu_<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>">
					    <label for="rdoMenu_<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>">前方一致</label>			
					    <input type="radio" value="<% = G_CON_SHITEI_METHOD_RANGE %>" name="rdoMenu" id="rdoMenu_<% = G_CON_SHITEI_METHOD_RANGE %>">
					    <label for="rdoMenu_<% = G_CON_SHITEI_METHOD_RANGE %>">範囲指定</label>
                    </div>
				</td>		
			</tr>	
			<tr>
				<td class="common_search_cell_header">
					ﾒﾆｭｰ名称
				</td>
				<td class="cell_field" colspan="3">
					＊&nbsp;<input type="text" id="txtName" name="txtName" value="<% = apstrName %>" maxlength="50" style="width:300px;" />&nbsp;＊
				</td>		
			</tr>
			</table>
		</span>	
        <table class="tbl_radius">	
        <tr>
            <td>
            <span id="idSanshoArea" class="forMessage" style="margin-top:5px; width:655px;float:left;white-space:nowrap;">
                <%= apstrSanshoDisp%>
            </span>
		    <%'リセットボタン%>
		    <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" name="imgReset" class="img_button" style="margin-top:5px; float:right;" />
            </td>
        </tr>
        </table>
		
	</div>

	<%
	'パターンに対応するデフォルトファイル名
	If apDLPatternListCnt <> 0 Then
		For xIdx = 0 To UBound(apDLPatternListTbl, 2)
			Response.Write "<input type=""hidden"" id=""hidDLFileName_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ name=""hidDLFileName_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ value=""" & apDLPatternListTbl(P_CON_PATTERN_LIST_DL_FILE_NAME, xIdx) & """ />"
			Response.Write "<input type=""hidden"" id=""hidDLFileKbn_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ name=""hidDLFileKbn_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ value=""" & apDLPatternListTbl(P_CON_PATTERN_LIST_KUBUN, xIdx) & """ />"
			Response.Write "<input type=""hidden"" id=""hidTenpoDateCntControl_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ name=""hidTenpoDateCntControl_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ value=""" & apDLPatternListTbl(P_CON_PATTERN_LIST_TENPO_DATE_CNT_CONTROL, xIdx) & """ />"
			Response.Write "<input type=""hidden"" id=""hidDLViewName_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ name=""hidDLViewName_" & apDLPatternListTbl(P_CON_PATTERN_LIST_PATTERN_CODE, xIdx) & """ value=""" & apDLPatternListTbl(P_CON_PATTERN_LIST_VIEW_NAME, xIdx) & """ />"
		Next
	End If
	%>
	<%'共通セレクトボックス用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	
	<input type="hidden" id="idSelect_Common_FormId"            value="idFrmSearch" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<%'対象期間共通セレクトボックスの年最小値 %>
	<input type="hidden" id="idMinYear_Nendo"   value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idMinYear_Gatsudo" value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idMinYear_Week" value="<%=apstrMinFromWeekY%>">
	<input type="hidden" id="idMinYear_Day" value="<%=apstrMinFromYear%>">
	<input type="hidden" id="idMaxYear" value="<%=apstrMinFromYear%>">

	<%'参照期間取得を複数回行わないように制御する隠し項目 %>
	<input type="hidden" id="idSanshoSel"   value="">

	<%'ラジオボタン切り替え時、初期値を表示するために使用する項目 %>
    <input type="hidden" id="hidTaishoDateFrom_ClearNendo" value="<% cwStr(apstrDispNendoF) %>" />
    <input type="hidden" id="hidTaishoDateFrom_ClearGatsudo" value="<% cwStr(apstrDispGatsudoF) %>" />
    <input type="hidden" id="hidTaishoDateFrom_ClearSyuCd" value="<% cwStr(apstrDispShuCdF) %>" />
    <input type="hidden" id="hidTaishoDateFrom_ClearDay" value="<% cwStr(apdateTaishoDateFrom) %>" />
    <input type="hidden" id="hidTaishoDateTo_ClearNendo" value="<% cwStr(apstrDispNendoT) %>" />
    <input type="hidden" id="hidTaishoDateTo_ClearGatsudo" value="<% cwStr(apstrDispGatsudoT) %>" />
    <input type="hidden" id="hidTaishoDateTo_ClearSyuCd" value="<% cwStr(apstrDispShuCdT) %>" />
    <input type="hidden" id="hidTaishoDateTo_ClearDay" value="<% cwStr(apdateTaishoDateTo) %>" />

	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
</div>

<input type="hidden" id="strLogName" value="<% cwStr(apstrPGID) %>" />

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="divDownloadExecuteHistoryLayer" class="PopupWrapper">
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
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	
	'共通使用div読込み用
	Call csCommonDivHtml()
	
	'店舗検索レイヤー用
	Call csCreateTenpoSearchLayerHtml_Param(False)	

    '業態検索レイヤー用
    Call csCreateGyotaiSearchLayerHtml_Param(False)

    '地区検索レイヤー用
    Call csCreateChikuSearchLayerHtml_Param(False)
	
	'JavaScript関連
	Call asCreateDownloadJavascript()
%>
</body>
</html>
<%
End Sub
%>
