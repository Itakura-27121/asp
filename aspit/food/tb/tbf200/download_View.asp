<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_View.asp
'*	機能概要		: 勤怠データダウンロード：ダウンロードHTML
'*	備考			: 
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

Sub asCreateDownloadHtml()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml
'*	機能概要		: 勤怠データダウンロードの処理画面作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(ダウンロード実行画面を履歴Ajaxへ移行) by 藤本
'************************************************************************
Dim xMainCSS
	xMainCSS = TB_CSS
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
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tbf200/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tbf200/title.asp"-->
	</div>

</div>

<div class="divMain">
	
	<%
	If apstrMessage = "" Then
			'検索条件画面
			Call asCreateDownloadHtml_jyoken()
	Else
		'エラー発生時
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>

</div>

<%
	'共通使用div読込み用
	Call csCommonDivHtml()
	'店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(False)
%>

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


</body>
<%
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
});

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	$("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}
	
<%
	'表示画面別のJavaScript
	If apstrMessage = "" Then
			Call asCreateDownloadJavascript_jyoken()
	End If
%>
//-->
</script>
<%
	Call csFixKeyCookie()

	If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
			'企業セレクトを使用
			Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnDegugMode)
		End If
		'店舗セレクト・店舗検索・部署セレクト・管理区分セレクトを使用
	If Not(aplngFcMode = G_CON_FC_MODE_NORMAL And (Trim(CStr(Session("wk_ComType"))) = CON_TENPO)) Then
		    '店舗セレクトボックスを利用
		    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnDegugMode)
		    '店舗検索レイヤーを利用
		    Call csIncludeTenpoSearchHeader_Param(False, apblnDegugMode)
        End If

	    '部署セレクトボックスを利用
	    Call csIncludeBushoSelectHeader_Param("idBushoSelector", apblnDegugMode)
	    '管理区分セレクトボックスを利用
        Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector", apblnDegugMode)
        Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector2", apblnDegugMode)
        Call csIncludeKanriKubunSelectHeader_Param("idKanriKubunSelector3", apblnDegugMode)

%>
</html>
<%
End Sub


Sub asCreateDownloadHtml_jyoken()
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml_jyoken
'*	機能概要		: ダウンロードHTML(検索条件画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.5.11 新規作成 by 鈴木
'*					: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(関数をdownload_View.aspへ統合) by 藤本
'*                  : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
Dim xIdx
	If agintJyoken_DlPatternCnt_K = 0 And aplngTargetData < 2 Then
		aplngTargetData = 2
	End If
%>

<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>

<form name="frmJyoken" id="idFrmKensaku" action="default.asp" method="post" target="_self">
	
	<div style="width:790px; margin-left:10px; ">
	
		<table class="tbl_radius tbl_border" style="width:100%">
		<tr>
			<td class="cell_header">
				対象データ
			</td>
			<td class="cell_field" colspan="3">
				<%If agintJyoken_DlPatternCnt_J = 0 Then%>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>"  name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>" checked>勤怠実績</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>"    name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>" disabled>従業員情報</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" disabled>従業員履歴</label>
				<%ElseIf agintJyoken_DlPatternCnt_K = 0 Then%>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>"  name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>" disabled>勤怠実績</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>"    name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>" <% = cfCompareToChecked(aplngTargetData, P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>>従業員情報</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" <% = cfCompareToChecked(aplngTargetData, P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>>従業員履歴</label>
				<%Else%>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>"  name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>" <% = cfCompareToChecked(aplngTargetData, P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI) %>>勤怠実績</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>"    name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>" <% = cfCompareToChecked(aplngTargetData, P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>>従業員情報</label>
				<label><input type="radio" id="rdoTargetData_<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" name="rdoTargetData" value="<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>" <% = cfCompareToChecked(aplngTargetData, P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY) %>>従業員履歴</label>
				<%End If%>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				検索条件
			</td>
			<td class="cell_field" colspan="3">
				<label><input type="radio" id="rdoSearchJyoken_<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>" name="rdoSearchJyoken" value="<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>" <% = cfCompareToChecked(aplngSearchJyoken, P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>>月度</label>
				<label><input type="radio" id="rdoSearchJyoken_<% cwStr(P_CON_RDO_SEARCH_JOKEN_HIDUKE) %>" name="rdoSearchJyoken" value="<% cwStr(P_CON_RDO_SEARCH_JOKEN_HIDUKE) %>" <% = cfCompareToChecked(aplngSearchJyoken, P_CON_RDO_SEARCH_JOKEN_HIDUKE) %>>日付</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="2">
				対象期間
			</td>
			<td class="cell_field" colspan="3">
				<label><input type="radio" id="rdoTargetKikan_<% cwStr(P_CON_RDO_TARGET_KIKAN_SINGLE) %>" name="rdoTargetKikan" value="<% cwStr(P_CON_RDO_TARGET_KIKAN_SINGLE) %>" <% = cfCompareToChecked(aplngTargetKikan, P_CON_RDO_TARGET_KIKAN_SINGLE) %>><span id="idSpanSearchJyoken">単日</span>指定</label>
				<label><input type="radio" id="rdoTargetKikan_<% cwStr(P_CON_RDO_TARGET_KIKAN_RANGE) %>"    name="rdoTargetKikan" value="<% cwStr(P_CON_RDO_TARGET_KIKAN_RANGE) %>" <% = cfCompareToChecked(aplngTargetKikan, P_CON_RDO_TARGET_KIKAN_RANGE) %>>範囲指定</label>
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<div id="idTargetKikanArea_Start">
					<%If apblnIsAspit Then%>
					<input type="text" id="dateTaishoDateFrom_Y" class="txtNum4" maxlength="4" aspitdate="true" value="<% cwStr(cfYear(apstrTaishoDateFrom)) %>">年
					<%Else%>
					<select id="dateTaishoDateFrom_Y" aspitdate="true">
						<% Call csMakeNumberList((Year(Now)-1), (Year(Now)+1), 4, cfYear(apstrTaishoDateFrom), NULL) %>
					</select>年
					<%End If%>
					<select id="dateTaishoDateFrom_M" aspitdate="true">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTaishoDateFrom), NULL) %>
					</select>月
					<span id="idTargetKikanArea_Start_Day">
						<select id="dateTaishoDateFrom_D" aspitdate="true">
							<% Call csMakeNumberList(1, 31, 2, cfDay(apstrTaishoDateFrom), NULL) %>
						</select>日
						<span id="dateTaishoDateFrom_W"></span>&nbsp;
						<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('dateTaishoDateFrom_Y', 'dateTaishoDateFrom_M', 'dateTaishoDateFrom_D', '対象期間From', '', afGetYoubi_Start, '<%=Year(Now)-1%>', '<%=Year(Now)+1%>', 100, 180);">
						<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
					～
				</div>
				<div id="idTargetKikanArea_End">
					<%If apblnIsAspit Then%>
					<input type="text" id="dateTaishoDateTo_Y" class="txtNum4" maxlength="4" aspitdate="true" value="<% cwStr(cfYear(apstrTaishoDateTo)) %>">年
					<%Else%>
					<select id="dateTaishoDateTo_Y" aspitdate="true">
						<% Call csMakeNumberList((Year(Now)-1), (Year(Now)+1), 4, cfYear(apstrTaishoDateTo), NULL) %>
					</select>年
					<%End If%>
					<select id="dateTaishoDateTo_M" aspitdate="true">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTaishoDateTo), NULL) %>
					</select>月
					<span id="idTargetKikanArea_End_Day">
						<select id="dateTaishoDateTo_D" aspitdate="true">
							<% Call csMakeNumberList(1, 31, 2, cfDay(apstrTaishoDateTo), NULL) %>
						</select>日
						<span id="dateTaishoDateTo_W"></span>&nbsp;
						<img id="idCalender3" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('dateTaishoDateTo_Y', 'dateTaishoDateTo_M', 'dateTaishoDateTo_D', '対象期間To', '', afGetYoubi_End, '<%=Year(Now)-1%>', '<%=Year(Now)+1%>', 100, 180);">
						<img id="idCalender4" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
				</div>
				
			</td>
		</tr>
		<% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
		<tr>
			<td class="cell_header">
				<%If aplngFcMode = G_CON_FC_MODE_SEE Then%>
				企業名(R)
				<%Else%>
				企業名(E)
				<%End If%>
			</td>
			<td class="cell_field" colspan="3">
				<select id="idKigyoSelector" class="sel_100per">
				</select>
				<%'企業セレクト用hidden項目 %>
				<input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"     value="<% = apstrKigyo %>">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"     value="<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
		<% ElseIf aplngFcMode = G_CON_FC_MODE_SVR Then %>
		<input type="hidden" id="idKigyoSelector" value="0">
		<% Else %>
		<input type="hidden" id="idKigyoSelector" value="<%= Session("wk_ComCd")%>">
		<% End If %>
		<% If aplngFcMode = G_CON_FC_MODE_NORMAL And apstrWkComType = CON_TENPO Then %>
		<input type="hidden" id="idTenpoSelector" value="<% = Session("wk_BrcCd") %>">
		<% Else %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field" colspan="3">
				<select id="idTenpoSelector" class="sel_100per" size="4" multiple>
				</select>
				<%'店舗セレクト用hidden項目 %>
				<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"     value="<% = apstrTenpo %>">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header">
				表示対象データ
			</td>
			<td class="cell_field" colspan="3">
			    <span id="idTaishoDataRadio">
				    <label><input type="radio" name="rdoHyojiTaisho" id="rdoHyojiTaisho_<% cwStr(P_CON_RDO_HYOJI_TAISHO_SHOZOKU_TENPO) %>" 
				             value="<% cwStr(P_CON_RDO_HYOJI_TAISHO_SHOZOKU_TENPO) %>" <% = cfCompareToChecked(aplngHyojiTaisho, P_CON_RDO_HYOJI_TAISHO_SHOZOKU_TENPO) %>/>現在の所属店舗</label>
				    <label><input type="radio" name="rdoHyojiTaisho" id="rdoHyojiTaisho_<% cwStr(P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO) %>" 
				             value="<% cwStr(P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO) %>" <% = cfCompareToChecked(aplngHyojiTaisho, P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO) %>/>入力店舗</label>
			    </span>
			    <span id="idTaishoDataLabel">
				    <label>現在の所属店舗</label>
			    </span>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
                <span class="BushoNarrowArea" id="idBushoNarrowArea">
                    <img src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow" class="img_button"　width="30px" height="20px" style="display: none;">
                    <img src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp" class="img_button"　width="30px" height="20px" style="display: none;">
                </span>
                <br />
                部署名
			</td>
			<td class="cell_field" colspan="3">
				<select id="idBushoSelector" name="selBusho" class="sel_100per" size="4" multiple>
				</select>
				<%'部署セレクト用hidden項目 %>
				<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"                 value="<% = apstrBusho %>">
				<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect"              value="1">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"                 value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
                <% If Not apblnOnlyKigyoBusho Then %>
				    <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"             value="idTenpoSelector">
                <% End If %>
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"             value="idKigyoSelector">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn">
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"         value="idBushoNarrowArea">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"                 value="imgNarrow">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"                value="imgAllDisp">
     			<input type="hidden" aspitignore="true" id="idBushoSelector_OnlyKigyoBusho"            value ="<% = apblnOnlyKigyoBusho %>">
			    <input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>
			</td>
		</tr>
		<tr>
			<td class="cell_header" style="width:15%">
				従業員区分
			</td>
			<td class="cell_field" style="width:37%">
				<label><input type="checkbox" id="chkShainKubun1" name="chkShainKubun1" value="1" <% = cfCompareToChecked(apIsChkShainKubun1, True) %>/>社員</label>
				<label><input type="checkbox" id="chkShainKubun2" name="chkShainKubun2" value="1" <% = cfCompareToChecked(apIsChkShainKubun2, True) %>/>パート</label>
				<label><input type="checkbox" id="chkShainKubun3" name="chkShainKubun3" value="1" <% = cfCompareToChecked(apIsChkShainKubun3, True) %>/>アルバイト</label>
			</td>
			<td class="cell_header" style="width:15%">
				退職者
			</td>
			<td class="cell_field" style="width:*">
				<label><input type="radio" id="rdoTaishokuDisp_<% = P_CON_RDO_TAISHOKUSHA_DISP_ON %>"  name="rdoTaishokuDisp" value="<%=P_CON_RDO_TAISHOKUSHA_DISP_ON  %>" <% = cfCompareToChecked(aplngTaishokuDisp, P_CON_RDO_TAISHOKUSHA_DISP_ON) %>/>表示</label>
				<label><input type="radio" id="rdoTaishokuDisp_<% = P_CON_RDO_TAISHOKUSHA_DISP_OFF %>" name="rdoTaishokuDisp" value="<%=P_CON_RDO_TAISHOKUSHA_DISP_OFF %>" <% = cfCompareToChecked(aplngTaishokuDisp, P_CON_RDO_TAISHOKUSHA_DISP_OFF) %>/>非表示</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="3">
				管理区分
			</td>
			<td class="cell_field" colspan="3">
				<select id="idKanriKubunSelector" name="selKanriKbn" class="sel_100per">
				</select>
				<%'管理区分セレクト用hidden項目 %>
			    <input type="hidden" id="idKanriKubunSelector_InitValue"     value="<% = apstrKanriKbn1 %>">
			    <input type="hidden" id="idKanriKubunSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idKanriKubunSelector_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			    <input type="hidden" id="idKanriKubunSelector_IdKigyoSelect" value="idKigyoSelector">
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<select id="idKanriKubunSelector2" name="selKanriKbn2" class="sel_100per">
				</select>
			    <input type="hidden" id="idKanriKubunSelector2_InitValue"     value="<% = apstrKanriKbn2 %>">
			    <input type="hidden" id="idKanriKubunSelector2_FlagNoSelect"  value="1">
			    <input type="hidden" id="idKanriKubunSelector2_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			    <input type="hidden" id="idKanriKubunSelector2_IdKigyoSelect" value="idKigyoSelector">
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<select id="idKanriKubunSelector3" name="selKanriKbn3" class="sel_100per">
			    <input type="hidden" id="idKanriKubunSelector3_InitValue"     value="<% = apstrKanriKbn3 %>">
			    <input type="hidden" id="idKanriKubunSelector3_FlagNoSelect"  value="1">
			    <input type="hidden" id="idKanriKubunSelector3_ValueType"     value="<% = G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN %>">
			    <input type="hidden" id="idKanriKubunSelector3_IdKigyoSelect" value="idKigyoSelector">
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				従業員コード
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtShainCdFrom" name="txtShainCdFrom" class="txtNum8" maxlength="8" value="<% = apstrShainCdFrom %>">
				～
				<input type="text" id="txtShainCdTo"   name="txtShainCdTo" class="txtNum8" maxlength="8" value="<% = apstrShainCdTo %>">
				<label><input type="radio" id="rdoShainCdKbn_<% cwStr(P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE) %>" name="rdoShainCdKbn" value="<% cwStr(P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE) %>" <% = cfCompareToChecked(aplngShainCdKbn, P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE) %>/>値指定</label>
				<label><input type="radio" id="rdoShainCdKbn_<% cwStr(P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE) %>" name="rdoShainCdKbn" value="<% cwStr(P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE) %>" <% = cfCompareToChecked(aplngShainCdKbn, P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE) %>/>範囲指定</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				氏名
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtShainName" name="txtShainName" style="width:180px;" maxlength="20" value="<% = apstrShainName %>">
				<label><input type="radio" name="rdoShainNameKbn" id="rdoShainNameKbn_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>" 
				          value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>" <% = cfCompareToChecked(aplngShainNameKbn, G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>/>部分一致</label>
				<label><input type="radio" name="rdoShainNameKbn" id="rdoShainNameKbn_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>" 
				          value="<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>" <% = cfCompareToChecked(aplngShainNameKbn, G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>/>完全一致</label>
				<label><input type="radio" name="rdoShainNameKbn" id="rdoShainNameKbn_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>" 
				          value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>" <% = cfCompareToChecked(aplngShainNameKbn, G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>/>前方一致</label>
				<label><input type="radio" name="rdoShainNameKbn" id="rdoShainNameKbn_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>" 
				          value="<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>" <% = cfCompareToChecked(aplngShainNameKbn, G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>/>後方一致</label>
			</td>
		</tr>
		<tr class="tr-dl-taisho">
			<td class="cell_header">
				DL対象
			</td>
			<td class="cell_field" colspan="3">
				<label><input type="radio" name="rdoDLTaisho" id="rdoDLTaisho_<% cwStr(P_CON_RDO_DOWNLOAD_ALL) %>" 
				          value="<% cwStr(P_CON_RDO_DOWNLOAD_ALL) %>" <% = cfCompareToChecked(aplngDLTaisho, P_CON_RDO_DOWNLOAD_ALL) %>/>全て</label>
				<label><input type="radio" name="rdoDLTaisho" id="rdoDLTaisho_<% cwStr(P_CON_RDO_DOWNLOAD_ERR) %>" 
				          value="<% cwStr(P_CON_RDO_DOWNLOAD_ERR) %>" <% = cfCompareToChecked(aplngDLTaisho, P_CON_RDO_DOWNLOAD_ERR) %>/>絞り込む</label>
                (
				<label><input type="checkbox" id="chkDLTaisho_Error" name="chkDLTaisho_Error" value="1" <% = cfCompareToChecked(apIsChkDLTaisho_Error, True) %>/>エラー</label>
				<label><input type="checkbox" id="chkDLTaisho_ModifyExist" name="chkDLTaisho_ModifyExist" value="1" <% = cfCompareToChecked(apIsChkDLTaisho_ModifyExist, True) %>/>修正あり</label>
				<label><input type="checkbox" id="chkDLTaisho_NotExistTimeStamp" name="chkDLTaisho_NotExistTimeStamp" value="1" <% = cfCompareToChecked(apIsChkDLTaisho_NotExistTimeStamp, True) %>/>打刻なし</label>
                )
	            <input type="hidden" id="hidDLTaishoDispFlg"     name="hidDLTaishoDispFlg"  value="">
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				DLパターン
			</td>
			<td class="cell_field" colspan="3">
				<%If agintJyoken_DlPatternCnt_J <> 0 Then%>
				<select id="selDlPattern_J" name="selDlPattern_J" class="sel_100per" <%If agintJyoken_DlPatternCnt_K <> 0 Then Response.Write("style='display:none';") End If%>>
					<% Call csMakeTblList(agarrJyoken_DlPatternTbl_J, agintJyoken_DlPatternCnt_J, 0, 1, 0) %>
				</select>
				<%End If%>
				<%If agintJyoken_DlPatternCnt_K <> 0 Then%>
				<select id="selDlPattern_K" name="selDlPattern_K" class="sel_100per">
					<% Call csMakeTblList(agarrJyoken_DlPatternTbl_K, agintJyoken_DlPatternCnt_K, 0, 1, 0) %>
				</select>
				<%End If%>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				DLファイル名
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" id="txtDlFileName" name="txtDlFileName" style="width:330px;" maxlength="50" value="<% = apstrDlFileName %>" />
				<span id="idDlInitFileName"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				圧縮形式
			</td>
			<td class="cell_field" colspan="3">
				<%
				'2011/05/19 鈴木
				' Zip圧縮にはAPサーバーにvjlib.dllのインストールが必要な為、とりあえず選択不可としておく。
				' バッチ側はZip圧縮処理に対応済み。
				%>
				<label><input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_RDO_ARCHIVE_TYPE_CAB) %>" value="<% cwStr(P_CON_RDO_ARCHIVE_TYPE_CAB) %>" <% = cfCompareToChecked(aplngArchiveType, P_CON_RDO_ARCHIVE_TYPE_CAB) %>/>CAB形式</label>
				<!--
				<label><input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_RDO_ARCHIVE_TYPE_ZIP) %>" value="<% cwStr(P_CON_RDO_ARCHIVE_TYPE_ZIP) %>" <% = cfCompareToChecked(aplngArchiveType, P_CON_RDO_ARCHIVE_TYPE_ZIP) %>/>ZIP形式</label>
				-->
				<label><input type="radio" name="rdoArchiveType" id="rdoArchiveType_<% cwStr(P_CON_RDO_ARCHIVE_TYPE_NON) %>" value="<% cwStr(P_CON_RDO_ARCHIVE_TYPE_NON) %>" <% = cfCompareToChecked(aplngArchiveType, P_CON_RDO_ARCHIVE_TYPE_NON) %>/>非圧縮</label>
			</td>
		</tr>
		</table>
		
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="afOnClickResetButton();" style="margin-top:5px; float:right;" />
		
	</div>
	<%'hidden項目%>
	<input type="hidden" id="hidShoriMode"     name="hidShoriMode"  value="3">
	<input type="hidden" id="hidFcMode"        name="hidFcMode"     value="<%= aplngFcMode %>">
	<input type="hidden" id="hidKitenDay"      name="hidKitenDay"   value="<%= apstrKitenDay %>">
	<input type="hidden" id="hidShimeDay"      name="hidShimeDay"   value="<%= apstrShimeDay %>">
	<input type="hidden" id="hidGatsudoFlg"    name="hidGatsudoFlg" value="<%= aplngGatsudoFlg %>">
	<input type="hidden" id="hidKintaiPattern" name="hidKintaiPattern" />
	<%
	If agintJyoken_DlPatternCnt_J <> 0 Then
		For xIdx = 0 To UBound(agarrJyoken_DlPatternTbl_J, 2)
	%>
	<input type="hidden" id="hidDlFileName_<%= agarrJyoken_DlPatternTbl_J(0, xIdx)%>" name="hidDlFileName_<%= agarrJyoken_DlPatternTbl_J(0, xIdx)%>" value="<%= agarrJyoken_DlPatternTbl_J(2, xIdx)%>" />
	<input type="hidden" id="hidKintaiPattern_<%= agarrJyoken_DlPatternTbl_J(0, xIdx)%>" name="hidKintaiPattern_<%= agarrJyoken_DlPatternTbl_J(0, xIdx)%>" value="<%= agarrJyoken_DlPatternTbl_J(3, xIdx)%>" />
	<%
		Next
	End If
	%>
	<%
	If agintJyoken_DlPatternCnt_K <> 0 Then
		For xIdx = 0 To UBound(agarrJyoken_DlPatternTbl_K, 2)
	%>
	<input type="hidden" id="hidDlFileName_<%= agarrJyoken_DlPatternTbl_K(0, xIdx)%>" name="hidDlFileName_<%= agarrJyoken_DlPatternTbl_K(0, xIdx)%>" value="<%= agarrJyoken_DlPatternTbl_K(2, xIdx)%>" />
	<input type="hidden" id="hidKintaiPattern_<%= agarrJyoken_DlPatternTbl_K(0, xIdx)%>" name="hidKintaiPattern_<%= agarrJyoken_DlPatternTbl_K(0, xIdx)%>" value="<%= agarrJyoken_DlPatternTbl_K(3, xIdx)%>" />
	<%
		Next
	End If
	'共通セレクトボックス用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= aplngFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= aplngTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
    <input type="hidden" id="strLogName" value="<% cwStr(SESSION("PROCID")) %>" />
</form>
<%
End Sub
%>
