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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/gyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/gyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmff10/const.asp"-->
<!--#INCLUDE FILE="../tmff10/default_html.asp"-->
<!--#INCLUDE FILE="../tmff10/meisaiInsert_layer_js.asp"-->
<!--#INCLUDE FILE="../tmff10/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmff10/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax.asp
'*  機能概要    : 新規登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintPatternCD				= apRequestDataMap.GetLng("intPatternCD",0)
	apintKbn					= apRequestDataMap.GetInt("intKbn",0)
	apintResultCode	= G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Layer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_Layer()
'************************************************************************
'*  関数名      : Sub asMain_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	If apstrSourceId <> "InsertLayer" Then 
	'複写登録・更新
		'--------------------------------------------------------
		' 表示用データを取得
		'--------------------------------------------------------
		If Not afGetData() Then
			Exit Sub
		End If
	End If 
End Sub



Function afGetData()
'************************************************************************
'*  関数名      : Function afGetData
'*  機能概要    : 表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetData = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻1 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻1 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻2 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻2 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻3 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻3 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分  "
	xSql = xSql & "   , M_業態.業態名称 "
	xSql = xSql & "   , M_店舗.店舗名称  "
	xSql = xSql & "   , MT_店舗選択表示.表示順 "
	xSql = xSql & " FROM  M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "   LEFT JOIN M_業態  "
	xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_業態.企業CD  "
	xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = M_業態.業態CD  "
	xSql = xSql & "   LEFT JOIN M_店舗  "
	xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD  "
	xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = M_店舗.店舗CD  "
	xSql = xSql & "   LEFT JOIN MT_店舗選択表示  "
	xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = MT_店舗選択表示.表示企業CD  "
	xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = MT_店舗選択表示.表示店舗CD  "
	xSql = xSql & " WHERE "
	xSql = xSql & "           M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
	xSql = xSql & "       AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(apintPatternCD, 5, 0)		'ﾊﾟﾀｰﾝCD,Numeric(8, 0)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrRecordTbl, "afGetData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetData = True
	
End Function



Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : 新規・更新・複写レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xintPatternRyakuName      'ﾊﾟﾀｰﾝ略称
	Dim xstrPatternName           'パターン名称
	Dim xstrShihutoTimeFrom       'ｼﾌﾄ時間From
	Dim xstrShihutoTimeTo         'ｼﾌﾄ時間To
	Dim xstrShihutoRestTime1From  'ｼﾌﾄ休憩時間1From
	Dim xstrShihutoRestTime1To    'ｼﾌﾄ休憩時間1To
	Dim xstrShihutoRestTime2From  'ｼﾌﾄ休憩時間2From
	Dim xstrShihutoRestTime2To    'ｼﾌﾄ休憩時間2To
	Dim xstrShihutoRestTime3From  'ｼﾌﾄ休憩時間3From
	Dim xstrShihutoRestTime3To    'ｼﾌﾄ休憩時間3To
	Dim xlngHyojiJun              '表示順
	Dim xHyojiSeigyo              '表示制御
	Dim xTenpoHyojijun            '店舗表示順
	Dim xGyotaiCD                 '業態CD
	Dim xintKbn

	If apstrSourceId = "InsertLayer" Then 
	'【新規】
		xstrPatternName          = ""
		xintPatternRyakuName     = ""
		xGyotaiCD                = 0
		xTenpoHyojijun           = 0
		xstrShihutoTimeFrom      = 0
		xstrShihutoTimeTo        = 0
		xstrShihutoRestTime1From = 0
		xstrShihutoRestTime1To   = 0
		xstrShihutoRestTime2From = 0
		xstrShihutoRestTime2To   = 0
		xstrShihutoRestTime3From = 0
		xstrShihutoRestTime3To   = 0
		xlngHyojiJun             = 9999
		xHyojiSeigyo             = 0
		xintKbn                  = 2
	Else
	'【更新】【複写】
		xstrPatternName          = aparrRecordTbl(2,0)
		xintPatternRyakuName     = aparrRecordTbl(3,0)
		xGyotaiCD                = aparrRecordTbl(4,0)
		xTenpoHyojijun           = aparrRecordTbl(18,0)
		xstrShihutoTimeFrom      = aparrRecordTbl(6,0)
		xstrShihutoTimeTo        = aparrRecordTbl(7,0)
		xstrShihutoRestTime1From = aparrRecordTbl(8,0)
		xstrShihutoRestTime1To   = aparrRecordTbl(9,0)
		xstrShihutoRestTime2From = aparrRecordTbl(10,0)
		xstrShihutoRestTime2To   = aparrRecordTbl(11,0)
		xstrShihutoRestTime3From = aparrRecordTbl(12,0)
		xstrShihutoRestTime3To   = aparrRecordTbl(13,0)
		xlngHyojiJun             = aparrRecordTbl(14,0)
		xHyojiSeigyo             = aparrRecordTbl(15,0)
		xintKbn                  = apintKbn
	End If
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
<form id="frmInsert" name="frmInsert">
	<div style="width: 100%">
	    <table style="100%"  style="margin-top: 10px;"><tr>
	    	<%If apstrSourceId = "UpdateLayer" Then
	    	'【更新】%>
				<%If apintKbn = 0 Then
				'企業共通%>
					<td class="cell_alltenpo" style="width:250px">企業共通</td>
				<%ElseIf apintKbn = 1 Then
				'業態共通%>
					<td class="cell_gyotai" style="width:250px"><% = aparrRecordTbl(16,0)%>共通</td>
				<%ElseIf apintKbn = 2 Then
				'店舗個別%>
					<td class="cell_tenpo" style="width:250px"><% = aparrRecordTbl(17,0)%>個別</td>
				<%End If%>
			<%Else%>
				<td style="width:250px">&nbsp;</td>
			<%End If%>
		    <td  style="width:300px;" class="cell_right">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset_Insert" class="img_button img_right"
		 	alt="入力リセット" title="入力リセット" />
		 	</td>
		 </tr></table>
	</div>
	<table id="tblMain" width="550px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<colgroup>
		<col width="140px" />
		<col width="auto" />
	</colgroup>
	<%If apintWkComType <> CON_TENPO Then
	'本部ログイン時%>
		<tr <%If apstrSourceId = "UpdateLayer" Then%>style="display:none;"<%End If%>>
			<td class="cell_header cell_center" nowrap>設定単位</td>
			<td class="cell_field clearfix" nowrap>
				<div class="left">
					<label for="intSetteiTaniMethod_<%=P_CON_ALLTENPO_COMMON%>">
						<input type="radio" name="intSetteiTaniMethod"	 id="intSetteiTaniMethod_<%=P_CON_ALLTENPO_COMMON%>"
						 value="<%=P_CON_ALLTENPO_COMMON%>" <% = cfCompareToChecked(xintKbn, P_CON_ALLTENPO_COMMON) %>
						 />企業共通
					</label>
					<label for="intSetteiTaniMethod_<%=P_CON_GYOTAI_COMMON%>">
						<input type="radio" name="intSetteiTaniMethod"	 id="intSetteiTaniMethod_<%=P_CON_GYOTAI_COMMON%>"
						 value="<%=P_CON_GYOTAI_COMMON%>" <% = cfCompareToChecked(xintKbn, P_CON_GYOTAI_COMMON) %>
						 />業態共通
					</label>
					<label for="intSetteiTaniMethod_<%=P_CON_TENPO_ONLY%>">
						<input type="radio" name="intSetteiTaniMethod"	 id="intSetteiTaniMethod_<%=P_CON_TENPO_ONLY%>"
						 value="<%=P_CON_TENPO_ONLY%>"    <% = cfCompareToChecked(xintKbn, P_CON_TENPO_ONLY) %>
						 />店舗個別
					</label>
				</div>
			</td>
		</tr>
		<tr <%If apstrSourceId = "UpdateLayer" Then%>style="display:none;"<%End If%>>
			<td class="cell_header cell_center" nowrap>
				業態名
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idGyotaiSelector_Layer" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true"  id="idGyotaiSelector_Layer_InitValue"     value="<% = xGyotaiCD %>">
				<input type="hidden" aspitignore="true"  id="idGyotaiSelector_Layer_FlagNoSelect"  value="0">
				<input type="hidden" aspitignore="true"  id="idGyotaiSelector_Layer_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
		<tr <%If apstrSourceId = "UpdateLayer" Then%>style="display:none;"<%End If%>>
			<td class="cell_header_search cell_center TenpoSearchAreaOpenerSecond"  id="TenpoSearchlbl" nowrap>
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" id="TenpoSearchGlass">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector_Layer" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idTenpoSelector_Layer" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true"  id="idTenpoSelector_Layer_InitValue"     value="<% = xTenpoHyojijun %>">
				<input type="hidden" aspitignore="true"  id="idTenpoSelector_Layer_FlagNoSelect"  value="0">
				<input type="hidden" aspitignore="true"  id="idTenpoSelector_Layer_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		</tr>
	<%Else%>
		<input type="hidden" name="intSetteiTaniMethod"	 id="intSetteiTaniMethod_<%=P_CON_TENPO_ONLY%>"/>
		<input type="hidden" id="idGyotaiSelector_Layer" value="0">
		<input type="hidden" id="idTenpoSelector_Layer"  value="<%= aplngLogonTempoCd %>">
	<%End If%>

	<tr>
		<td class="cell_header cell_center" nowrap>パターン略称</td>
		<td class="cell_field clearfix" nowrap>
			<table height="100%" class="left">
			<tr><td align="left">
				<input type="text" id="idPatternRyakuName" class="left" maxlength="2" style="width: 30px;" value="<%= xintPatternRyakuName %>" />
			</td>
			<td align="left">全角1文字まで</td><tr>
			</table>
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>パターン名称</td>
		<td class="cell_field clearfix" nowrap>
			<table height="100%" class="left">
			<tr><td align="left">
				<input type="text" id="idPatternName" class="left" style="width: 240px; ime-mode:active;" maxlength="30" value="<%= xstrPatternName %>">
			</td>
			<td align="left">全角15文字まで</td><tr>
			</table>
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>シフト時間</td>
		<td class="cell_field clearfix" nowrap>
			<div class="left">
				<select id="idSelPatternTimeFromHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoTimeFrom,2), Null)%>
				</select>
				<label>：</label>
				<select id="idSelPatternTimeFromMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoTimeFrom,2), Null, True)%>
				</select>
				<label>&nbsp;～&nbsp;</label>
				<select id="idSelPatternTimeToHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoTimeTo,2), Null)%>
				</select>
				<label>：</label>
				<select id="idSelPatternTimeToMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoTimeTo,2), Null, True)%>
				</select>

				<input type="hidden" id="strShihutoTime_F"  value="<% = xstrShihutoTimeFrom %>">
				<input type="hidden" id="strShihutoTime_T"  value="<% = xstrShihutoTimeTo %>">
			</div>
			<img src="<%= G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" rowspan="3" nowrap>シフト休憩時間</td>
		<td class="cell_field clearfix" nowrap>
			<div class="left">
				<select id="idSelShihutoKyukeiTime1FromHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime1From,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime1FromMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime1From,2), "", True)%>
				</select>
				<label>&nbsp;～&nbsp;</label>
				<select id="idSelShihutoKyukeiTime1ToHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime1To,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime1ToMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime1To,2), "", True)%>
				</select>
				<input type="hidden" id="strShihutoRestTime1_F"  value="<% = xstrShihutoRestTime1From %>">
				<input type="hidden" id="strShihutoRestTime1_T"  value="<% = xstrShihutoRestTime1To %>">
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_field clearfix" nowrap>
			<div class="left">
				<select id="idSelShihutoKyukeiTime2FromHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime2From,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime2FromMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime2From,2), "", True)%>
				</select>
				<label>&nbsp;～&nbsp;</label>
				<select id="idSelShihutoKyukeiTime2ToHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime2To,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime2ToMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime2To,2), "", True)%>
				</select>
				<input type="hidden" id="strShihutoRestTime2_F"  value="<% = xstrShihutoRestTime2From %>">
				<input type="hidden" id="strShihutoRestTime2_T"  value="<% = xstrShihutoRestTime2To %>">
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_field clearfix" nowrap>
			<div class="left">
				<select id="idSelShihutoKyukeiTime3FromHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime3From,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime3FromMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime3From,2), "", True)%>
				</select>
				<label>&nbsp;～&nbsp;</label>
				<select id="idSelShihutoKyukeiTime3ToHour" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberList2(0, 23, 2, LEFT(xstrShihutoRestTime3To,2), "")%>
				</select>
				<label>：</label>
				<select id="idSelShihutoKyukeiTime3ToMinute" class="selNum2" aspitignore="true" >
				<%Call csMakeNumberListStep(0, 45, 15, 2, RIGHT(xstrShihutoRestTime3To,2), "", True)%>
				</select>
				<input type="hidden" id="strShihutoRestTime3_F"  value="<% = xstrShihutoRestTime3From %>">
				<input type="hidden" id="strShihutoRestTime3_T"  value="<% = xstrShihutoRestTime3To %>">
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>表示順</td>
		<td class="cell_field clearfix" nowrap>
			<%If xlngHyojiJun = "9999" Then xlngHyojiJun = "" End If%>
			<input type="text" id="idHyojijun" class="txtNum3 left" maxlength="3" value="<%= xlngHyojiJun %>" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>表示制御</td>
		<td class="cell_field clearfix" nowrap>
			<label for="chkHyojiSeigyo">
				<input type="checkbox" id="chkHyojiSeigyo" value="1"  <% = cfCompareToChecked(xHyojiSeigyo, 1) %> />
				入力画面に表示しない
			</label>
		</td>
	</tr>
	</table>
	
	<div style="width: 100%">
		<%If apstrSourceId = "UpdateLayer" Then 
		'【更新】%>
			<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" name="imgUpdate" class="img_button right" style="margin-top: 10px;"
			 alt="更新" title="更新" />
		<%Else%>
			<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" name="imgInsert" class="img_button right" style="margin-top: 10px;"
			 alt="登録" title="登録" />
		<%End If%>
	</div>
	<input type="hidden" id="hidPatternCD"  value="<% = apintPatternCD %>">
	<input type="hidden" id="hidstrKaishiTime"  value="">
	<%If apstrSourceId = "InsertLayer" Then %>
		<input type="hidden" id="hidOpenLayer"  value="0">
	<%ElseIf apstrSourceId = "UpdateLayer" Then %>
		<input type="hidden" id="hidOpenLayer"  value="1">
	<%Else%>
		<input type="hidden" id="hidOpenLayer"  value="2">
	<%End If%>
</form>
<%

	'JavaScriptを出力
	Call asCreateJavascriptHtml_MeisaiInsert_Layer()
End Sub
%>
