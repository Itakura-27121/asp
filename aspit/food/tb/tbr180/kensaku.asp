<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 14.6.16  勤怠日付切替対応 by 高木
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************


Function afMain_Kensaku()
'************************************************************************
'*  関数名      : Function afMain_Kensaku()
'*  機能概要    : 検索部ﾃﾞｰﾀ取得処理
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************

	afMain_Kensaku = False


	'基点日取得
	If Not afGetKitenbi() Then Exit Function

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_KIGYO_NONE
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If

    '部署リストの存在チェック
	If Not cfIsExistBushoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_BUSHO_NONE
		Exit Function
	End If
	
    '部署管理単位が企業単位のみ/店舗単位が含まれるかのﾁｪｯｸ
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi,  False, apblnOnlyKigyoBusho) Then
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
    End If
    
	'初期表示用の日付取得
	If Not afGetHiduke() Then Exit Function

	afMain_Kensaku = True

End Function


Function afGetKitenbi()
'************************************************************************
'*  関数名　　　: Function afGetKitenbi()
'*  機能概要　　: 閉店店舗用の基点日取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanbi	'決算日
Dim xGatsudoFlg	'月度フラグ
Dim xSystemDate	'システム日付[yyyy/mm/dd]


	afGetKitenbi = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算日,月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_企業 "
	xSql = xSql & "   LEFT JOIN M_企業修正 "
	xSql = xSql & "     ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & "  WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKitenbi(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_KESSAN_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ
	xSystemDate = Left(cfSetDatetime(), 10)

	'月度を検索
	Call csGetGetudo(xSystemDate, xKessanbi, xGatsudoFlg, apstrKigyoGatsudo)
	'月度開始日検索
	Call csGetGetudoDate(apstrKigyoGatsudo, xKessanbi, xGatsudoFlg, apstrKigyoGatsudoStart, apstrKigyoGatsudoEnd)

	'基点日設定
	apstrKitenbi = apstrKigyoGatsudoStart


	afGetKitenbi = True

End function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　　: Function afGetHiduke()
'*  機能概要　　: 初期表示用の日付取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'*              : Rev 14.6.16 勤怠日付切替対応 by 高木
'*              : Rev 14 7.16 勤怠日付切替追加対応 by 安田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'決算ﾃﾞｰﾀ
Dim xSystemDate	'システム日付[yyyy/mm/dd hh:mm:ss]
Dim xGatsudoPA	'PA当月度
Dim xFcTenpoFlg
Dim xKigyoCd

Dim xSystemDate2

	afGetHiduke = False
	
	If Not afGetFCExistKintaiKihon(xFcTenpoFlg) Then
		apintMsgCd = 99
		Exit Function
	Else
		If Clng(xFcTenpoFlg) = 0 Then
			xKigyoCd = aplngLogonKigyoCd
		Else
			xKigyoCd = Clng(xFcTenpoFlg)
		End If
	End If

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA, ISNULL(勤怠修正区分,0) AS 勤怠修正区分 "
	xSql = xSql & "   ,日付切替区分 "	'-- Rev 14.6.16 勤怠日付切替対応 add 高木
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "   LEFT JOIN M_企業修正 "
	xSql = xSql & "     ON M_勤怠基本.企業CD = M_企業修正.企業CD "
	xSql = xSql & "  WHERE M_勤怠基本.企業CD = " & xKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(Err.Number,"afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_DATA_NONE
		'検索データ無し
			Select Case CStr(SESSION("PROCID"))
				Case P_CON_HONBU, P_CON_SVR
				'本部・SVR　⇒エラーとする
					apintErrCd = P_CON_ERR_M_KINTAI_NONE
					Exit Function

				Case P_CON_SEE, P_CON_SOR
				'ジー・ザー　⇒M_企業の情報でセット
					apstrTodayDate    = Left(cfSetDatetime(), 10)
					apstrGatsudo      = apstrKigyoGatsudo
					apstrGatsudoStart = apstrKigyoGatsudoStart
					apstrGatsudoEnd   = apstrKigyoGatsudoEnd
					apstrKintaiShuseiKbn = 0
			End Select

		Case SQL_SUCCESS
		'検索データ有り
			
		'▼ Rev 14.5.22 勤怠日付切替対応 add 高木
			'■本日日付を取得（※日付切替区分対応） 

			'システム日付
''			xSystemDate = cfSetDatetime()
			xSystemDate2=cfSetDatetime()

		    If xData(1,0) = "00:00" Then
		        xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
		    Else        
		        If xData(6,0) = "0" Then
		            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
		                xSystemDate = Format(DateAdd("d", -1, xSystemDate2),"YYYY/MM/DD")
		            Else                
		                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
		            End If            
		        Else
		            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
		                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
		            Else
		                xSystemDate = Format(DateAdd("d", 1, xSystemDate2),"YYYY/MM/DD")
		            End If            
		        End If    
		    End If

			'当日度取得
''			Call csGetTodayDate(xSystemDate, xData(1,0), apstrTodayDate)
			apstrTodayDate=xSystemDate

		'▲ Rev 14.5.22 add 高木
			
			'当月度取得
			Call csGetGetudo(xSystemDate, xData(0,0), xData(2,0), apstrGatsudo)
			'当月度開始日
			Call csGetGetudoDate(apstrGatsudo, xData(0,0), xData(2,0), apstrGatsudoStart, apstrGatsudoEnd)
			'PA当月度
			Call csGetGetudo(xSystemDate, xData(3,0), xData(4,0), xGatsudoPA)
			If apstrGatsudo < xGatsudoPA Then
				apstrGatsudo = xGatsudoPA
			End If
			'勤怠修正区分
			apstrKintaiShuseiKbn = CStr(xData(5,0))
	End Select


	afGetHiduke = True

End function


Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakeHtml_Kensaku()
'*  機能概要    : 検索画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************
Dim xIdx
Dim xTable
Dim xTitle
Dim xField
Dim xField_2
Dim xKigyoTitle
Dim xKigyoCode


	xTable   = "width:100%;"
	xTitle   = "width:80px;"
	xField   = "width:300px;"
	xField_2 = "width:auto;"

	xKigyoTitle = ""
	xKigyoCode  = aplngLogonKigyoCd
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case P_CON_SVR
		'SVR
			xKigyoCode = 0
	End Select

%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="<%=xTable%>">
	<%'検索条件%>
    <tr>
		<td class="cell_header" width="100px">検索条件</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="1" name="rdoKensakuType" id="rdoKensakuType_1" onclick="afInnerHtml_Date();asSetPreviewDisabled();" checked>
				<label for="rdoKensakuType_1">実績</label>&nbsp;
			<input type="radio" value="2" name="rdoKensakuType" id="rdoKensakuType_2" onclick="afInnerHtml_Date();asSetPreviewDisabled();">
				<label for="rdoKensakuType_2">打刻詳細(エラー含む)</label>
		</td>
	</tr>
	<%'日付指定%>
    <tr>
		<td class="cell_header">日付指定</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="1" name="rdoSearch" id="rdoSearch_1" onclick="afInnerHtml_Date();" checked>
				<label for="rdoSearch_1">月度指定</label>&nbsp;
			<input type="radio" value="2" name="rdoSearch" id="rdoSearch_2" onclick="afInnerHtml_Date();">
				<label for="rdoSearch_2">日付範囲指定</label>
		</td>
	</tr>
	<%'対象期間%>
    <tr>
		<td class="cell_header" id="idDateTitle">対象期間</td>
		<td class="cell_field" colspan="3">
			<span id="spnDate"></span>
			<input type="hidden" id="idhidDateGatsudo" value=""><%'月度[yyyy/mm/dd]%>
			<input type="hidden" id="idhidDateFrom"    value=""><%'日付From[yyyy/mm/dd]%>
			<input type="hidden" id="idhidDateTo"      value=""><%'日付To[yyyy/mm/dd]%>
		</td>
	</tr>


<%	'企業名
	If Cstr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= xKigyoCode %>">
<%	Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class='cell_header'><%=xKigyoTitle%></td>
		<td class='cell_field' colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
	</tr>
<%	End If

	'店舗名
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
<%	ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%	End If%>

	<%'部署名%>
	<tr>
		<td class="cell_header" rowspan="2">部署名</td>
		<td class="cell_field" rowspan="2">
            <select id="idBushoSelector" name="selBusho" class="sel_100per" size="6" style="margin:2px 0px" multiple></select>
			<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"    name="Select_Busho_InitValue"    value="">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect" name="Select_Busho_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"    value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
            <% If Not apblnOnlyKigyoBusho Then %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"                                 value="idTenpoSelector">
            <% End If %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"                                 value="idKigyoSelector">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn"                                value="1">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>          
		</td>
	<%'管理区分条件%>
		<td class="cell_header">管理区分条件</td>
		<td class="cell_field">
			<input type="radio" name="rdoKanriKbnType" value="0" id="rdoKanriKbnType_0" onclick="asChangeKanriKubun();" checked>
				<label for="rdoKanriKbnType_0">OR</label>
			<input type="radio" name="rdoKanriKbnType" value="1" id="rdoKanriKbnType_1" onclick="asChangeKanriKubun();">
				<label for="rdoKanriKbnType_1">AND</label>
		</td>
	</tr>
	<%'管理区分%>
	<tr>
		<td class="cell_header">管理区分</td>
		<td class="cell_field">
			<%'multiple%>
			<select id="idKanriKubun2Selector" name="selKanriKbn" class="sel_100per" size="4" multiple></select>
			<input type="hidden" id="idSelect_KanriKubun2_InitValue"    name="Select_Kigyo_InitValue"    value="">
			<input type="hidden" id="idSelect_KanriKubun2_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
			<%'single%>
			<table id="tblKanriKubun123" class="nodisp" width="100%" height="100%">
			<tr>
				<td>
					<select id="idKanriKubun2Selector1" name="selKanriKbn1" class="sel_100per"></select>
					<input type="hidden" id="idSelect_KanriKubun2_InitValue1" value="">
					<input type="hidden" id="idSelect_KanriKubun2_FlagNoSelect1" value="1">
				</td>
			</tr>
			<tr>
				<td>
					<select id="idKanriKubun2Selector2" name="selKanriKbn2" class="sel_100per"></select>
					<input type="hidden" id="idSelect_KanriKubun2_InitValue2" value="">
					<input type="hidden" id="idSelect_KanriKubun2_FlagNoSelect2" value="1">
				</td>
			</tr>
			<tr>
				<td>
					<select id="idKanriKubun2Selector3" name="selKanriKbn3" class="sel_100per"></select>
					<input type="hidden" id="idSelect_KanriKubun2_InitValue3" value="">
					<input type="hidden" id="idSelect_KanriKubun2_FlagNoSelect3" value="1">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<%'従業員区分%>
    <tr>
		<td class="cell_header">従業員区分</td>
		<td class="cell_field">
<%	If Cstr(Session("wk_ComType")) = CON_TENPO And CStr(apstrKintaiShuseiKbn) = "1" Then%>
			<input type="radio" name="rdoJugyoinKbn" value="0" id="rdoJugyoinKbn_0" disabled>
				<label for="rdoJugyoinKbn_0">社員</label>
			<input type="radio" name="rdoJugyoinKbn" value="1" id="rdoJugyoinKbn_1" disabled checked>
				<label for="rdoJugyoinKbn_1">ＰＡ</label>
			<input type="radio" name="rdoJugyoinKbn" value="2" id="rdoJugyoinKbn_2" disabled>
				<label for="rdoJugyoinKbn_2">全員</label>
<%	Else%>
			<input type="radio" name="rdoJugyoinKbn" value="0" id="rdoJugyoinKbn_0">
				<label for="rdoJugyoinKbn_0">社員</label>
			<input type="radio" name="rdoJugyoinKbn" value="1" id="rdoJugyoinKbn_1">
				<label for="rdoJugyoinKbn_1">ＰＡ</label>
			<input type="radio" name="rdoJugyoinKbn" value="2" id="rdoJugyoinKbn_2" checked>
				<label for="rdoJugyoinKbn_2">全員</label>
<%	End If%>
		</td>
	<%'表示対象データ%>
		<td class="cell_header" rowspan="2">表示対象データ</td>
		<td class="cell_field" rowspan="2">
			<input type="radio" name="rdoTaishou" value="0" id="rdoTaishou_0">
				<label for="rdoTaishou_0">現在の所属の店舗で集約して表示</label>
			<br>
			<input type="radio" name="rdoTaishou" value="1" id="rdoTaishou_1" checked>
				<label for="rdoTaishou_1">入力実績の店舗で表示</label>
		</td>
	</tr>
	<%'従業員区分%>
    <tr>
		<td class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"	value="idJyugyoinName">
			<input type="hidden" class="Id_Value"	value="txtJyugyoin">
			<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
			<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
            <input type="hidden" class="Id_Busho"	value="idBushoSelector">
			<input type="hidden" class="LayerTop"	value="100">
			<input type="hidden" class="LayerLeft"	value="100">
		</td>
		<td class="cell_field">
			<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" value="">
			<span id="idJyugyoinName"></span>
		</td>
	</tr>

</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<%'ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Jyugyoin2_LayerTop"    value="50">
	<input type="hidden" id="idSearch_Jyugyoin2_LayerLeft"   value="50">
	<input type="hidden" id="idSearch_Jyugyoin2ValueFieldId" value="txtJyugyoin">
	<input type="hidden" id="idSearch_Jyugyoin2NameFieldId"  value="idJyugyoinName">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultYearFieldId"  value="hidJyugyoinDefaultYear">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultDayFieldId"   value="hidJyugyoinDefaultDay">
	<%'従業員検索レイヤー用日付%>
	<input type="hidden" id="hidJyugyoinDefaultYear">
	<input type="hidden" id="hidJyugyoinDefaultMonth">
	<input type="hidden" id="hidJyugyoinDefaultDay">

	<%'引継項目%>
	<input type="hidden" id="idhidKintaiShuseiKbn" value="<%= apstrKintaiShuseiKbn %>">

	<%'入力チェック用項目%>
	<input type="hidden" id="idhidNowGatsudo" value="<%=apstrGatsudo%>">
	<input type="hidden" id="idhidNowToday"   value="<%=apstrTodayDate%>">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>

<%
Function afGetFCExistKintaiKihon(ByRef rFcTenpoFlg)
'************************************************************************
'*  関数名　　　  : Function afGetFCExistKintaiKihon()
'*  機能概要　　  : 勤怠基本マスタのFC店舗設定を取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 14. 7.16 勤怠日付切替追加対応 by 安田
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xList()

	afGetFCExistKintaiKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT M_勤怠基本.企業CD "
	xSql = xSql & "  FROM M_勤怠基本 "
	xSql = xSql & " INNER JOIN M_企業修正 "
	xSql = xSql & "    ON M_勤怠基本.企業CD = M_企業修正.企業CD "	
	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD IN " 
	xWhere = xWhere & "		 (SELECT FCｵｰﾅｰ企業CD FROM M_店舗 "
	xWhere = xWhere & "		   WHERE 企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xWhere = xWhere & "		   AND   店舗CD = " & CLng(Trim(CStr(Session("wk_BrcCD")))) & ") "
	xWhere = xWhere & "   AND M_企業修正.ＦＣ店舗設定 = 1 "
	
	Select Case cfMkArraySearchData(xSql & xWhere, xCnt, xList, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetFCExistKintaiKihon(meisai_sql.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			apintMsgCd = 99
			Exit Function
		Case SQL_DATA_NONE
			rFcTenpoFlg = 0
		Case SQL_SUCCESS
			rFcTenpoFlg = xList(0,0)
	End Select
	
	afGetFCExistKintaiKihon = True

End Function
%>