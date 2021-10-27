<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************


Function afMain_Kensaku()
'************************************************************************
'*  関数名      : Function afMain_Kensaku()
'*  機能概要    : 検索部ﾃﾞｰﾀ取得処理
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************

	afMain_Kensaku = False


	'基点日取得
	If Not afGetKitenbi() Then Exit Function

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If

	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If

'	'部署リストの存在チェック
'	If Not cfIsExsistBushoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
'		apintErrCd = P_CON_ERR_M_TENPO_NONE
'		Exit Function
'	End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
        apintErrCd = P_CON_ERR_DB_ERROR
        Exit Function
    End If

    'アプリ申請機能の利用企業かどうかの判定
    If Not afGetUseAppApply(aplngLogonKigyoCd, apblnUseAppApply) Then
        apintErrCd = P_CON_ERR_DB_ERROR
        Exit Function
    End If

	'勤怠基本マスタを取得する
	If Not afGetCommentType(P_CON_FROM_FILENAME_KENSAKU) Then Exit Function

	afMain_Kensaku = True

End Function


Function afGetUseAppApply(ByVal vlngLogonKigyoCd, ByRef rblnUseAppApply)
'************************************************************************
'*  関数名      : Function afGetUseAppApply()
'*  機能概要    : アプリ申請機能の利用企業かどうかの判定
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetUseAppApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql =  ""
    xSql = xSql & "SELECT * FROM [M_勤怠基本] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [勤怠シフトアプリ使用フラグ] = 1"
    xSql = xSql & " AND ([シフト申請使用フラグ] = 1 OR [休暇申請使用フラグ] = 1)"
    Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0) '企業CD
    
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetUseAppApply(kensakuLoad_test.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnUseAppApply = True
    Case SQL_DATA_NONE
        rblnUseAppApply = False
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUseAppApply = True
    
End Function


Function afGetKitenbi()
'************************************************************************
'*  関数名      : Function afGetKitenbi()
'*  機能概要    : 閉店店舗用の基点日取得処理
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()			'決算ﾃﾞｰﾀ
Dim xKessanbi		'決算日
Dim xGatsudoFlg		'月度フラグ
Dim xGatsudoStart	'月度開始日
Dim xGatsudoEnd		'月度終了日


	afGetKitenbi = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 締日,月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "  WHERE M_勤怠基本.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetKitenbi(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KINTAI
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ
	apstrSystemDate = Left(cfSetDatetime(), 10)

	'月度を検索
	Call csGetGetudo(apstrSystemDate, xKessanbi, xGatsudoFlg, apstrKigyoGatsudo)
	'月度開始日検索
	Call csGetGetudoDate(apstrKigyoGatsudo, xKessanbi, xGatsudoFlg, xGatsudoStart, xGatsudoEnd)

	'基点日設定
	apstrKitenbi = xGatsudoStart


	afGetKitenbi = True

End function


Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakeHtml_Kensaku()
'*  機能概要    : 検索画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xIdx
Dim xBackVal
Dim xSaiFlag
%>
<form method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
		<td class="cell_header" nowrap>出力条件</td>
		<td class="cell_field">
			<input type="radio" name="rdoOutputType" id="rdoOutputType_1" onclick="asSetDisabledFromOutputType();" value="1" checked>
				<label for="rdoOutputType_1">申請状況を確認</label>
			<input type="radio" name="rdoOutputType" id="rdoOutputType_2" onclick="asSetDisabledFromOutputType();" value="2">
				<label for="rdoOutputType_2">申請内容を確認</label>
			<input type="radio" name="rdoOutputType" id="rdoOutputType_3" onclick="asSetDisabledFromOutputType();" value="3">
				<label for="rdoOutputType_3" id="lblOutputType_3">コメント</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>検索条件</td>
		<td class="cell_field">
			<input type="radio" name="rdoKensakuJouken" id="rdoKensakuJouken_1" value="1" onclick="afInnerHtml_Date()" checked>
				<label for="rdoKensakuJouken_1">年月日</label>
			<input type="radio" name="rdoKensakuJouken" id="rdoKensakuJouken_2" value="2" onclick="afInnerHtml_Date()">
				<label for="rdoKensakuJouken_2">月度</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>
			<span id="spnTitle"></span></td>
		<td class="cell_field">
			<span id="spnDate"></span>
		</td>
	</tr>
<%If Cstr(Session("wk_ComType")) = CON_HONBU Then%>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
<%Else%>
	<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%=cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%End If%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
	<tr>
		<td class="cell_header" width="100px" nowrap>部署名</td>
		<td class="cell_field">
			<select id="idBushoSelector" name="selBusho" class="sel_100per"></select>
			<span id="idFlagManageBusho" ></span>
			<input type="hidden" id="idBushoSelector_InitValue"    name="Select_Busho_InitValue"    value="">
			<input type="hidden" id="idBushoSelector_FlagNoSelect" name="Select_Busho_FlagNoSelect" value="1">
            <input type="hidden" id="idBushoSelector_FlagManageBusho" name="Select_Busho_FlagManageBusho">
            <input type="hidden" id="idBushoSelector_ShiborikomiKbn" name="Select_Busho_ShiborikomiKbn" value="1">
            <% If Not apblnOnlyKigyoBusho Then %>
                <input type="hidden" id="idBushoSelector_IdTenpoSelect" name="Select_Busho_IdTenpoSelect" value="idTenpoSelector">
            <% Else %>
                <input type="hidden" id="idBushoSelector_IdTenpoSelect" name="Select_Busho_IdTenpoSelect" value="">
            <% End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>従業員区分</td>
		<td class="cell_field">
			<input type="radio" name="rdoJugyouinKubun" id="rdoJugyouinKubun_1" value="1">
				<label for="rdoJugyouinKubun_1">社員</label>
			<input type="radio" name="rdoJugyouinKubun" id="rdoJugyouinKubun_2" value="2">
				<label for="rdoJugyouinKubun_2">ＰＡ</label>
			<input type="radio" name="rdoJugyouinKubun" id="rdoJugyouinKubun_3" value="3" checked>
				<label for="rdoJugyouinKubun_3">全員</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search JugyoinSearchAreaOpener_Param" nowrap>
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"	value="idSyainNm">
			<input type="hidden" class="Id_Value"	value="idTxtShainCd">
			<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
			<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
			<input type="hidden" class="Id_Busho"	value="idBushoSelector">
			<input type="hidden" class="LayerTop"	value="100">
			<input type="hidden" class="LayerLeft"	value="100">
		</td>
		<td nowrap class="cell_field">
			<input type="text" name="txtSyainCd" id="idTxtShainCd" class="txtShainCodeClass txt_right" maxlength=8 onblur="cfConvertToHankaku(this);" onfocus="this.focus();">
			&nbsp;<span id="idSyainNm"></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>申請データ</td>
		<td class="cell_field">
			<input type="radio" name="rdoShinseiData" id="rdoShinseiData_1" value="1">
				<label for="rdoShinseiData_1">有</label>
			<input type="radio" name="rdoShinseiData" id="rdoShinseiData_2" value="2">
				<label for="rdoShinseiData_2">無</label>
			<input type="radio" name="rdoShinseiData" id="rdoShinseiData_3" value="3" checked>
				<label for="rdoShinseiData_3">全て</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>勤務形態</td>
		<td class="cell_field">
			<input type="radio" name="rdoKinmuKeitai" id="rdoKinmuKeitai_1" value="1">
				<label for="rdoKinmuKeitai_1">出勤</label>
			<input type="radio" name="rdoKinmuKeitai" id="rdoKinmuKeitai_2" value="2">
				<label for="rdoKinmuKeitai_2">休暇</label>
			<input type="radio" name="rdoKinmuKeitai" id="rdoKinmuKeitai_3" value="3" checked>
				<label for="rdoKinmuKeitai_3">全て</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>コメント入力</td>
		<td class="cell_field">
			<input type="radio" name="rdoCommentInput" id="rdoCommentInput_1" value="1">
				<label for="rdoCommentInput_1">有</label>
			<input type="radio" name="rdoCommentInput" id="rdoCommentInput_2" value="2">
				<label for="rdoCommentInput_2">無</label>
			<input type="radio" name="rdoCommentInput" id="rdoCommentInput_3" value="3" checked>
				<label for="rdoCommentInput_3">全て</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>出力単位</td>
		<td class="cell_field">
			<input type="radio" name="rdoDisplayOrder" id="rdoDisplayOrder_1" onclick="asSetDisabledFromOutputType();" value="1" checked>
				<label for="rdoDisplayOrder_1">従業員</label>
			<input type="radio" name="rdoDisplayOrder" id="rdoDisplayOrder_2" onclick="asSetDisabledFromOutputType();" value="2">
				<label for="rdoDisplayOrder_2">年月日</label>
			&nbsp;&nbsp;
			<input type="checkbox" name="chkDisplayPage" id="idchkDisplayPage" value="1" checked>
				<label for="idchkDisplayPage">選択した出力単位で改頁する</label>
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
	<input type="hidden" id="idSearch_Tenpo_LayerTop"   value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft"  value="50">
	<input type="hidden" id="idSelect_Tenpo_HideIdName" value="divKensakuMeisai">
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_JyugyoinValueFieldId"        value="idTxtShainCd">
	<input type="hidden" id="idSearch_JyugyoinNameFieldId"         value="idSyainNm">
	<input type="hidden" id="idSearch_JyugyoinDefaultYearFieldId"  value="idYearFrom">
	<input type="hidden" id="idSearch_JyugyoinDefaultMonthFieldId" value="idMonthFrom">
	<input type="hidden" id="idSearch_JyugyoinDefaultDayFieldId"   value="idDateFrom">
	<input type="hidden" id="idSearch_Jyugyoin_HideIdName"         value="divKensakuMeisai">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">

	<%'検索部保持項目 ※シフト入力から遷移した値をdefault値とする%>
	<input type="hidden" id="idhidOutputType"     value="">											<%'出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]%>
	<input type="hidden" id="idhidKensakuJouken"  value="1">										<%'検索条件[1:年月日/2:月度]%>
	<input type="hidden" id="idhidSelDateGatsudo" value="">											<%'月度[yyyy/mm]%>
	<input type="hidden" id="idhidSelDateFrom"    value="<%=CStr(Trim(Request("hidDateFrom")))%>">	<%'年月日From[yyyy/mm/dd]%>
	<input type="hidden" id="idhidSelDateTo"      value="<%=CStr(Trim(Request("hidDateTo")))%>">	<%'年月日To[yyyy/mm/dd]%>
	<input type="hidden" id="idhidShinseiData"    value="3">										<%'申請データ[1:有/2:無/3:全て]%>
	<input type="hidden" id="idhidselTenpo"       value="<%=CStr(Trim(Request("selTenpo")))%>">		<%'検索店舗INDEX%>
	<input type="hidden" id="idhidselBusho"       value="<%=CStr(Trim(Request("selBusyo")))%>">		<%'部署CD%>
	<input type="hidden" id="idhidKinmuKeitai"    value="3">										<%'勤務形態[1:出勤/2:休暇/3:全て]%>
	<input type="hidden" id="idhidJugyouinKubun"  value="3">										<%'従業員区分[1:社員/2:PA/3:全員]%>
	<input type="hidden" id="idhidShainCode"      value="<%=CStr(Trim(Request("txtSyainCd")))%>">	<%'従業員CD%>
	<input type="hidden" id="idhidCommentInput"   value="1">										<%'コメント入力[1:有/2:無/3:全て]%>
	<input type="hidden" id="idhidDisplayOrder"   value="1">										<%'出力単位ラジオ[1:従業員/2:年月日]%>
	<input type="hidden" id="idhidDisplayPage"    value="">											<%'出力単位チェック[1:選択した出力単位で改頁する]%>
	<input type="hidden" id="idhidShinseiType"    value="<%= apstrCommentTypeData(1,0) %>">			<%'[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]%>

    <input type="hidden" id="idhidOnlyKigyoBusho" value="<%= cfIIf(apblnOnlyKigyoBusho,1,0) %>" />  <%'[0:店舗部署連動/1:企業部署連動]%>
	<%'入力チェック用項目%>
	<input type="hidden" id="idhidDateGatsudo">		<%'月度[yyyy/mm]%>
	<input type="hidden" id="idhidDateFrom">		<%'年月日From[yyyy/mm/dd]%>
	<input type="hidden" id="idhidDateTo">			<%'年月日To[yyyy/mm/dd]%>
	<input type="hidden" id="idhidNowGatsudo" value="<%=apstrKigyoGatsudo%>">	<%'システム月度[yyyy/mm]%>
	<input type="hidden" id="idhidNowToday"   value="<%=apstrSystemDate%>">		<%'システム年月日[yyyy/mm/dd]%>
<%	xSaiFlag = 0
	xBackVal = apstrCommentTypeData(1,0)
	For xIdx = 0 To Ubound(apstrCommentTypeData,2)
		If CStr(apstrCommentTypeData(1,xIdx)) <> CStr(xBackVal) Then
			xSaiFlag = 1
		End If %>
	<input type="hidden" id="idhidCommentTypeTenpo_<%=xIdx%>" value="<%= apstrCommentTypeData(0,xIdx) %>">
	<input type="hidden" id="idhidCommentTypeVal_<%=xIdx%>"   value="<%= apstrCommentTypeData(1,xIdx) %>">
<%		xBackVal = apstrCommentTypeData(1,xIdx)
	Next%>
	<input type="hidden" id="idhidCommentTypeFlg"   value="<%= xSaiFlag %>">
	<input type="hidden" id="idhidCommentTypeCount" value="<%= Ubound(apstrCommentTypeData,2) %>">

	<%'明細部保持項目%>
	<input type="hidden" id="idhidClickShainCode">	<%'確認画面⇒明細画面に引き継ぐ社員CD%>

	<%'申請設定画面保持項目%>
	<input type="hidden" id="idhidReLoadFlag" value="">

	<%'シフト入力遷移フラグ%>
	<input type="hidden" id="idSelKigyo"          value="<%= CStr(Trim(Request("selKigyo"))) %>">
	<input type="hidden" id="idhidBackFlag_tef06" value="<%= apblnBackFlag_tef06 %>">

	<input type="hidden" id="idhidUseAppApply"    value="<%= cfIIf(apblnUseAppApply,1,0) %>">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>