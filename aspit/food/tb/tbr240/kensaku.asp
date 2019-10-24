<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>

<%
Function afMain_Kensaku()
'************************************************************************
'*  関数名　　　: Function afMain_Kensaku()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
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


	afMain_Kensaku = True

End Function
%>

<%
Function afGetKitenbi()
'************************************************************************
'*  関数名　　　: Function afGetKitenbi()
'*  機能概要　　: 閉店店舗用の基点日取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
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
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xKigyoTitle
Dim xKigyoCode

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

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<%'表示件数%>
    <tr>
		<td class="cell_header" nowrap width="80px">表示件数</td>
		<td class="cell_field"  nowrap>
			<select id="idselKensu" name="selKensu" class="selNum4">
				<option value="5" >5</option>
				<option value="10">10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50" selected>50</option>
			</select>
		</td>
	</tr>
<%	'企業名
	If Cstr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= xKigyoCode %>">
<%	Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class='cell_header' nowrap><%=xKigyoTitle%></td>
		<td class='cell_field'>
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
		</td>
	</tr>
<%	End If

	'店舗名
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
		</td>
	</tr>
<%	ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%	End If%>

	<%'従業員区分%>
    <tr>
		<td class="cell_header" nowrap>従業員区分</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoJugyoinKbn" value="0" id="rdoJugyoinKbn_0">
				<label for="rdoJugyoinKbn_0">社員</label>
			<input type="radio" name="rdoJugyoinKbn" value="1" id="rdoJugyoinKbn_1">
				<label for="rdoJugyoinKbn_1">ＰＡ</label>
			<input type="radio" name="rdoJugyoinKbn" value="2" id="rdoJugyoinKbn_2" checked>
				<label for="rdoJugyoinKbn_2">全員</label>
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
	<%'店舗検索レイヤー用hidden項目 %>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
<%	End If%>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">

	<%'検索条件保持hidden項目%>
	<input type="hidden" id="idhidSelKensu">
	<input type="hidden" id="idhidSelKigyo">
	<input type="hidden" id="idhidSelTenpo">
	<input type="hidden" id="idhidrdoJugyoinKbn">
	<input type="hidden" id="idhidSelPage" value="1">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>
