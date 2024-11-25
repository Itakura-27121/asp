<!-- update.asp -->
<%
'************************************************************************
'*  ファイル名　　: update.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Dim apstrKamokuListCnt		'科目リスト数
Dim apstrKamokuListData()	'科目リスト
Dim apstrDenpyoHeaderCnt	'対象伝票データ(ヘッダー部)数
Dim apstrDenpyoHeaderData()	'対象伝票データ(ヘッダー部)
Const P_CON_DEN_HEADER_KIGYO   = 0	'企業CD
Const P_CON_DEN_HEADER_TENPO   = 1	'店舗CD
Const P_CON_DEN_HEADER_DENPYO  = 2	'伝票番号
Const P_CON_DEN_HEADER_NAME    = 3	'購入先名
Const P_CON_DEN_HEADER_DATE    = 4	'購入日
Const P_CON_DEN_HEADER_MONEY   = 5	'購入金額
Const P_CON_DEN_HEADER_TEN_NM  = 6	'店舗名称
Const P_CON_DEN_HEADER_KAKUTEI = 7	'確定フラグ
Const P_CON_DEN_HEADER_JIGYOSHA = 8	'事業者情報
Const P_CON_DEN_HEADER_MAX     = 8
Dim apstrDenpyoInfoCnt		'対象伝票データ数
Dim apstrDenpyoInfoData()	'対象伝票データ
Const P_CON_DEN_INFO_KAMOKU = 0	'科目CD
Const P_CON_DEN_INFO_ITEM   = 1	'品目
Const P_CON_DEN_INFO_AMOUNT = 2	'数量
Const P_CON_DEN_INFO_MONEY  = 3	'金額
Const P_CON_DEN_INFO_TAX_RATE = 4	'消費税率
Const P_CON_DEN_INFO_MAX    = 4

'引継キー項目
Dim apstrhidKigyoCode	'引継企業CD
Dim apstrhidTenpoCode	'引継店舗CD
Dim apstrhidDenpyoNum	'引継伝票番号
Dim apstrhidKounyuDate	'引継購入日
Dim apblnhidBackFlag	'戻るボタン表示フラグ

Dim apstrLastShimeDate	'最終締日

%>

<%
Function afMain_Update()
'************************************************************************
'*  関数名　　　: Function afMain_Update()
'*  機能概要　　: 更新部メイン処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************

	afMain_Update = False

	'引継キー項目
	apstrhidKigyoCode  = CStr(Trim(Request("hidUpdKigyoCode")))		'引継企業CD
	apstrhidTenpoCode  = CStr(Trim(Request("hidUpdTenpoCode")))		'引継店舗CD
	apstrhidDenpyoNum  = CStr(Trim(Request("hidUpdDenpyoCode")))	'引継伝票番号
	apstrhidKounyuDate = CStr(Trim(Request("hidUpdKounyuDate")))	'引継購入日
	apblnhidBackFlag   = CBool(CStr(Trim(Request("hidBackFlag"))))


	'科目データの取得
	If Not afGetKamokuList() Then
		Exit Function
	End If

	apstrLastShimeDate = ""
	If apstrhidKigyoCode <> "" Then
		'引継項目が存在する場合
		'最終締日を取得
		If Not afGetLastShimeDate(apstrhidKigyoCode, apstrhidTenpoCode, apstrLastShimeDate) Then
			Exit Function
		End If
	End If

	'対象伝票データ取得
	If Not afGetDenpyoHeader() Then
		Exit Function
	End If
	If Not afGetDenpyoInfo() Then
		Exit Function
	End If


	afMain_Update = True

End Function
%>

<%
Function afGetKamokuList()
'************************************************************************
'*  関数名　　　: Function afGetKamokuList()
'*  機能概要　　: 科目リスト取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetKamokuList = False

	xSql = ""
	xSql = xSql & " SELECT 科目CD, 科目名称 "
	xSql = xSql & "   FROM M_小口現金科目 "
	xSql = xSql & "  WHERE 企業CD   = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 小口区分 = 1 "
	Select Case cfMkArraySearchData(xSql, apstrKamokuListCnt, apstrKamokuListData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKamokuList(update.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KAMOKU_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetKamokuList = True

End Function
%>

<%
Function afGetDenpyoHeader()
'************************************************************************
'*  関数名　　　: Function afGetDenpyoHeader()
'*  機能概要　　: 伝票データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql

	afGetDenpyoHeader = False

	If apstrhidKigyoCode <> "" Then
		'引継項目が存在する場合
		xSql = ""
		xSql = xSql & "SELECT F_小口現金出金F.企業CD "
		xSql = xSql & "     , F_小口現金出金F.店舗CD "
		xSql = xSql & "     , F_小口現金出金F.伝票番号 "
		xSql = xSql & "     , F_小口現金出金F.購入先名 "
		xSql = xSql & "     , F_小口現金出金F.年月日 AS 購入日 "
		xSql = xSql & "     , SUM(F_小口現金出金F.金額) AS 購入金額 "
		xSql = xSql & "     , M_店舗.店舗名称 "
		xSql = xSql & "     , F_小口現金出金F.確定ﾌﾗｸﾞ "
		xSql = xSql & "     , F_小口現金出金F.事業者情報区分 "
		xSql = xSql & "  FROM F_小口現金出金F "
		xSql = xSql & "  LEFT JOIN M_店舗 "
		xSql = xSql & "    ON F_小口現金出金F.企業CD = M_店舗.企業CD "
		xSql = xSql & "   AND F_小口現金出金F.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " WHERE F_小口現金出金F.企業CD   = " & apstrhidKigyoCode
		xSql = xSql & "   AND F_小口現金出金F.店舗CD   = " & apstrhidTenpoCode
		xSql = xSql & "   AND F_小口現金出金F.伝票番号 = " & apstrhidDenpyoNum
		xSql = xSql & "   AND F_小口現金出金F.年月日   = '" & apstrhidKounyuDate & "' "
		xSql = xSql & " GROUP BY F_小口現金出金F.企業CD "
		xSql = xSql & "        , F_小口現金出金F.店舗CD "
		xSql = xSql & "        , F_小口現金出金F.伝票番号 "
		xSql = xSql & "        , F_小口現金出金F.購入先名 "
		xSql = xSql & "        , F_小口現金出金F.年月日 "
		xSql = xSql & "        , M_店舗.店舗名称 "
		xSql = xSql & "        , F_小口現金出金F.確定ﾌﾗｸﾞ "
		xSql = xSql & "        , F_小口現金出金F.事業者情報区分 "
		Select Case cfMkArraySearchData(xSql, apstrDenpyoHeaderCnt, apstrDenpyoHeaderData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number,"afGetDenpyoHeader(update.asp):"& err.description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apintErrCd = P_CON_ERR_DENPYO_NONE
				Exit Function
			Case SQL_SUCCESS
		End Select
	Else
		'新規作成の場合
		apstrDenpyoHeaderCnt = 1
		ReDim apstrDenpyoHeaderData(P_CON_DEN_HEADER_MAX, 0)
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_KIGYO, 0)   = aplngLogonKigyoCd
		If CStr(Session("wk_ComType")) <> CON_TENPO Then
			apstrDenpyoHeaderData(P_CON_DEN_HEADER_TENPO, 0) = 0
		Else
			apstrDenpyoHeaderData(P_CON_DEN_HEADER_TENPO, 0) = aplngTenpoCd
		End If
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_DENPYO, 0)  = "&nbsp;"
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_NAME, 0)    = ""
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0)    = apstrSystemDate
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_MONEY, 0)   = "0"
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_TEN_NM, 0)  = CStr(Session("wk_BrcName"))
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_KAKUTEI, 0) = "0"
		apstrDenpyoHeaderData(P_CON_DEN_HEADER_JIGYOSHA, 0) = "1"
	End If


	afGetDenpyoHeader = True

End Function
%>

<%
Function afGetDenpyoInfo()
'************************************************************************
'*  関数名　　　: Function afGetDenpyoInfo()
'*  機能概要　　: 伝票データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql

	afGetDenpyoInfo = False

	If apstrhidKigyoCode <> "" Then
		'引継項目が存在する場合
		xSql = ""
		xSql = xSql & "SELECT 科目CD, 品目, 数量, 金額, 消費税率区分"
		xSql = xSql & "  FROM F_小口現金出金F "
		xSql = xSql & " WHERE 企業CD   = " & apstrhidKigyoCode
		xSql = xSql & "   AND 店舗CD   = " & apstrhidTenpoCode
		xSql = xSql & "   AND 伝票番号 = " & apstrhidDenpyoNum
		xSql = xSql & "   AND 年月日   = '" & apstrhidKounyuDate & "' "
		xSql = xSql & "   AND 科目CD   <> 0 "
		xSql = xSql & " ORDER BY 行番号 "
		Select Case cfMkArraySearchData(xSql, apstrDenpyoInfoCnt, apstrDenpyoInfoData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number,"afGetDenpyoInfo(update.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apstrDenpyoInfoCnt = 0
			Case SQL_SUCCESS
		End Select
	Else
		'新規作成の場合
		apstrDenpyoInfoCnt = 1
		ReDim apstrDenpyoInfoData(P_CON_DEN_INFO_MAX, 0)
		apstrDenpyoInfoData(P_CON_DEN_INFO_KAMOKU, 0) = 0
		apstrDenpyoInfoData(P_CON_DEN_INFO_ITEM, 0)   = ""
		apstrDenpyoInfoData(P_CON_DEN_INFO_AMOUNT, 0) = ""
		apstrDenpyoInfoData(P_CON_DEN_INFO_MONEY, 0)  = ""
		apstrDenpyoInfoData(P_CON_DEN_INFO_TAX_RATE, 0)  = 1
	End If

	afGetDenpyoInfo = True

End Function
%>

<%
Function afSetSentakuNashi(ByVal aplngNum, ByVal apStrJigyoshaOrTaxRate)
'************************************************************************
'*  関数名      : function afSetSentakuNashi()
'*  機能概要    : NULLの場合に選択無しに変換。
'*  引数        : ByVal aplngNum 比較文字列
'*  　　        : ByVal apStrJigyoshaOrTaxRate 事業者情報または消費税率
'*  戻り値      : 選択無しまたは登録値
'*  備考        :
'*  更新履歴    : Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
    If apStrJigyoshaOrTaxRate = "Jigyosha" Then
	    If isnull(aplngNum) or aplngNum="" then
		    afSetSentakuNashi = 1
	    Else
		    afSetSentakuNashi = aplngNum
	    End if
	Else 
	    If isnull(aplngNum) or aplngNum="" then
		    afSetSentakuNashi = 4
	    Else
		    afSetSentakuNashi = aplngNum
	    End if
	End if
End Function
%>

<%
Sub asMakeHtml_Update()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Update()
'*  機能概要　　: 更新画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx
Dim xYearFrom
Dim xYearTo
Dim xDefYear
Dim xDefMonth
Dim xDefDate
Dim xHeaderDisabled
Dim xDesabled
Dim xShimeZumiFlag

	'年の範囲
	xYearFrom = CLng(Left(apstrSystemDate,4)) - 2
	xYearTo   = CLng(Left(apstrSystemDate,4)) + 2
	'初期値
	xDefYear  = CLng(Left(apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0),4))
	xDefMonth = CLng(Mid(apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0), 6, 2))
	xDefDate  = CLng(Right(apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0), 2))

	xHeaderDisabled = ""
	If apstrhidKigyoCode <> "" Then
		'更新時は、購入先名・購入日は変更不可
		xHeaderDisabled = "disabled"
	End If

	xDesabled = ""
	If (apstrLastShimeDate <> "" And apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0) <= apstrLastShimeDate ) _
	   Or _
	   CStr(apstrDenpyoHeaderData(P_CON_DEN_HEADER_KAKUTEI, 0)) = "1" Then
		'締済み or 確定済み の場合は、変更不可
		xHeaderDisabled = "disabled"
		xDesabled       = "disabled"
	End If

	xShimeZumiFlag = 0
	If (apstrLastShimeDate <> "" And apstrDenpyoHeaderData(P_CON_DEN_HEADER_DATE, 0) <= apstrLastShimeDate )  Then
		'締済みの場合は、フラグ設定
		xShimeZumiFlag = 1
	End If
%>
<form action="default.asp" method="POST" name="frmUpdate" id="idFrmUpdate" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
<colgroup>
	<col width="80px">
	<col width="*">
	<col width="80px">
	<col width="260px">
</colgroup>

	<tr>
	<%'店舗名%>
		<%If CStr(Session("wk_ComType")) <> CON_TENPO And apstrhidKigyoCode = "" Then'店舗以外 AND 新規作成時%>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" onchange="asGetZandakaOnChangeTenpo();"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apstrDenpyoHeaderData(P_CON_DEN_HEADER_TENPO, 0), apstrLogonUserId, True)%>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
		</td>
		<%Else'店舗ﾛｸﾞｲﾝ OR 更新処理時%>
		<td class="cell_header" nowrap>店舗名</td>
		<td class="cell_field cell_left"><%=apstrDenpyoHeaderData(P_CON_DEN_HEADER_TEN_NM, 0)%>
			<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apstrDenpyoHeaderData(P_CON_DEN_HEADER_TENPO, 0), apstrLogonUserId, True)%>">
		</td>
		<%End If%>
	<%'伝票番号%>
		<td class="cell_header" nowrap>伝票番号</td>
		<td class="cell_field cell_right" nowrap><%=apstrDenpyoHeaderData(P_CON_DEN_HEADER_DENPYO, 0)%></td>
	</tr>

	<tr>
	<%'購入先名%>
		<td class="cell_header" nowrap>購入先名</td>
		<td class="cell_field" nowrap>
			<input type="text" name="txtUpdKounyuSaki" id="idtxtUpdKounyuSaki" class="imeActive txt_100per" maxlength="100"
			 value="<%= apstrDenpyoHeaderData(P_CON_DEN_HEADER_NAME, 0) %>" <%=xDesabled%>>
		</td>
	<%'購入日%>
		<td class="cell_header" nowrap>購入日</td>
		<td class="cell_field"  nowrap>
			<select name="UpdYear" id="idUpdYear" class="selNum4" onchange="afGetUpdYoubi();" <%=xHeaderDisabled%>>
		<%	For xIdx = xYearFrom To xYearTo
				If xIdx = xDefYear Then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%		Else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
		<%		End If
			Next%>
			</select>年
			<select name="UpdMonth" id="idUpdMonth" class="selNum2" onchange="afGetUpdYoubi();" <%=xHeaderDisabled%>>
		<%	For xIdx = 1 To 12
				If xIdx = xDefMonth Then%>
				<option value="<%=Right("0" & xIdx, 2)%>" selected><%=xIdx%></option>
		<%		Else%>
				<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
		<%		End If
			Next%>
			</select>月
			<select name="UpdDate" id="idUpdDate" class="selNum2" onchange="afGetUpdYoubi();" <%=xHeaderDisabled%>>
		<%	For xIdx = 1 To 31
				If xIdx = xDefDate Then%>
				<option value="<%=Right("0" & xIdx, 2)%>" selected><%=xIdx%></option>
		<%		Else%>
				<option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
		<%		End If
			Next%>
			</select>日
			<font id="idUpdYoubi"></font>&nbsp;&nbsp;
		<%	If xHeaderDisabled = "" Then%>
			<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"
			 onclick="csSetCalender('idUpdYear', 'idUpdMonth', 'idUpdDate', '購入日', '', afGetUpdYoubi, '<%=xYearFrom%>', '<%=xYearTo%>', 100, 250)">
		<%	Else%>
			<img src="<%=G_CON_IMG_CALENDER_DIS%>">
		<%	End If%>
		</td>
	</tr>

	<tr>
	<%'購入金額%>
		<td class="cell_header" nowrap>購入金額</td>
		<td class="cell_field cell_right"  nowrap>
			<label id="idUpdKounyuKingakuSum"><%= apstrDenpyoHeaderData(P_CON_DEN_HEADER_MONEY, 0) %></label>
		</td>
	<%'現在残高%>
		<td class="cell_header" nowrap>現在残高</td>
		<td class="cell_field cell_right"  nowrap>
			<label id="idUpdGenzaiZandaka"></label>
			<input type="hidden" id="idhidZandakaValue"><%'現在残高から購入金額を除いて計算した値(zandaka.aspにて計算)%>
		</td>
	</tr>

	<%'事業者情報%>
    <tr>
		<td class="cell_header" nowrap>事業者情報</td>
		<td class="cell_field" colspan="4">
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_1" value="1"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoHeaderData(P_CON_DEN_HEADER_JIGYOSHA, 0), "Jigyosha"), 1) %>>
			<label for="idrdoJigyosha_1">選択無し</label>
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_2" value="2"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoHeaderData(P_CON_DEN_HEADER_JIGYOSHA, 0), "Jigyosha"), 2) %>>
			<label for="idrdoJigyosha_2">登録あり</label>
			<input type="radio" name="rdoJigyosha" id="idrdoJigyosha_3" value="3"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoHeaderData(P_CON_DEN_HEADER_JIGYOSHA, 0), "Jigyosha"), 3) %>>
			<label for="idrdoJigyosha_3">登録なし</label>
		</td>
	</tr>

</table>

</td></tr>
<tr><td>

<br>
<table align="left" class="tbl_radius tbl_border" id="idTblMeisai" style="width:100%;">
<colgroup>
	<col width="170px">
	<col width="*">
	<col width="80px">
	<col width="105px">
	<col width="265px">
	<col width="40px">
</colgroup>
	<tr>
		<td class="cell_header cell_center">科目名</td>
		<td class="cell_header cell_center">品目</td>
		<td class="cell_header cell_center">数量</td>
		<td class="cell_header cell_center">購入金額（税込）</td>
		<td class="cell_header cell_center">消費税率</td>
		<td class="cell_header cell_center">削除</td>
	</tr>
<%	For xIdx = 0 To apstrDenpyoInfoCnt - 1%>
	<tr name="trMeisaiRow">
		<td class="cell_field cell_left">
			<select name="selKamoku" id="idselKamoku_<%=xIdx%>" class="sel_100per" <%=xDesabled%>>
			<%Call csMakeList(apstrKamokuListData, 0, 1, apstrDenpyoInfoData(P_CON_DEN_INFO_KAMOKU, xIdx), False, apstrKamokuListCnt)%>
			</select>
		</td>
		<td class="cell_field cell_left">
			<input type="text" name="txtUpdItemName" id="idtxtUpdItemName_<%=xIdx%>" class="imeActive txt_100per" maxlength="100" <%=xDesabled%>
			 value="<%=apstrDenpyoInfoData(P_CON_DEN_INFO_ITEM, xIdx)%>">
		</td>
		<td class="cell_field cell_left">
			<input type="text" name="txtUpdAmount"   id="idtxtUpdAmount_<%=xIdx%>"   class="txt_100per imeDisabled txt_right" maxlength="7" <%=xDesabled%>
			 value="<%=apstrDenpyoInfoData(P_CON_DEN_INFO_AMOUNT, xIdx)%>" onblur="afCheckInputAmountSingle(this);">
		</td>
		<td class="cell_field cell_left">
			<input type="text" name="txtUpdMoney"    id="idtxtUpdMoney_<%=xIdx%>"    class="txt_100per imeDisabled txt_right" maxlength="10" <%=xDesabled%>
			 value="<%=apstrDenpyoInfoData(P_CON_DEN_INFO_MONEY, xIdx)%>" onblur="if (afCheckInputKingakuSingle(this)==true){asCalculationKingakuSum();};">
		</td>
		<td class="cell_field cell_left">
		    <input type="radio" name="rdoUpdTaxRate_<%=xIdx%>" id="idrdoUpdTaxRate_<%=xIdx%>_1" value="1" 
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoInfoData(P_CON_DEN_INFO_TAX_RATE,xIdx), "TaxRate"), 1) %>>
			<label for="idrdoUpdTaxRate_<%=xIdx%>_1">標準</label>
			<input type="radio" name="rdoUpdTaxRate_<%=xIdx%>" id="idrdoUpdTaxRate_<%=xIdx%>_2" value="2"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoInfoData(P_CON_DEN_INFO_TAX_RATE,xIdx), "TaxRate"), 2) %>>
			<label for="idrdoUpdTaxRate_<%=xIdx%>_2">軽減</label>
			<input type="radio" name="rdoUpdTaxRate_<%=xIdx%>" id="idrdoUpdTaxRate_<%=xIdx%>_3" value="3"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoInfoData(P_CON_DEN_INFO_TAX_RATE,xIdx), "TaxRate"), 3) %>>
			<label for="idrdoUpdTaxRate_<%=xIdx%>_3">その他</label>
			<input type="radio" name="rdoUpdTaxRate_<%=xIdx%>" id="idrdoUpdTaxRate_<%=xIdx%>_4" value="4"
			<% = cfCompareToChecked(afSetSentakuNashi(apstrDenpyoInfoData(P_CON_DEN_INFO_TAX_RATE,xIdx), "TaxRate"), 4) %>>
			<label for="idrdoUpdTaxRate_<%=xIdx%>_4">選択無し</label>
		</td>
		<td class="cell_field cell_center">
			<input type="checkbox" name="chkDelete" id="idchkDelete_<%=xIdx%>" value="1" <%=xDesabled%> onclick="asClickDeleteCheckBox('<%=xIdx%>');">
		</td>
	</tr>
<%	Next%>
</table>

</td></tr>
<tr><td style="padding-top:10px;">

<%If xDesabled = "" Then%>
<img src="<%= G_CON_IMG_BTN_SUB_ADD_MEISAI %>" id="imgAddRow" class="img_right img_button" alt="明細追加">
<%End If%>

</td></tr>
</table>

	<%'ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmUpdate">
	<%'店舗検索レイヤー用hidden項目 %>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
<%	End If%>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
	<%'科目セレクトの中身%>
	<input type="hidden" id="idKamokuOptionHtml" value="<%Call csMakeList(apstrKamokuListData, 0, 1, Null, False, apstrKamokuListCnt)%>">
	<%'締済データフラグ[0:未締/1:締済]%>
	<input type="hidden" id="idShimeZumiFlag" value="<%= xShimeZumiFlag %>">
</form>

<div id="divForZandaka"></div>
<%
End Sub
%>
