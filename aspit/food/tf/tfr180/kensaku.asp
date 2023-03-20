<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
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
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'*  　　　　　　: Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'************************************************************************

	afMain_Kensaku = False


	apstrKigyo = "0"

	'基点日取得
	If Not afGetKitenbi() Then Exit Function

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_TENPO_NONE
		Exit Function
	End If

	If CStr(Session("wk_ComType")) = CON_TENPO Then'店舗の場合のみ
		'店舗の存在チェック
		If Not afGetTenpo() Then Exit Function
	End If

	'小口現金科目リストの存在チェック
	If Not cfIsExsistKoguchiGenkinKamokuList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, False) Then
		apintErrCd = P_CON_ERR_M_KAMOKU_NONE
		Exit Function
	End If
	
	If Not(afGetKamokuList(apstrKigyo, apKamokuListTbl, apKamokuListCnt)) Then
		apintErrCd = P_CON_ERR_M_KAMOKU_NONE
		Exit Function
	End If
	
	afMain_Kensaku = True

End Function
%>

<%
Function afGetKitenbi()
'************************************************************************
'*  関数名　　　: Function afGetKitenbi()
'*  機能概要　　: 初期表示用の月度開始日(閉店店舗用の基点日としても使用)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanbi	'決算日
Dim xGatsudoFlg	'月度フラグ
Dim xGatsudo
Dim xGatsudoStart
Dim xGatsudoEnd


	afGetKitenbi = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 締日, 月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_小口現金基本 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKitenbi(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KIHON_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ
	apstrSystemDate = Left(cfSetDatetime(), 10)

	'月度を検索
	Call csGetGetudo(apstrSystemDate, xKessanbi, xGatsudoFlg, xGatsudo)
	'月度開始日検索
	Call csGetGetudoDate(xGatsudo, xKessanbi, xGatsudoFlg, xGatsudoStart, xGatsudoEnd)

	'基点日設定
	apstrKitenbi = xGatsudoStart


	afGetKitenbi = True

End function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　　: Function afGetTenpo()
'*  機能概要　　: 店舗有無判定処理(店舗ログイン時に自店舗有無の判断を行う)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()


	afGetTenpo = False

	'店舗CDを取得
	xSql = ""
	xSql = xSql & " SELECT 店舗CD "
	xSql = xSql & "   FROM M_店舗 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_TENPO_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpo = True

End function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xKigyoTitle
Dim xKigyoCode

Dim xFieldColCount

	If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
		xFieldColCount = 3
	ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ
		xFieldColCount = 1
	End If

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
<%
	If xFieldColCount = 3 Then
%>
<colgroup>
	<col width="80px">
	<col width="280px">
	<col width="80px">
	<col width="*">
</colgroup>
<%
	Else
%>
<colgroup>
	<col width="80px">
	<col width="*">
</colgroup>
<%
	End If
%>
<%
	'対象期間
%>
    <tr>
		<td class="cell_header" nowrap rowspan="3">対象期間</td>
		<td class="cell_field"  colspan="<%=xFieldColCount%>">
			<input type="radio" name="rdoTargetDateKubun" id="idrdoTargetDateKubun_0" onclick="afInnerHtml_Date();" value="0">
				<label for="idrdoTargetDateKubun_0">単日指定</label>
			<input type="radio" name="rdoTargetDateKubun" id="idrdoTargetDateKubun_1" onclick="afInnerHtml_Date();" value="1" checked>
				<label for="idrdoTargetDateKubun_1">範囲指定</label>
		</td>
	</tr>
    <tr>
		<td class="cell_field" colspan="3" id="spnDate_From"></td>
	</tr>
    <tr>
		<td class="cell_field nodisp" colspan="3" id="spnDate_To"></td>
	</tr>
<!--
    <tr>
		<td class="cell_field" colspan="3" id="spnDate"></td>
	</tr>
-->

<%
	'PCの場合
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'企業名
		If CStr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= xKigyoCode %>">
<%
	'店舗名
		If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_multiselect" >
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="5"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
<%		ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%		End If%>
		<td class="cell_header">
			科目名
		</td>
		<td class="cell_field">
			<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="5" multiple onchange="asChangeKamoku()">
				<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
			</select>
		</td>
	</tr>
<%		Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class='cell_header' nowrap><%=xKigyoTitle%></td>
		<td class='cell_field' colspan="1">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=apstrKigyo%>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
		<td class="cell_header" rowspan="2">
			科目名
		</td>
		<td class="cell_field" rowspan="2">
			<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="6" multiple onchange="asChangeKamoku()">
				<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_multiselect" >
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="5"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
<%		End If
%>
<%	'タブレット端末の場合
	Else
	'対象期間
%>
<%
		'企業名
		If CStr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= xKigyoCode %>">
<%		Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class='cell_header' nowrap><%=xKigyoTitle%></td>
		<td class='cell_field' colspan="3">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=apstrKigyo%>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
	</tr>
<%		End If

	'店舗名
		If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="5"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
<%		ElseIf Cstr(xKigyoTitle) = "" Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
<%		End If%>
	<tr>
		<td class="cell_header">
			科目名
		</td>
		<td class="cell_field" colspan="3">
			<select id="idKoguchiGenkinKamokuSelector" name="selKamoku" class="sel_100per" size="5" multiple onchange="asChangeKamoku()">
				<% Call csMakeTblList3(apKamokuListTbl, apKamokuListCnt, 0, 1, apstrKamoku, "0", "選択無し") %>
			</select>
		</td>
	</tr>

<%	End If%>
<%	If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
	<%'出力順%>
	<tr>
		<td class="cell_header">出力順</td>
        <td class="cell_field" colspan="3">
        	<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_1" value="<%=P_CON_SEARCH_ORDER_TENPO%>" checked>
        	<label for="rdoOutputOrder_1">店舗</label>
        	<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_2" value="<%=P_CON_SEARCH_ORDER_CHIKU%>">
        	<label for="rdoOutputOrder_2">地区</label>
        	<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_3" value="<%=P_CON_SEARCH_ORDER_GYOTA%>">
        	<label for="rdoOutputOrder_3">業態</label>
 <%
		If Cstr(Session("PROCID")) = P_CON_SEE Or Cstr(Session("PROCID")) = P_CON_SOR Or Cstr(Session("PROCID")) = P_CON_SVR Then
 %>
        	<input type="radio" name="rdoOutputOrder" id="rdoOutputOrder_4" value="<%=P_CON_SEARCH_ORDER_KIGYO%>">
        	<label for="rdoOutputOrder_4">企業</label>
 <%
		End If
 %>
        	&nbsp;&nbsp;&nbsp;&nbsp;<input type="checkbox" name="chkTotalOnly" id="chkTotalOnly">
        	<label for="chkTotalOnly">店舗明細無し</label>
        </td>
	</tr>
<%	End If%>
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
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" value="50">
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">

	<%'検索条件保持hidden項目%>
	<input type="hidden" id="idhidDateFrom">
	<input type="hidden" id="idhidDateTo">

	<%'科目セレクト用hidden項目 %>
	<input type="hidden" id="idhidKamokuNm">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>

<%
Function afGetKamokuList(ByVal vstrKigyoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKamokuList
'*	機能概要		: 科目リストデータの取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.12.3 by 福岡
'************************************************************************
Dim xSql
	afGetKamokuList = False
	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [科目CD]"
	xSql = xSql & ",CAST([科目CD] AS VARCHAR) + ':' + [科目名称]"
	xSql = xSql & " FROM [M_小口現金科目]"
	'WHERE句
	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & " SELECT * FROM ("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & " WHERE TMP_店舗.企業CD = [M_小口現金科目].[企業CD]"
	If vstrKigyoCd <> "0" Then
		xSql = xSql & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	xSql = xSql & ")"
	xSql = xSql & " AND [小口区分] = 1"
	xSql = xSql & " GROUP BY [科目CD],[科目名称]"
	xSql = xSql & " ORDER BY [科目CD],[科目名称]"
	
	Select Case cfMkArraySearchData(xSql, rListCnt, rListTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetKamokuList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetKamokuList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKamokuList = True
	
End Function
%>