<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'*               : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrKigyoKbn		'利用者区分
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrSysDate		'ｼｽﾃﾑ日付

'日付変数
Dim apstrDefDay         'システム日付
Dim apintShimeDay       '締日
Dim apintGatsudoFlag    '月度ﾌﾗｸﾞ
Dim apstrGetudo         '今日の年月度(YYYY/MM)
Dim apstrDefGatsudo     '初期表示年月度(YYYY/MM)
Dim apstrKitenDay       '基点日

'検索条件用変数
Dim apstrTaisyoYear          '対象月(年)
Dim apstrTaisyoMonth         '対象月(月)
Dim apintSelKigyo            '選択企業
Dim apstrSelTenpo            '選択店舗
Dim apintCheckMeisai         '明細出力
Dim apintCheckShuturyoku     '出力内容
%>


<%
Function afKensakuMain()
'************************************************************************
'*  関数名　　　: Function afKensakuMain()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xTemp

	afKensakuMain = False

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'システム日付をセット
	apstrDefDay       = Format(cfSetDatetime(), "yyyy/mm/dd")


	'DB接続
	If cfConnectDatabase = False Then
		apintErrCd = 99
		Exit Function
	End If

	'小口現金基本マスタの情報を取得
	If Not afGetKoguchiSetting() Then
		Call cfCloseDatabase
		Exit Function
	End If

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		Call cfCloseDatabase
		apintErrCd = 2
		Exit Function
	End If
	
    'セレクトボックス存在チェック用の基点日を取得
    Call csGetGetudoDate(apstrGetudo, apintShimeDay, apintGatsudoFlag, apstrKitenDay, xTemp)
		
	'企業リスト存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenDay, False) Then
		Call cfCloseDatabase
		apintErrCd = 2
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		Call cfCloseDatabase
		apintErrCd = 2
		Exit Function
	End If

	'初期表示の年月度を取得
	If Not afGetDefaultGatsudo() Then
		Call cfCloseDatabase
		apintErrCd = 99
		Exit Function
	End If

	'検索条件をセット
	Call asSetSearchItem()

	'DB接続解除
	Call cfCloseDatabase

	afKensakuMain = True

End Function
%>

<%
Function afGetKoguchiSetting()
'************************************************************************
'*  関数名　　	: Function afGetKoguchiSetting() 
'*  機能概要　	: 小口現金基本マスタの設定値を取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: Rev 12.12.10 新規作成  by 井上
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xintShimeD		'締日
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xstrGetsudo
	
	afGetKoguchiSetting = False
	
	'--------------------------------------------
	' 小口現金基本マスタ情報を取得
	'--------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 締日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_小口現金基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKoguchiSetting(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
		
	'取得情報をセット
	xintShimeD    = cint(cfNullToZero(xarrTempTbl(0,0)))              '締日
	xintGetudoFlg = cint(cfNullToZero(xarrTempTbl(1,0)))              '月度ﾌﾗｸﾞ
	
	'月度を取得
	Call csGetGetudo(cfSetDatetime(), xintShimeD ,xintGetudoFlg, xstrGetsudo)
		
	'共通変数に格納
	apintShimeDay    = xintShimeD
	apintGatsudoFlag = xintGetudoFlg
	apstrGetudo      = xstrGetsudo
	
	'正常終了
	afGetKoguchiSetting = True
	
End Function
%>

<%
Function afGetDefaultGatsudo()
'************************************************************************
'*  関数名　　　: Function afGetDefaultGatsudo()
'*  機能概要　　: 初期表示年月度取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrGetsudo
	Dim xMaxChimeDay

	afGetDefaultGatsudo = False

	'--------------------------------------------
	' 最終締日を取得
	'--------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MAX(締年月日)"
	xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	If apintFcMode = 0 and Trim(CStr(Session("wk_ComType"))) = "4" Then
		xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
	End If

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDefaultGatsudo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			xMaxChimeDay = apstrDefDay
		Case SQL_SUCCESS
			xMaxChimeDay = Trim(cstr(cfNullToDefault(xarrTempTbl(0,0),apstrDefDay)))
	End Select

	'月度を取得
	Call csGetGetudo(xMaxChimeDay, apintShimeDay ,apintGatsudoFlag, xstrGetsudo)

	'セレクトボックスの年度の範囲外の場合は当月度
	If CInt(left(xstrGetsudo,4)) < CInt(left(apstrDefDay,4)) - 2 Or CInt(left(xstrGetsudo,4)) > CInt(left(apstrDefDay,4)) + 2 Then
		xstrGetsudo = apstrGetudo
	End If

	apstrDefGatsudo = xstrGetsudo
	
	afGetDefaultGatsudo = True

End function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　　: Sub asSetSearchItem()
'*  機能概要　　: 検索条件設定
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************

	'--- 対象月(年)
	apstrTaisyoYear = ""
	'--- 対象月(月)
	apstrTaisyoMonth = ""
	'--- 選択企業
	apintSelKigyo = 0
	'--- 選択店舗
	apstrSelTenpo = "0"
	'--- 明細出力
	apintCheckMeisai = 1
	'--- 出力内容
	apintCheckShuturyoku = 2

End Sub
%>

<%
Sub asMakeKensakuHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeKensakuHtml()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx
Dim xKigyoTitle

	xKigyoTitle = ""
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
	End Select

%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<colgroup>
		<col width="80px;">
		<col width="400px;">
	</colgroup>
	<tr>
		<td class="cell_header">対象月</td>
	<%'対象月%>
		<td class="cell_field">
	<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then%>
			<input type="text" id="idTaisyoYear" name="TaisyoYear" class="txtNum4" maxlength="4" value="<%=CInt(Left(apstrDefGatsudo,4)) %>">&nbsp;年&nbsp;
	<%Else%>
			<select name="TaisyoYear" class="selNum4">
		<%For xIdx = CInt(left(apstrDefDay,4)) - 2 To CInt(left(apstrDefDay,4)) + 2%>
			<%If xIdx = CInt(Left(apstrDefGatsudo,4)) Then%>
				<option value="<%= xIdx %>" selected><%=xIdx%></option>
			<%Else%>	
				<option value="<%= xIdx %>"><%=xIdx%></option>
			<%End If%>			
		<%Next%>
			</select>&nbsp;年&nbsp;
	<%End If%>
			<select name="TaisyoMonth" class="selNum2">
		<%For xIdx = 1 To 12%>
			<%If xIdx = CInt(Right(apstrDefGatsudo,2)) Then%>
				<option value="<%= Right("00" & xIdx,2) %>" selected><%=xIdx%></option>
			<%Else%>									
				<option value="<%= Right("00" & xIdx,2) %>"><%=xIdx%></option>
			<%End If%>	 	
		<%Next%>
			</select>&nbsp;月度&nbsp;
		</td>
	</tr>
	<%If Cstr(xKigyoTitle) = "" Then'本部・店舗・SVR%>
	<%'企業名%>
			<input type="hidden" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
	<%Else'ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ%>
	<tr>
		<td class="cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field">
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apintSelKigyo %>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
		</td>
	</tr>
	<%End If%>
	<%If Cstr(Session("PROCID")) = P_CON_HONBU and Cstr(Session("wk_ComType")) = CON_TENPO Then'店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">	
	<%Else '店舗ﾛｸﾞｲﾝ以外%>
	<tr>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="7" style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
	<%End If%>
    <tr>
	<%'明細出力%>
		<td class="cell_header">明細出力</td>
		<td class="cell_field">
			<input type="radio" name="rdoMeisai" id="rdoMeisai_0" value="0" <% If apintCheckMeisai = 0 Then%> checked <% End If %> onclick="asjChangeMeisai(0)"><label for="rdoMeisai_0">無</label>
			<input type="radio" name="rdoMeisai" id="rdoMeisai_1" value="1" <% If apintCheckMeisai = 1 Then%> checked <% End If %> onclick="asjChangeMeisai(1)"><label for="rdoMeisai_1">有</label>
		</td>
	</tr>
	<%If Cstr(Session("PROCID")) = P_CON_HONBU and Cstr(Session("wk_ComType")) = CON_TENPO Then'店舗ﾛｸﾞｲﾝ%>
	<%'店舗ﾛｸﾞｲﾝ時は非表示　※値は「店舗明細で固定」%>
			<input type="hidden" name="rdoShuturyoku" value="0">
	<%Else%>
	<tr>
	<%'出力内容%>
		<td class="cell_header">出力内容</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0" <% If apintCheckShuturyoku = 0 Then%> checked <% End If %>><label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1" <% If apintCheckShuturyoku = 1 Then%> checked <% End If %>><label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" <% If apintCheckShuturyoku = 2 Then%> checked <% End If %>><label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
	</tr>
	<%End If%>
	<tr>
	<%'事業者情報%>
		<td class="cell_header">事業者情報</td>
		<td class="cell_field">
			<input type="radio" value="9" name="rdoJigyosha" id="rdoJigyosha_9" checked><label for="rdoJigyosha_9">全て</label>
			<input type="radio" value="0" name="rdoJigyosha" id="rdoJigyosha_0"><label for="rdoJigyosha_0">選択無し</label>
			<input type="radio" value="1" name="rdoJigyosha" id="rdoJigyosha_1"><label for="rdoJigyosha_1">登録番号あり</label>
			<input type="radio" value="2" name="rdoJigyosha" id="rdoJigyosha_2"><label for="rdoJigyosha_2">登録番号なし</label>
		</td>
	</tr>
</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" onclick="document.frmKensaku.reset();asjLoadCookieData(true);" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<!-- 店舗ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode" name="Select_Common_Mode" value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId" name="Select_Common_LogonUserId" value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun" name="Select_Common_TenpoKubun" value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay" value="<%= apstrKitenDay%>">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="idFrmKensaku">
	<input type="hidden" id="idSelect_Tenpo_HideIdName" name="Select_Tenpo_HideIdName" value="divKensakuMeisai">

	<!-- その他 -->
	<input type="hidden" id="idhidShimeDay"        name="hidShimeDay"        value="<%= apintShimeDay %>">
	<input type="hidden" id="idhidGatsudoFlag"     name="hidGatsudoFlag"     value="<%= apintGatsudoFlag %>">
	<input type="hidden" id="idhidselMeisaiTenpo"  name="hidselMeisaiTenpo"  value="">
	<input type="hidden" id="idhidPhase"           name="hidPhase"           value="">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

</form>

<%
End Sub
%>
