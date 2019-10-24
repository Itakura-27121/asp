<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
    Dim apintSubHF_UseFlg       '検索条件ﾋﾟｯｷﾝｸﾞ日検索使用可否(0:使用不可 1:使用可)
    Dim apintHaisoPatternDisp   '検索条件の配送パターン表示ﾌﾗｸﾞ(0:非表示 1:表示)
    Dim apintSoftoMerit_UseFlg  'ソフメリ対象企業が存在するかどうか(0:存在しない 1:存在)

	Dim apintTekiyoFlg	        '摘要フラグ【0:非表示 1:表示】
	Dim apintBikoFlg	        '備考フラグ【0:非表示 1:表示】
	Dim apintHacchuKbnFlg       '発注区分対象フラグ【0:非表示 1:表示】

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------

	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, Left(apstrSysDate, 10), apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 1
	    Exit Sub
    End If

    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, Left(apstrSysDate, 10), apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 2
	    Exit Sub
    End If

    '科目リストの存在チェック
    If Not cfIsExistKamokuList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, Left(apstrSysDate, 10), 0, apstrCostKbn, 0, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 3
	    Exit Sub
    End If

    Set xParameterList = New ParameterList

	'--------------------------------------------------
    '摘要区分使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT TOP 1 摘要区分 "
	xSql = xSql & " FROM M_摘要管理 "
	xSql = xSql & " WHERE M_摘要管理.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	xSql = xSql & "   AND EXISTS ("
	xSql = xSql & "     SELECT 'X' "
	xSql = xSql & "     FROM M_店舗仕入先選択 "
	xSql = xSql & "     LEFT JOIN M_仕入先営業所設定 "
	xSql = xSql & "         ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "        AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD "
	xSql = xSql & "     WHERE M_店舗仕入先選択.企業CD = M_摘要管理.企業CD "
	xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
    If aplngEigyoshoCd = 0 Then
    	xSql = xSql & "       AND M_仕入先営業所設定.営業所CD IS NULL "
    Else
    	xSql = xSql & "       AND M_仕入先営業所設定.営業所CD = ? "
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    End If
	xSql = xSql & "     )"
	xSql = xSql & "   AND M_摘要管理.摘要区分 <> 0 "

	'SQL実行
    Select Case cfIsExistData_Param(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
	    Exit Sub    
	Case SQL_DATA_NONE
	    '適用非表示
		apintTekiyoFlg = 0
	Case Else
		'SQL_SUCCESS
	    '適用表示
		apintTekiyoFlg = 1
	End Select

    xParameterList.Clear()

	'--------------------------------------------------
    '備考区分使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT TOP 1 備考区分 "
	xSql = xSql & " FROM M_摘要管理 "
	xSql = xSql & " WHERE M_摘要管理.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	xSql = xSql & "   AND EXISTS ("
	xSql = xSql & "     SELECT 'X' "
	xSql = xSql & "     FROM M_店舗仕入先選択 "
	xSql = xSql & "     LEFT JOIN M_仕入先営業所設定 "
	xSql = xSql & "         ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "        AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD "
	xSql = xSql & "     WHERE M_店舗仕入先選択.企業CD = M_摘要管理.企業CD "
	xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
    If aplngEigyoshoCd = 0 Then
    	xSql = xSql & "       AND M_仕入先営業所設定.営業所CD IS NULL "
    Else
    	xSql = xSql & "       AND M_仕入先営業所設定.営業所CD = ? "
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    End If
	xSql = xSql & "     )"
	xSql = xSql & "   AND M_摘要管理.備考区分 <> 0 "

	'SQL実行
    Select Case cfIsExistData_Param(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
	    Exit Sub    
	Case SQL_DATA_NONE
	    '適用非表示
		apintBikoFlg = 0
	Case Else
		'SQL_SUCCESS
	    '適用表示
		apintBikoFlg = 1
	End Select

    xParameterList.Clear()
    
	'--------------------------------------------------
    '発注区分対象使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT TOP 1 * "
	xSql = xSql & " FROM M_取引設定 "
    xSql = xSql & " INNER JOIN M_配送基本2014_追加 "
    xSql = xSql & "     ON M_取引設定.企業CD = M_配送基本2014_追加.企業CD "
    xSql = xSql & "    AND M_取引設定.仕入先CD = M_配送基本2014_追加.仕入先CD "
	xSql = xSql & " WHERE M_取引設定.仕入先CD = ? "
	xSql = xSql & "   AND M_取引設定.追加配送区分 = 1 "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)

	'SQL実行
    Select Case cfIsExistData_Param(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
	    Exit Sub    
	Case SQL_DATA_NONE
	    '発注区分対象 非表示
		apintHacchuKbnFlg = 0
	Case Else
		'SQL_SUCCESS
	    '発注区分対象 表示
		apintHacchuKbnFlg = 1
	End Select

    xParameterList.Clear()

	'--------------------------------------------------
    '納品日の置換データを取得する
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分 = 2"
	xSql = xSql & "   AND 企業CD = ?"
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ = '納品日'"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)

	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrLblNouhinbiDate, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apstrLblNouhinbiDate = "納品日"
	Case Else
		'SQL_SUCCESS
	End Select
	
    xParameterList.Clear()

	'--------------------------------------------------
    '検索条件にﾋﾟｯｷﾝｸﾞ日が使用可能かチェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOP 1 * "
	xSql = xSql & "  FROM M_配送基本2014 "
	xSql = xSql & " WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	xSql = xSql & "   AND ("
	xSql = xSql & "        ﾋﾟｯｷﾝｸﾞ日1 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日2 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日3 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日4 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日5 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日6 <> -1 "
	xSql = xSql & "     OR ﾋﾟｯｷﾝｸﾞ日7 <> -1 "
	xSql = xSql & "     ) "

	'SQL実行
    Select Case cfIsExistData_Param(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
	    Exit Sub    
	Case SQL_DATA_NONE
	    'ﾋﾟｯｷﾝｸﾞ日非表示
		apintSubHF_UseFlg = 0
	Case Else
		'SQL_SUCCESS
	    'ﾋﾟｯｷﾝｸﾞ日表示
		apintSubHF_UseFlg = 1
	End Select

    xParameterList.Clear()
	'--------------------------------------------------
    '発注書兼納品書№の表示チェック
	'--------------------------------------------------
	xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ "
    xSql = xSql & " WHERE "
    xSql = xSql & "   EXISTS ( "
    xSql = xSql & "     SELECT 'X' "
    xSql = xSql & "     FROM M_店舗仕入先選択 "
    xSql = xSql & "     LEFT JOIN M_仕入先営業所設定 "
    xSql = xSql & "       ON M_仕入先営業所設定.企業CD   = M_店舗仕入先選択.企業CD "
    xSql = xSql & "      AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD "
    xSql = xSql & "      AND M_仕入先営業所設定.店舗CD   = M_店舗仕入先選択.店舗CD "
    xSql = xSql & "     WHERE "
    xSql = xSql & "           M_店舗仕入先選択.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    If aplngEigyoshoCd <> 0 Then
        xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = ? "
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)
    Else
        xSql = xSql & "   AND M_仕入先営業所設定.営業所CD IS NULL "
    End If
    xSql = xSql & "   ) "
    xSql = xSql & "   AND ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

	'SQL実行
    Select Case cfIsExistData_Param(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
    	Set xParameterList = Nothing
	    Exit Sub    
	Case SQL_DATA_NONE
	    '発注書兼納品書№非表示（ソフメリ対象企業無し）
		apintSoftoMerit_UseFlg = 0
	Case Else
		'SQL_SUCCESS
	    '発注書兼納品書№表示（ソフメリ対象企業有り）
		apintSoftoMerit_UseFlg = 1
	End Select

	Set xParameterList = Nothing
	
End Sub

Function afSelected_YobiGet(vStrDate)
'************************************************************************
'*  関数名      : Function afSelected_YobiGet
'*  機能概要    : 選択された曜日の数値を取得
'*  引数        : vValue(YYYY/MM/DD)
'*  戻り値      : 日～月
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  CInt-->CLng対応 by 藤本
'************************************************************************
    Dim xWeekNum
    
    xWeekNum = WeekDay(vStrDate, 1)
    
    Select Case CLng(xWeekNum)
    Case 1
        afSelected_YobiGet = "日"
    Case 2
        afSelected_YobiGet = "月"
    Case 3
        afSelected_YobiGet = "火"
    Case 4
        afSelected_YobiGet = "水"
    Case 5
        afSelected_YobiGet = "木"
    Case 6
        afSelected_YobiGet = "金"
    Case 7
        afSelected_YobiGet = "土"
    End Select
    
End Function

Sub asCreateKigyoSearchLayerHtml_NoFrame_Shiiresaki_tjf050(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub asCreateKigyoSearchLayerHtml_NoFrame_Shiiresaki_tjf050
'*  機能概要    : 企業検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  colgroup廃止対応 by 藤本
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="width:94%; height:auto; margin-left:3%; margin-right:3%;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">企業検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%; text-align:left;">
		<form id="frmKigyoSearch<% = xSecond %>_Shiiresaki" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">企業検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idKigyoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
					    <td><input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtName" maxlength="30" style="width:100%;"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" onclick="document.frmKigyoSearch<% = xSecond %>.reset();"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" onclick="if (cfValidateKigyoSearch<% = xSecond %>_Shiiresaki()) {cfExecuteKigyoSearch<% = xSecond %>_Shiiresaki(0, 0);}"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub

Sub asCreateTenpoSearchLayerHtml_NoFrame_Shiiresaki_tjf050(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub asCreateTenpoSearchLayerHtml_NoFrame_Shiiresaki_tjf050
'*  機能概要    : 店舗検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  colgroup廃止対応 by 藤本
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idTenpoSearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="width:94%; height:auto; margin-left:3%; margin-right:3%;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">店舗検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%; text-align:left;">
		<form id="frmTenpoSearch<% = xSecond %>_Shiiresaki" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idTenpoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idTenpoSearch<% = xSecond %>_Shiiresaki_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
					    <td><input type="text" id="idTenpoSearch<% = xSecond %>_Shiiresaki_txtName" maxlength="30" style="width:100%;"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idTenpoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idTenpoSearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" onclick="document.frmTenpoSearch<% = xSecond %>.reset();"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idTenpoSearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" onclick="if (cfValidateTenpoSearch<% = xSecond %>_Shiiresaki()) {cfExecuteTenpoSearch<% = xSecond %>_Shiiresaki(0, 0);}"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub

%>
