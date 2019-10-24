<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim apintKingakuFlg	    '金額表示区分フラグ【0:非表示 1:表示】
	Dim apintTekiyoFlg	    '摘要フラグ【0:非表示 1:表示】
	Dim apintBikoFlg	    '備考フラグ【0:非表示 1:表示】
    Dim apintShinkiBtnFlg   '新規登録ボタン表示フラグ【0:非表示 1:表示】
    Dim apintSoftoMerit_UseFlg  'ソフメリ対象企業が存在するかどうか(0:存在しない 1:存在)

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
    Call csCollectOperationLog("初期表示")
	'--------------------------------------------------
	'【tsf040】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'【tsf040】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '当年当月度を取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
	    Exit Sub
    End If
    
    '基点日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	Set xParameterList = New ParameterList

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If

	'--------------------------------------------------
    '店舗単価を使用する店舗の存在チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT FC区分"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND FC区分 = 1 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	'ザーログイン時のみ追加
	If apintFcMode = G_CON_FC_MODE_SER Then
	    xSql = xSql & " UNION"
	    xSql = xSql & " SELECT FC区分"
	    xSql = xSql & " FROM M_店舗"
	    xSql = xSql & " WHERE FCｻﾞｰ企業CD = ? "
	    xSql = xSql & "   AND FC区分 = 1 "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	End If

	'SQL実行

    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '金額表示区分表示
		apintKingakuFlg = 1
    Case SQL_DATA_NONE
	    '金額表示区分非表示
		apintKingakuFlg = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select

    xParameterList.Clear()
    
	'--------------------------------------------------
    '摘要区分使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT 摘要区分"
	xSql = xSql & " FROM M_摘要管理"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND 摘要区分 > 0 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	'ザーログイン時のみ追加
	If apintFcMode = G_CON_FC_MODE_SER Then
	    xSql = xSql & " UNION"
	    xSql = xSql & " SELECT 摘要区分"
	    xSql = xSql & " FROM M_摘要管理"
	    xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	    xSql = xSql & "      ON M_摘要管理.企業CD = M_店舗仕入先選択.企業CD"
	    xSql = xSql & "     AND M_摘要管理.仕入先CD = M_店舗仕入先選択.仕入先CD"
	    xSql = xSql & " INNER JOIN M_店舗"
	    xSql = xSql & "      ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	    xSql = xSql & "     AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	    xSql = xSql & " WHERE FCｻﾞｰ企業CD = ? "
	    xSql = xSql & "   AND 摘要区分 > 0 "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	End If

	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '適用表示
		apintTekiyoFlg = 1
    Case SQL_DATA_NONE
	    '適用非表示
		apintTekiyoFlg = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select

    xParameterList.Clear()
    
	'--------------------------------------------------
    '備考区分使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT 備考区分"
	xSql = xSql & " FROM M_摘要管理"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND 備考区分 > 0 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	'ザーログイン時のみ追加
	If apintFcMode = G_CON_FC_MODE_SER Then
	    xSql = xSql & " UNION"
	    xSql = xSql & " SELECT 備考区分"
	    xSql = xSql & " FROM M_摘要管理"
	    xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	    xSql = xSql & "      ON M_摘要管理.企業CD = M_店舗仕入先選択.企業CD"
	    xSql = xSql & "     AND M_摘要管理.仕入先CD = M_店舗仕入先選択.仕入先CD"
	    xSql = xSql & " INNER JOIN M_店舗"
	    xSql = xSql & "      ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	    xSql = xSql & "     AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	    xSql = xSql & " WHERE FCｻﾞｰ企業CD = ? "
	    xSql = xSql & "   AND 備考区分 > 0 "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	End If

	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '備考表示
		apintBikoFlg = 1
    Case SQL_DATA_NONE
	    '備考非表示
		apintBikoFlg = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select
    
    xParameterList.Clear()

	'--------------------------------------------------
    '新規登録ボタン表示制御
	'--------------------------------------------------
    xSql = ""
    xSql = xSql & " SELECT TOP 1 M_企業仕入先.企業CD"
    xSql = xSql & " FROM M_企業仕入先"
    xSql = xSql & " INNER JOIN M_店舗仕入先選択"
    xSql = xSql & " ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
    xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
    If apstrWkComType = CON_TENPO Then
        xSql = xSql & " INNER JOIN M_店舗"
        xSql = xSql & " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
        xSql = xSql & " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"

        xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ?"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '店舗CD:Numeric(4, 0)
        xSql = xSql & " AND M_企業仕入先.新規伝票登録制御区分 = 0"
		xSql = xSql & " AND M_店舗仕入先選択.自動検品区分 <> 1"
    Else
        xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        xSql = xSql & " AND (M_企業仕入先.新規伝票登録制御区分 = 0"
        xSql = xSql & " OR M_企業仕入先.新規伝票登録制御区分 = 1)"
		xSql = xSql & " AND M_店舗仕入先選択.自動検品区分 <> 1"
        If apintFcMode = G_CON_FC_MODE_SER Then
            xSql = xSql & " UNION"
            xSql = xSql & " SELECT TOP 1 M_企業仕入先.企業CD"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " INNER JOIN M_店舗仕入先選択"
            xSql = xSql & " ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
            xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
            xSql = xSql & " INNER JOIN M_店舗"
            xSql = xSql & " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
            xSql = xSql & " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
            xSql = xSql & " WHERE M_店舗.FCｻﾞｰ企業CD = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
            xSql = xSql & " AND (M_企業仕入先.新規伝票登録制御区分 = 0"
            xSql = xSql & " OR M_企業仕入先.新規伝票登録制御区分 = 1)"
		    xSql = xSql & " AND M_店舗仕入先選択.自動検品区分 <> 1"
        End If
    End If
	
	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"asInitialize_Meisai(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '新規登録ボタン表示
		apintShinkiBtnFlg = 1
    Case SQL_DATA_NONE
	    '新規登録ボタン非表示
		apintShinkiBtnFlg = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select        

    xParameterList.Clear()
	'--------------------------------------------------
    '発注書兼納品書№の表示チェック
	'--------------------------------------------------
	xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ "
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "    ON M_発注ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
    If apintFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & " WHERE M_店舗.FCｻﾞｰ企業CD = ? "
    Else
        xSql = xSql & " WHERE M_店舗.企業CD = ? "
    End If
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "   AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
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

Function afCompareToSelected_Haiso(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function afCompareToSelected_Haiso
'*  機能概要    : 二つの値を比較して"selected"または""を返却する
'*              : セレクトボックスの<option>用です
'*  引数        : vValue1:値1
'*              : vValue2:値2
'*  戻り値      : "selected"または""
'*  備考        :
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
    Dim xWkSelVal
    
    xWkSelVal = cfIIF(IsNull(vValue1), "", vValue1)
    
	afCompareToSelected_Haiso = cfIIf(CStr(xWkSelVal) = CStr(vValue2), "selected", "")
End Function

Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_TSF040(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_TSF040
'*  機能概要    : 仕入先検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'*              : Rev 16.5.19  コードチェックツールでの指摘反映 by 藤本
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idShiiresakiSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:94%; height:auto; margin-left:3%; margin-right:3%;"">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">仕入先選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%; text-align:left;">
		<form id="frmShiiresakiSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">仕入先検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idShiiresakiSearch<% = xSecond %>_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr id="idShiiresakiSearchArea<% = xSecond %>_trDataType" class="nodisp">
				<td class="common_search_cell_header">
					表示対象
				</td>
				<td class="common_search_cell_field">
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 checked />仕入先
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 />配送店舗
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 />全て
					</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeTo" maxlength="8" class="txtNum8">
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
    					<td><input type="text" id="idShiiresakiSearch<% = xSecond %>_txtName" maxlength="30" style="width:100%;"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnClear" alt="クリア" onclick="document.frmShiiresakiSearch<% = xSecond %>.reset();"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnSearch" alt="検索" onclick="if (cfValidateShiiresakiSearch<% = xSecond %>()) {cfExecuteShiiresakiSearch<% = xSecond %>(0, 0);}"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub

%>
