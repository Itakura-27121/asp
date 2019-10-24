<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

	'■変数宣言
	'セレクトボックス要素用配列
	Dim apintTekiyoFlg	    '摘要フラグ【0:非表示 1:表示】
	Dim apintBikoFlg	    '備考フラグ【0:非表示 1:表示】
	Dim apPatternCd			'ﾊﾟﾀｰﾝCD
    Dim apblnSoftMeritFlg   'ソフメリ使用フラグ【False:非表示 True:表示】
    Dim apintJidouKensakuFlg '自動検索フラグ【0:自動検索しない 1:自動検索する】
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xTempCnt
	Dim xTempTbl()
    
    Call csCollectOperationLog("初期表示")
    
	'--------------------------------------------------
	'【tsf030】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'【tsf030】セレクトボックス・検索レイヤー用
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

	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 6
		Exit Sub
	End If

	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 7
		Exit Sub
	End If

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
    '摘要・備考区分使用可否チェック
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT RIGHT('00' + CONVERT(VARCHAR, CONVERT(NUMERIC, CONVERT(VARCHAR, ISNULL(備考区分, 0)) + '0') + ISNULL(摘要区分, 0)), 2) AS 抽出DATA "
	xSql = xSql & " FROM M_摘要管理 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND (摘要区分 > 0 or 備考区分 > 0) "
	xSql = xSql & " ORDER BY 抽出DATA DESC "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If CLng(Right(xTempTbl(0, 0), 1)) <> "0" Then
            ' 摘要表示を設定 
            apintTekiyoFlg=1
        End If
        If CLng(Left(xTempTbl(0, 0), 1)) <> "0" Then
            ' 備考表示を設定
            apintBikoFlg = 1
        End If
    Case SQL_DATA_NONE
        apintTekiyoFlg = 0
        apintBikoFlg = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
	Set xParameterList = Nothing

	'--------------------------------------------------
    'データ出力ボタン表示制御チェック
	'--------------------------------------------------
	If apstrWkComType = CON_TENPO Then
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & " SELECT M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xSql = xSql & " FROM M_仕入実績DLﾊﾟﾀｰﾝ "
		xSql = xSql & " LEFT JOIN M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定 "
		xSql = xSql & " ON M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定.ﾊﾟﾀｰﾝCD "
		xSql = xSql & " WHERE M_仕入実績DLﾊﾟﾀｰﾝ.企業CD = ?"
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ.機能区分 = 0"
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ.DL対象 = 0"
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定.未検品一覧表示ﾌﾗｸﾞ = 1"
		
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            apintDataButtonFlg = 1
            apPatternCd = xTempTbl(0,0)
        Case SQL_DATA_NONE
            apintDataButtonFlg = 0
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintDefault_ErrCd = 99
            End If
        End Select
		Set xParameterList = Nothing
	Else
		apintDataButtonFlg = 0
	End If

	'--------------------------------------------------
    'ソフメリ使用/自動検索フラグ取得
	'--------------------------------------------------
    If Not afGetSoftMerit_JidouKensakuFlg Then
        Exit Sub
    End If	

End Sub

Function afGetSoftMerit_JidouKensakuFlg()
'************************************************************************
'*  関数名      : Function afGetSoftMerit_JidoukensakuFlg
'*  機能概要    : ソフメリ使用フラグ/自動検索フラグ取得
'*  引数        : なし
'*  戻り値      : True:ソフメリ使用、False:ソフメリ使用無し
'*              : P_CON_JIDOU_KENSAKU_FLG_ON:自動検索行う P_CON_JIDOU_KENSAKU_FLG_OFF:自動検索行わない
'*  備考        :
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xTempCnt
	Dim xTempTbl()

    afGetSoftMerit_JidouKensakuFlg = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT [ｿﾌﾒﾘ使用ﾌﾗｸﾞ] "
    xSql = xSql & " , [未検品一覧機能制御_本部ユーザ自動検索フラグ]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSoftMerit_JidouKensakuFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnSoftMeritFlg = (xTempTbl(0,0) = "1")

        If xTempTbl(1,0) = "1" Then
            '自動検索フラグが「行う」
            apintJidouKensakuFlg = P_CON_JIDOU_KENSAKU_FLG_ON
        Else
            '自動検索フラグが「行わない」
            apintJidouKensakuFlg = P_CON_JIDOU_KENSAKU_FLG_OFF
        End If        
    Case SQL_DATA_NONE
            apblnSoftMeritFlg = False
            apintJidouKensakuFlg = P_CON_JIDOU_KENSAKU_FLG_ON
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing

    afGetSoftMerit_JidouKensakuFlg = True
        
End Function

Function afSelected_YobiGet(vStrDate)
'************************************************************************
'*  関数名      : Function afSelected_YobiGet
'*  機能概要    : 選択された曜日の数値を取得
'*  引数        : vValue(YYYY/MM/DD)
'*  戻り値      : 日～月
'*  備考        :
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    Dim xWkSelVal
    
    xWkSelVal = cfIIF(IsNull(vValue1), "", vValue1)
    
	afCompareToSelected_Haiso = cfIIf(CStr(xWkSelVal) = CStr(vValue2), "selected", "")
End Function

Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_tsf030(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_tsf030
'*  機能概要    : 仕入先検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">仕入先検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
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
