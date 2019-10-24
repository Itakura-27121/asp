<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrHaiso_Pattern()		'配送ﾊﾟﾀｰﾝリスト配列
	Dim apintHaiso_PatternCnt	    '配送ﾊﾟﾀｰﾝリスト配列件数

	Dim apintSearchHolidayListCnt	'検索結果表示件数
	Dim apstrSearchHolidayList()	'検索結果リスト配列
	
	Dim aparrHaisoBumonIdx()		'配送部門表示順配列
	Dim apintHaisoBumonIdxCnt	    '配送部門表示順配列件数
	Dim xLoginHaisoBumonIdx

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tmfb70】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'【tmfb70】セレクトボックス・検索レイヤー用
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


	'--------------------------------------------------
	'【tmfb70】ログイン店舗が本部or配送センターかのチェックを行う。
	'--------------------------------------------------
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1 *"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " WHERE [企業CD] = ? "
	xSql = xSql & "   AND [店舗CD] = ? "
	xSql = xSql & "   AND [店舗区分] IN (1, 2) "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 5
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'配送部門リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If

    '配送パターンセレクトボックス用データの取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      [配送部門CD] "
	xSql = xSql & "     ,[配送ﾊﾟﾀｰﾝCD] "
	xSql = xSql & "     ,[配送ﾊﾟﾀｰﾝ名称] "
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [配送部門CD],[配送ﾊﾟﾀｰﾝCD]"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaiso_PatternCnt, aparrHaiso_Pattern, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

    '配送部門ログイン時、ログイン店舗CDから表示順を取得(同一チェック用)
    If apstrWkComType = CON_TENPO Then
        '配送パターンセレクトボックス用データの取得
	    xSql = ""
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, "0", "0", xParameterList)
	    xSql = xSql & "   AND [表示店舗CD] = ? "
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintHaisoBumonIdxCnt, aparrHaisoBumonIdx, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case Else
		    'SQL_SUCCESS
		    xLoginHaisoBumonIdx = aparrHaisoBumonIdx(2, 0)
	    End Select
    End If

	Set xParameterList = Nothing
	
End Sub

Function afShimejikanCast(vstrShimejikan)
'************************************************************************
'*  関数名      : Function afShimejikanCast()
'*  機能概要    : 締時間が深夜帯の場合、28時間表記を付加する
'*  引数        : ByVal vstrShimejikan				: 締時間(IN)
'*  戻り値      : 成形した締時間
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************

    Dim xintVal
    
    afShimejikanCast = vstrShimejikan
    
    If Not IsNull(vstrShimejikan) and Trim(vstrShimejikan) <> "" Then
        Select Case Left(Trim(vstrShimejikan), 2)
        Case "00", "01", "02", "03"
            '00:00～03:30までは「00:00 (24:00)」形式で表示
            xintVal = CInt(Left(Trim(vstrShimejikan), 2)) + 24
            afShimejikanCast = xintVal & Right(Trim(vstrShimejikan), 3) & " (" & vstrShimejikan & ")"
        Case "04"
            If Trim(vstrShimejikan) = "04:00" Then
                '04:00は「04:00 (28:00)」で表示、04:30はそのまま
                xintVal = CInt(Left(Trim(vstrShimejikan), 2)) + 24
                afShimejikanCast = xintVal & Right(Trim(vstrShimejikan), 3) & " (" & vstrShimejikan & ")"
            End If
        End Select
    End If
    
End Function

Function afPastDayCast(vstrBase, vstrPast, vintFlg)
'************************************************************************
'*  関数名      : Function afPastDayCast()
'*  機能概要    : 発注日などの「～日前」を表示する
'*  引数        : ByVal vstrBase				: 基点となる曜日の値(IN)
'*  　　        : ByVal vstrPast				: 過去日数
'*  　　        : ByVal vintFlg				    : 曜日表示有無
'*                                                0→曜日あり、1→曜日なし
'*  戻り値      : 成形した日にち情報
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************

    Dim xWkDate
    Dim xWkYobi
    Dim xWkVal

    afPastDayCast = "Err"
    
    If Trim(vstrPast) = "" or IsNull(vstrPast) = true or Trim(vstrPast) < 0 or Trim(vstrPast) > 14 Then
        '設定なし
        afPastDayCast = ""
    Else
        '設定あり
        '日数
        If Trim(vstrPast) = 0 Then
            xWkDate = "当日"
        ElseIf Trim(vstrPast) = 1 Then
            xWkDate = "前日"
        Else
            xWkDate = Trim(vstrPast) + "日前"
        End If

        If vintFlg = 0 Then
            '曜日
            xWkVal = ((Trim(vstrPast) - 14 - Trim(vstrBase)) * -1) Mod 7
            Select Case xWkVal
            Case 0
                xWkYobi = "日"
            Case 1
                xWkYobi = "月"
            Case 2
                xWkYobi = "火"
            Case 3
                xWkYobi = "水"
            Case 4
                xWkYobi = "木"
            Case 5
                xWkYobi = "金"
            Case Else
                xWkYobi = "土"
            End Select
            
            xWkYobi = "（" & xWkYobi & "）"
            
            afPastDayCast = xWkDate & xWkYobi
        Else
            afPastDayCast = xWkDate
        End If
    End If
End Function

Function afHoliDayCast(vstrWeek, vstrYobi, vBlnFlg)
'************************************************************************
'*  関数名      : Function afHoliDayCast()
'*  機能概要    : その他休日設定を表示する
'*  引数        : ByVal vstrWeek				: 第何週
'*  　　        : ByVal vstrPast				: 曜日
'*  　　        : ByVal vstrPast				: 先頭フラグ
'*  戻り値      : 成形した日にち情報
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************

    Dim xWkYobi
    
    Select Case Trim(vstrYobi)
    Case "1"
        xWkYobi = "日曜日"
    Case "2"
        xWkYobi = "月曜日"
    Case "3"
        xWkYobi = "火曜日"
    Case "4"
        xWkYobi = "水曜日"
    Case "5"
        xWkYobi = "木曜日"
    Case "6"
        xWkYobi = "金曜日"
    Case "7"
        xWkYobi = "土曜日"
    End Select
    
    If vBlnFlg = true Then
        afHoliDayCast = "第" & vstrWeek & xWkYobi
    Else
        afHoliDayCast = "、第" & vstrWeek & xWkYobi
    End If

End Function

Function afSelected_YobiGet(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function afSelected_YobiGet
'*  機能概要    : 選択された曜日の数値を取得
'*  引数        : vValue1:基点となる曜日の値
'*              : vValue2:過去日数
'*  戻り値      : "selected"または""
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************

    If Trim(vValue2) = "" or IsNull(vValue2) = true or Trim(vValue2) < 0 or Trim(vValue2) > 14 Then
    	afSelected_YobiGet = vValue1
	Else
	    afSelected_YobiGet = ((Trim(vValue2) - 14 - Trim(vValue1)) * -1) Mod 7
	End If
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
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
    Dim xWkSelVal
    
    xWkSelVal = cfIIF(IsNull(vValue1), "", vValue1)
    
	afCompareToSelected_Haiso = cfIIf(CStr(xWkSelVal) = CStr(vValue2), "selected", "")
End Function

%>
