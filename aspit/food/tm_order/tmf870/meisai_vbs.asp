<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数

	Dim apintSearchHolidayListCnt	'検索結果表示件数
	Dim apstrSearchHolidayList()	'検索結果リスト配列
	
	Dim apintUseTuikaHaisoKbn       '追加配送設定可能区分

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【tmf870】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'【tmf870】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'営業所リストの存在チェック
'	If Not cfIsExistEigyoshoList_Shiiresaki(aplngLogonShiiresakiCd, apblnConst_DebugMode) Then
'		Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "営業所リスト", apblnConst_DebugMode)
'		apintDefault_ErrCd = 3
'		Exit Sub
'	End If

	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT [追加配送区分] "
	xSql = xSql & "FROM [M_取引設定] "
	xSql = xSql & "WHERE [仕入先CD] = ? "
	xSql = xSql & "AND [追加配送区分] = 1 "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
	    '表示情報行を非表示
		apintUseTuikaHaisoKbn = 0
	Case Else
		'SQL_SUCCESS
		If ISNULL(xTempTbl(0, 0)) = True Then
    	    '表示情報行を非表示
		    apintUseTuikaHaisoKbn = 0
		Else
		    If CInt(xTempTbl(0, 0)) = 0 Then
    	        '表示情報行を非表示
		        apintUseTuikaHaisoKbn = 0
            Else
        		apintUseTuikaHaisoKbn = 1
        	End If
        End If
	End Select

	Set xParameterList = Nothing
	
End Sub

Function afShimejikanCast(vstrShimejikan)
'************************************************************************
'*  関数名      : Function afShimejikanCast()
'*  機能概要    : 締時間が深夜帯の場合、28時間表記を付加する
'*  引数        : ByVal vstrShimejikan				: 締時間(IN)
'*  戻り値      : 成形した締時間
'*  備考        :
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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

Function afPastDayCast(vstrBase, vstrPast)
'************************************************************************
'*  関数名      : Function afPastDayCast()
'*  機能概要    : 受注日などの「～日前」を表示する
'*  引数        : ByVal vstrBase				: 基点となる曜日の値(IN)
'*  　　        : ByVal vstrPast				: 過去日数
'*  戻り値      : 成形した日にち情報
'*  備考        :
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*  戻り値      : 曜日の数値
'*  備考        :
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
    Dim xWkSelVal
    
    xWkSelVal = cfIIF(IsNull(vValue1), "", vValue1)
    
	afCompareToSelected_Haiso = cfIIf(CStr(xWkSelVal) = CStr(vValue2), "selected", "")
End Function

%>
