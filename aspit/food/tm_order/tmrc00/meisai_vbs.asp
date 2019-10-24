<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tmrc00】前画面からの引継値を取得
	'--------------------------------------------------

	'--------------------------------------------------
	'【tmrc00】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    Set xParameterList = New ParameterList

    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン
	    '企業リストの存在チェック
	    If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonKigyoCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 1
		    Exit Sub
	    End If
    
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonKigyoCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 2
		    Exit Sub
	    End If
    
        '基点日を設定
        apstrKitenDay = apstrSysDate
    
    Else
        '仕入先ログイン以外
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

	    '企業リストの存在チェック
	    If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 1
		    Exit sub
	    End If

	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 2
		    Exit Sub
	    End If

	    '仕入先リストの存在チェック
	    If Not cfIsExistCalendarShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 3
		    Exit Sub
	    End If

    End If
    
	Set xParameterList = Nothing
	
End Sub

Function afSelected_YobiGet(vStrDate)
'************************************************************************
'*  関数名      : Function afSelected_YobiGet
'*  機能概要    : 選択された曜日の数値を取得
'*  引数        : vValue(YYYY/MM/DD)
'*  戻り値      : 日～月
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
    Dim xWeekNum
    
    xWeekNum = WeekDay(vStrDate, 1)
    
    Select Case CInt(xWeekNum)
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

Function afShimeTimeCast(vStrTime)
'************************************************************************
'*  関数名      : Function afShimeTimeCast
'*  機能概要    : 締時間が深夜帯(00:00～04:00)の場合、28時間表記(24:00～28:00)にする
'*  引数        : vStrTime(hh:mm)
'*  戻り値      : hh:mm
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
    Dim xWkHour
    
    If IsNull(vStrTime) = true or Trim(vStrTime) = "" Then
        afShimeTimeCast = ""
        Exit Function
    End If
    
    If vStrTime >= "00:00" and vStrTime <= "04:00" Then
        '00:00～04:00
        xWkHour = CInt(LEFT(vStrTime, 2)) + 24                  'hh部に24を加算
        afShimeTimeCast = CStr(xWkHour) & Right(vStrTime, 3)    '加算したhh部にmm部を結合して戻り値とする
    Else
        '上記以外は引数をそのまま返す
        afShimeTimeCast = vStrTime
    End If
    
End Function

Function afShimeTimeCast2(vStrTime)
'************************************************************************
'*  関数名      : Function afShimeTimeCast2
'*  機能概要    : 締時間が深夜帯(00:00～04:00)の場合、28時間表記(24:00～28:00)にする
'*  引数        : vStrTime(yyyy/mm/dd hh:mm or 区分+hh:mm)
'*  戻り値      : yyyy/mm/dd hh:mm or 区分+hh:mm
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
    Dim xWkTime
    Dim xWkHour
    Dim xTime24
    
    'hh:mm部のみ変数格納
    xWkTime = Right(vStrTime, 5)

    If xWkTime >= "00:00" and xWkTime <= "04:00" Then
        '00:00～04:00
        xWkHour = CInt(LEFT(xWkTime, 2)) + 24                   'hh部に24を加算
        xTime24 = CStr(xWkHour) & Right(xWkTime, 3)             '加算したhh部にmm部を結合する
        afShimeTimeCast2 = Replace(vStrTime, xWkTime, xTime24)  '引数のhh:mm部を24時間表記のhh:mmに置換する
    Else
        '上記以外は引数をそのまま返す
        afShimeTimeCast2 = vStrTime
    End If
    
End Function

%>
