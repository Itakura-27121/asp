<!--Revision 25.4.9 -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'*              : Rev 15.1.5   返品伝票の金額が前年原価実績に加算されているバグ修正 by 鈴木
'*            　: Rev 19.10.28  ios12,android9対応(s-978) by 川浪
'*              : Rev 24.7.19   V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'*              : Rev 25.4.9   V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by 川﨑
'************************************************************************

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
Dim apArrMeisaiData()			'データ保存配列(明細)
Dim apIntMeisaiCnt				'データ保存配列(明細)の要素数
Dim apArrSyukuSaiJitsuData()	'データ保存配列(M_祝祭日データ)
Dim apIntSyukuSaiJitsuCnt		'データ保存配列(M_祝祭日データ)の要素数
Dim apIntSelTenpoCd				'店舗コード
Dim apStrStartDay_LastYear		'前年対象年月日の開始日
Dim apStrEndDay_LastYear		'前年対象年月日の終了日
Dim apIntBunsekiKingaku			'分析金額(M_売上基本)

Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiData() 
'*  機能概要　: 明細表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xStrDate
	
	afGetMeisaiData = False
	
	Call csGetGetudoDate(Request("selYear") & "/" & Right("00" & Request("selMonth"),2),Right("00" & apStrKessanD,2),apIntGetsudoFlg,apStrStartDay,apStrEndDay)	
	
	xStrDate = apStrStartDay
	apIntMeisaiCnt = 0
	
	'M_祝祭日データ取得
	If Not afGetSyukusaiJitsu Then
		Exit Function
	End If
	
	'---------------------------
	' 明細データ配列の初期化
	'---------------------------
	Erase apArrMeisaiData
	
	Do
		If xStrDate > apStrEndDay Or apIntMeisaiCnt = 32 Then
		  Exit Do
		End If
    
		Redim Preserve apArrMeisaiData(18,apIntMeisaiCnt)
    
		If apIntMeisaiCnt = 0 Then
			apArrMeisaiData(0,apIntMeisaiCnt)  = ""
			apArrMeisaiData(1,apIntMeisaiCnt)  = "合&nbsp;計"
			apArrMeisaiData(2,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(3,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(4,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(5,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(6,apIntMeisaiCnt)  = "0.0"
			apArrMeisaiData(7,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(8,apIntMeisaiCnt)  = "0.0"
			apArrMeisaiData(9,apIntMeisaiCnt)  = "0"
			apArrMeisaiData(10,apIntMeisaiCnt) = "0.0"
			apArrMeisaiData(11,apIntMeisaiCnt) = "0"
			apArrMeisaiData(12,apIntMeisaiCnt) = "0"
			apArrMeisaiData(13,apIntMeisaiCnt) = "0.0"
			apArrMeisaiData(14,apIntMeisaiCnt) = "0"
			apArrMeisaiData(15,apIntMeisaiCnt) = "0.0"
			apArrMeisaiData(16,apIntMeisaiCnt) = "0.0"
			apArrMeisaiData(17,apIntMeisaiCnt) = ""
			apArrMeisaiData(18,apIntMeisaiCnt) = "0"
		Else
			'年月日
			apArrMeisaiData(0,apIntMeisaiCnt)  = xStrDate
			'曜日
			apArrMeisaiData(1,apIntMeisaiCnt)  = Format(xStrDate,"aaa")
			'売上予算(当年)
			apArrMeisaiData(2,apIntMeisaiCnt)  = "0"
			'売上実績(当年)
			apArrMeisaiData(3,apIntMeisaiCnt)  = "0"
			'前年人件費予算
			apArrMeisaiData(4,apIntMeisaiCnt)  = "0"
			'前年総人件費実績
			apArrMeisaiData(5,apIntMeisaiCnt)  = "0"
			'前年総人件費率
			apArrMeisaiData(6,apIntMeisaiCnt)  = "0.0"
			'前年PA人件費実績
			apArrMeisaiData(7,apIntMeisaiCnt)  = "0"
			'前年PA人件費率
			apArrMeisaiData(8,apIntMeisaiCnt)  = "0.0"      
			'当年人件費予算
			apArrMeisaiData(9,apIntMeisaiCnt)  = "0"     
			'当年予算人件費率
			apArrMeisaiData(10,apIntMeisaiCnt) = "0.0"   
			'前年原価予算
			apArrMeisaiData(11,apIntMeisaiCnt) = "0"
			'前年原価実績
			apArrMeisaiData(12,apIntMeisaiCnt) = "0"
			'前年原価達成率
			apArrMeisaiData(13,apIntMeisaiCnt) = "0.0"
			'当年原価予算
			apArrMeisaiData(14,apIntMeisaiCnt) = "0"
			'原価費構成比
			apArrMeisaiData(15,apIntMeisaiCnt) = "0.0"
			'原価率
			apArrMeisaiData(16,apIntMeisaiCnt) = "0.0"
			'曜日の色
			If Not afSetYoubiColor(xStrDate,apArrMeisaiData(1,apIntMeisaiCnt), apArrMeisaiData(17,apIntMeisaiCnt)) Then
				apArrMeisaiData(17,apIntMeisaiCnt) = ""
			End If
			'売上実績(前年)
			apArrMeisaiData(18,apIntMeisaiCnt)  = "0"
			
			xStrDate = Format(DateAdd("d",1,xStrDate),"yyyy/mm/dd") 
		End If
	
		apIntMeisaiCnt = apIntMeisaiCnt + 1
	Loop
  
    '---------------------------
	' BKデータ判定
	'---------------------------
    
	If Not cfIsRegistableJissekiTable("A_日別人件費予算F", apStrStartDay, apLngKigyoCd, False) Then
	  apIntDefault_ErrCd = 5
	  Exit Function
	End If
	
	If Not cfIsRegistableJissekiTable("A_日別原価予算F", apStrStartDay, apLngKigyoCd, False) Then
	  apIntDefault_ErrCd = 5
	  Exit Function
	End If
	
	'---------------------------
	' 明細データ取得
	'---------------------------
	
	'前年対象年月日を取得
	Call asGetHiduke_LastYear()
	
	'売上基本を取得
	If Not afGetUriageKihon Then
		Exit Function
	End If
	
	'売上予算を取得
	If Not afGetUriageYosan Then
		Exit Function
	End If
	
	'売上実績を取得
	If Not afGetUriageJisseki Then
		Exit Function
	End If
	
	'前年/当年人件費予算を取得
	If Not afGetJinkenhiYosan Then
		Exit Function
	End If
	
	'前年人件費実績を取得
	If Not afGetJinkenhiJisseki() Then
		Exit Function
	End If
	
	'前年原価実績を取得
	If Not afGetGenkaJisseki Then
		Exit Function
	End If
	
	'前年/当年原価予算を取得
	If Not afGetGenkaYosan Then
		exit Function
	End If
	
	afGetMeisaiData = True
  
End Function

Function afGetSyukusaiJitsu()
'************************************************************************
'*  関数名　　: Function afGetSyukusaiJitsu() 
'*  機能概要　: M_祝祭日を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	
	afGetSyukusaiJitsu = False
	
	xSql = ""
	xSql = xSql & "SELECT 年月日"
	xSql = xSql & " FROM M_祝祭日"
	xSql = xSql & " WHERE 年月日 >= '" & apStrStartDay  & "'"
	xSql = xSql & " AND 年月日 <= '" & apStrEndDay  & "'"
	
	Select Case cfMkArraySearchData(xSql,apIntSyukuSaiJitsuCnt,apArrSyukuSaiJitsuData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afSetYoubiColor(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	End Select
	
	afGetSyukusaiJitsu = True
	
End Function

Function afSetYoubiColor(ByVal vDate, ByVal vYoubi, ByRef rColor)
'************************************************************************
'*  関数名　　: Function afSetYoubiColor() 
'*  機能概要　: 明細に表示する曜日の色を設定
'*  引数　　　: vDate :年月日(IN)
'*  　　　　　: vYoubi:曜日(IN)
'*  　　　　　: rColor:色  (OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xIdx
	Dim xNum
	
	afSetYoubiColor = False
	
	rColor = "colorWeekday"
	
	Select Case vYoubi
		Case "日"
			rColor = rColor + "1"
		Case "月"
			rColor = rColor + "2"
		Case "火"
			rColor = rColor + "3"
		Case "水"
			rColor = rColor + "4"
		Case "木"
			rColor = rColor + "5"
		Case "金"
			rColor = rColor + "6"
		Case "土"
			rColor = rColor + "7"
	End Select
	
	'祝祭日がある場合
	If apIntSyukuSaiJitsuCnt > 0 Then
		For xIdx = 0 To Ubound(apArrSyukuSaiJitsuData,2)
			If vDate = apArrSyukuSaiJitsuData(0,xIdx) Then
				rColor = "colorHoliday"
				Exit For
			End If
		Next
	End If

	afSetYoubiColor = True
	
End Function

Sub asGetHiduke_LastYear()
'************************************************************************
'*  関数名　　　: Sub asGetHiduke_LastYear()
'*  機能概要　　: 前年対象期間取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xDayRange
	Dim xMargin
	Dim xTempDay
	Dim xIdx
	
	If apIntRdoJisseki = 1 Then
		'同日
		apStrStartDay_LastYear = Dateadd("yyyy", -1, apStrStartDay)
		apStrEndDay_LastYear   = Dateadd("yyyy", -1, apStrEndDay)
	Else
		'同曜日
		'対象期間の日付の間隔を取得
		xDayRange = DateDiff("d", apStrStartDay, apStrEndDay)
	
		'前年同日の対象期間開始日を取得
		xTempDay = DateAdd("yyyy", -1, apStrStartDay)
	
		'前年同曜日の対象開始日設定
		'当年の対象開始日と同曜日である前年の日付を取得
		For xIdx = 0 To 6
			'同じ曜日の日付が見つかるまで、期間開始日から1日ずつ加算していく
			xTempDay = CStr(DateAdd("d", 1, xTempDay))
			If WeekDay(apStrStartDay) = WeekDay(xTempDay) Then
				apStrStartDay_LastYear = xTempDay
				xMargin = xIdx + 1
				Exit For
			Else
				apStrStartDay_LastYear = xTempDay
				xMargin = xIdx + 1
			End If
		Next
	
		'前年同曜日の対象終了日設定
		'FROM + 対象期間の日付の間隔
		apStrEndDay_LastYear = CStr(DateAdd("d", xDayRange, apStrStartDay_LastYear))
	End If

End Sub

Function afGetUriageKihon()
'************************************************************************
'*  関数名　　: Function afGetUriageKihon() 
'*  機能概要　: M_売上基本の取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	
	afGetUriageKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 分析金額"
	xSql = xSql & " FROM M_売上基本"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	
	Select Case cfGetSearchData(xSql,apIntBunsekiKingaku,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetUriageKihon(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'データなし
		apIntDefault_ErrCd = 6
		apStrDetail = "afGetUriageKihon(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	End Select
	
	afGetUriageKihon = True
	
End Function

Function afGetUriageYosan()
'************************************************************************
'*  関数名　　: Function afGetUriageYosan() 
'*  機能概要　: A_日別売上予算Fの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xIdx
	Dim xIdy
	Dim xSum
	
	afGetUriageYosan = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 売上日,金額"
	xSql = xSql & " FROM A_日別売上予算F"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
	xSql = xSql & " AND 売上日 BETWEEN '" & apStrStartDay & "' AND '"  & apStrEndDay & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetUriageYosan(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		xSum = 0
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If Right(apArrMeisaiData(0,xIdx),5) = Right(xData(0,xIdy),5) Then
					apArrMeisaiData(2,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(2,xIdx)
				End If
			Next
		Next
		apArrMeisaiData(2,0) = xSum
	End Select
	
	afGetUriageYosan = True
	
End Function

Function afGetUriageJisseki()
'************************************************************************
'*  関数名　　: Function afGetUriageJisseki() 
'*  機能概要　: A_日別売上Fの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xSum
	Dim xIdx
	Dim xIdy
	Dim xYear
	
	afGetUriageJisseki = False
	
	xSql = ""
	xSql = xSql & "SELECT 売上日,"
	Select Case CInt(apIntBunsekiKingaku)
	Case 0
		xSql = xSql & " 総売上+消費税"
	Case 1
		xSql = xSql & " 総売上"
	Case 2
		xSql = xSql & " 純売上+消費税"
	Case 3
		xSql = xSql & " 純売上"
	End Select
	xSql = xSql & " FROM A_日別売上F"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
	xSql = xSql & " AND (売上日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
	xSql = xSql & "      OR 売上日 BETWEEN '" & apStrStartDay & "' AND '" & apStrEndDay & "')"
	xSql = xSql & " ORDER BY 売上日"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetUriageJisseki(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		'前年分
		xSum = 0
		xYear = Left(apStrStartDay,4)-1
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If xYear & "/" & Right(apArrMeisaiData(0,xIdx),5) = xData(0,xIdy) Then
					apArrMeisaiData(18,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(18,xIdx)
					Exit For
				End If
			Next
		Next
		apArrMeisaiData(18,0) = xSum
		
		'当年分
		xSum = 0
		xYear = Left(apStrStartDay,4)
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If xYear & "/" & Right(apArrMeisaiData(0,xIdx),5) = xData(0,xIdy) Then
					apArrMeisaiData(3,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(3,xIdx)
					Exit For
				End If
			Next
		Next
		apArrMeisaiData(3,0) = xSum

	End Select
	
	afGetUriageJisseki = True
	
End Function

Function afGetJinkenhiYosan()
'************************************************************************
'*  関数名　　: Function afGetJinkenhiYosan() 
'*  機能概要　: A_日別人件費予算Fの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xIdx
	Dim xIdy
	Dim xSum
	Dim xYear
	Dim xLastYearDay
	
	afGetJinkenhiYosan = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 売上日,金額"
	xSql = xSql & " FROM A_日別人件費予算F"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
	xSql = xSql & " AND (売上日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
	xSql = xSql & "      OR 売上日 BETWEEN '" & apStrStartDay & "' AND '" & apStrEndDay & "')"
	xSql = xSql & " ORDER BY 売上日"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetJinkenhiYosan(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		'前年分
		xSum = 0
		xYear = Left(apStrStartDay,4)-1

		xLastYearDay = Cstr(apStrStartDay_LastYear)
		
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If xLastYearDay = xData(0,xIdy) Then
					apArrMeisaiData(4,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + Ccur(xData(1,xIdy))
					Exit For
				End If
			Next
			
			xLastYearDay = Cstr(Dateadd("d", xIdx, apStrStartDay_LastYear))
		Next
				
		apArrMeisaiData(4,0) = xSum
		
		'当年分
		xSum = 0
		xYear = Left(apStrStartDay,4)
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
		
			'当年人件費予算
			For xIdy = 0 To Ubound(xData,2)
				If xYear & "/" & Right(apArrMeisaiData(0,xIdx),5) = xData(0,xIdy) Then
					apArrMeisaiData(9,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + Ccur(xData(1,xIdy))
					Exit For
				End If
			Next
			
			'当年予算人件費率
			If apArrMeisaiData(2,xIdx) <> 0 Then
				apArrMeisaiData(10,xIdx) = FormatNumber(apArrMeisaiData(9,xIdx) / apArrMeisaiData(2,xIdx) * 100, 1, -1, 0, 0)
			End If
			
		Next
		
		apArrMeisaiData(9,0) = xSum
		
		'当年予算人件費率(合計)
		If apArrMeisaiData(2,0) <> 0 Then
			apArrMeisaiData(10,0) = FormatNumber(xSum / apArrMeisaiData(2,0) * 100, 1, -1, 0, 0)
		End If
		
	End Select
		
	afGetJinkenhiYosan = True
	
End Function

Function afGetJinkenhiJisseki()
'************************************************************************
'*  関数名    : Function afGetJinkenhiJisseki() 
'*  機能概要　: B_日別実働時間Fの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xSum
	Dim xSumPA
	Dim xIdx
	Dim xIdy
	Dim xLastYearDay
	
	afGetJinkenhiJisseki  = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 年月日, SUM(人件費) AS 総人件費, SUM(PA人件費) AS PA人件費"
	xSql = xSql & " FROM B_日別実働時間F"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
	xSql = xSql & " AND 年月日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
	xSql = xSql & " GROUP BY 年月日"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetJinkenhiJisseki(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		xSum = 0
		
		xLastYearDay = Cstr(apStrStartDay_LastYear)
		
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If Right(xLastYearDay,5)  = Right(xData(0,xIdy),5) Then
				
					apArrMeisaiData(5,xIdx) = Ccur(xData(1,xIdy))
					apArrMeisaiData(7,xIdx) = Ccur(xData(2,xIdy))
					xSum   = xSum   + apArrMeisaiData(5,xIdx)
					xSumPA = xSumPA + apArrMeisaiData(7,xIdx)
					exit for
				End If
			Next
			xLastYearDay = Cstr(Dateadd("d", xIdx, apStrStartDay_LastYear))
		Next
		apArrMeisaiData(5,0) = xSum
		apArrMeisaiData(7,0) = xSumPA
		
		For xIdx = 0 To Ubound(apArrMeisaiData,2)
			If apArrMeisaiData(18,xIdx) <> "0" Then
				apArrMeisaiData(6,xIdx) = FormatNumber(apArrMeisaiData(5,xIdx) / apArrMeisaiData(18,xIdx) * 100, 1, -1, 0, 0)
				apArrMeisaiData(8,xIdx) = FormatNumber(apArrMeisaiData(7,xIdx) / apArrMeisaiData(18,xIdx) * 100, 1, -1, 0, 0)
			End If
		Next
	End Select
	
	afGetJinkenhiJisseki  = True
	
End Function

Function afGetGenkaJisseki()
'************************************************************************
'*  関数名      : Function afGetGenkaJisseki() 
'*  機能概要    : S_仕入伝票HF、F_小口現金出金Fの取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : Rev 12.4.27 新規作成 by 橋本
'*              : Rev 15.1.5   返品伝票の金額が前年原価実績に加算されているバグ修正 by 鈴木
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xData()
    Dim xIdx
    Dim xIdy
    Dim xSum
    Dim xLastYearDay
    Dim xJGenkaSql
    
    afGetGenkaJisseki  = False
    
    '原価金額表示区分と分析金額(M_売上基本)により取得値を設定
    If apIntRdoGenka = 0 Then
        If CInt(apIntBunsekiKingaku) = 1 Or CInt(apIntBunsekiKingaku) = 3 Then
            xJGenkaSql = "伝票合計金額"
        Else
            xJGenkaSql = "伝票合計金額+伝票外税消費税金額"
        End If
    Else
        If CInt(apIntBunsekiKingaku) = 1 Or CInt(apIntBunsekiKingaku) = 3 Then
            xJGenkaSql = "店舗伝票合計金額"
        Else
            xJGenkaSql = "店舗伝票合計金額+店舗伝票外税消費税金額"
        End If
    End If
    
    
    xSql = ""
    xSql = xSql & "SELECT 年月日"
    xSql = xSql & "     , SUM(t.金額)"
    xSql = xSql & "  FROM (SELECT 精算仕入日 AS 年月日"
    xSql = xSql & "             , SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (" & xJGenkaSql & ")) AS 金額"
    xSql = xSql & "          FROM S_仕入伝票HF"
    xSql = xSql & "          LEFT JOIN M_科目"
    xSql = xSql & "            ON S_仕入伝票HF.企業CD = M_科目.企業CD"
    xSql = xSql & "           AND S_仕入伝票HF.科目CD = M_科目.科目CD"
    xSql = xSql & "         WHERE S_仕入伝票HF.企業CD = " & apLngKigyoCd
    xSql = xSql & "           AND S_仕入伝票HF.店舗CD = " & apIntSelTenpoCd
    xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
    xSql = xSql & "           AND M_科目.経費区分 = 0"
    xSql = xSql & "         GROUP BY 精算仕入日"
	
	xSql = xSql & " UNION ALL"
	xSql = xSql & "		SELECT 年月日,SUM(金額) FROM F_小口現金出金F"
	xSql = xSql & "		LEFT JOIN M_小口現金科目"
	xSql = xSql & "		ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD"
	xSql = xSql & "		AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD"
	xSql = xSql & "		WHERE F_小口現金出金F.企業CD = " & apLngKigyoCd
	xSql = xSql & "		AND F_小口現金出金F.店舗CD = " & apIntSelTenpoCd
	xSql = xSql & "		AND F_小口現金出金F.年月日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
	xSql = xSql & "		AND M_小口現金科目.経費区分 = 0"
	xSql = xSql & "		GROUP BY 年月日) AS t"
	xSql = xSql & " GROUP BY t.年月日"

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetUriageJisseki(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		xSum = 0
		
		xLastYearDay = Cstr(apStrStartDay_LastYear)
		
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If Right(xLastYearDay,5) = Right(xData(0,xIdy),5) Then
					apArrMeisaiData(12,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(12,xIdx)
					Exit For
				End If
			Next
			xLastYearDay = Cstr(Dateadd("d", xIdx, apStrStartDay_LastYear))
		Next
		apArrMeisaiData(12,0) = xSum
	End Select
		
	afGetGenkaJisseki  = True
	
End Function

Function afGetGenkaYosan()
'************************************************************************
'*  関数名    : afGetGenkaYosan() 
'*  機能概要  : A_日別原価予算の取得
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xIdx
	Dim xIdy
	Dim xSum
	Dim xYear
	Dim xLastYearDay
	
	afGetGenkaYosan = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 売上日,金額"
	xSql = xSql & " FROM A_日別原価予算F"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
	xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
	xSql = xSql & " AND (売上日 BETWEEN '" & apStrStartDay_LastYear & "' AND '" & apStrEndDay_LastYear & "'"
	xSql = xSql & "      OR 売上日 BETWEEN '" & apStrStartDay & "' AND '" & apStrEndDay & "')"
	xSql = xSql & " ORDER BY 売上日"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetGenkaYosan(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_SUCCESS
		'前年
		xSum = 0
		xYear = Left(apStrStartDay,4)-1
		xLastYearDay = Cstr(apStrStartDay_LastYear)
		
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If xLastYearDay = xData(0,xIdy) Then
					apArrMeisaiData(11,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(11,xIdx)
					Exit For
				End If
			Next
			xLastYearDay = Cstr(Dateadd("d", xIdx, apStrStartDay_LastYear))
		Next
		apArrMeisaiData(11,0) = xSum
		
		'当年
		xSum = 0
		xYear = Left(apStrStartDay,4)
		For xIdx = 1 To Ubound(apArrMeisaiData,2)
			For xIdy = 0 To Ubound(xData,2)
				If xYear & "/" & Right(apArrMeisaiData(0,xIdx),5) = xData(0,xIdy) Then
					apArrMeisaiData(14,xIdx) = Ccur(xData(1,xIdy))
					xSum = xSum + apArrMeisaiData(14,xIdx)
					Exit For
				End If
			Next
		Next
		apArrMeisaiData(14,0) = xSum
		
		'比率の計算
		For xIdx = 0 To Ubound(apArrMeisaiData,2)
		
			if (xIdx <> 0) then
				'原価費構成比
				If apArrMeisaiData(14,0) <> 0 Then
					apArrMeisaiData(15,xIdx) = FormatNumber(apArrMeisaiData(14,xIdx) / apArrMeisaiData(14,0) * 100, 1, -1, 0, 0)
				End If
			end if
			
			'原価率
			If apArrMeisaiData(2,xIdx) <> 0 Then
				apArrMeisaiData(16,xIdx) = FormatNumber(apArrMeisaiData(14,xIdx) / apArrMeisaiData(2,xIdx) * 100, 1, -1, 0, 0)
			End If
			
			'前年原価達成率
			If apArrMeisaiData(11,xIdx) <> 0 Then
				apArrMeisaiData(13,xIdx) = FormatNumber(apArrMeisaiData(12,xIdx) / apArrMeisaiData(11,xIdx) * 100, 1, -1, 0, 0)
			End If			
			
		Next
		
	End Select	
	
	afGetGenkaYosan = True
	
End Function

Function afDeleteInsert()
'************************************************************************
'*  関数名    : afDeleteInsert() 
'*  機能概要  : 更新ﾎﾞﾀﾝ押下時の処理
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xJinkenhiYosan(31)		'当年人件費予算
	Dim xGenkaYosan(31)			'当年原価予算
	Dim xNengetuhi				'年月日(開始から終了まで)
	Dim xMeisaiCnt				'明細件数
	Dim xSql			        'SQL文
	Dim xRecCnt					
	Dim xIdx					
	
	On Error Resume Next

	afDeleteInsert = False
	    
    '---------------------------
	' BKデータ判定
	'---------------------------
    
	If Not cfIsRegistableJissekiTable("A_日別人件費予算F", apStrStartDay, apLngKigyoCd, False) Then
	  apIntDefault_ErrCd = 5
	  Exit Function
	End If
	
	If Not cfIsRegistableJissekiTable("A_日別原価予算F", apStrStartDay, apLngKigyoCd, False) Then
	  apIntDefault_ErrCd = 5
	  Exit Function
	End If
    
    '---------------------------
	' 画面データ取得
	'---------------------------
	
	'明細件数
	xMeisaiCnt  = Request("hidMeisaiCnt")
	For xIdx = 1 To xMeisaiCnt
		'当年人件費予算
		xJinkenhiYosan(xIdx) = Replace(Request("txtJinkenhiYosan" & xIdx), ",","")
		'当年原価予算
		xGenkaYosan(xIdx)    = Replace(Request("txtGenkaYosan" & xIdx)	, ",","")
	Next
	'年月度
	xNengetuhi  = Split(Request("hidNengetsuhi"),",")	
	
    '---------------------------
	' DELTE-INSERT開始
	'---------------------------
	
	'トランザクション
	objConn.BeginTrans        
    
	'A_日別人件費予算FへのDELETE-INSERT処理
	For xIdx = 1 To xMeisaiCnt
    
		'DELETE処理
		xSql = ""
		xSql = xSql & "DELETE FROM A_日別人件費予算F"
		xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
		xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
		xSql = xSql & " AND 売上日 = '" & trim(xNengetuhi(xIdx-1)) & "'"
		    
		objConn.execute xSql, xRecCnt
		    
		If err<>0 Then
			'ロールバック
			objConn.RollbackTrans 
			Call csOutputLogTxt(err.number, "afDeleteInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apIntDefault_ErrCd = SQL_NG
			Exit Function
		End If
    
		'INSERT処理
		xSql = ""
		xSql = "INSERT INTO A_日別人件費予算F"
		xSql = xSql & " ("
		xSql = xSql & "企業CD,店舗CD,売上日,売上年度,"
		xSql = xSql & "金額,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & apLngKigyoCd & "," & apIntSelTenpoCd & ","
		xSql = xSql & "'" & Trim(xNengetuhi(xIdx-1)) & "',"
		xSql = xSql & Request("hidSelNendo") & ","
		xSql = xSql & Trim(xJinkenhiYosan(xIdx)) & ","
		xSql = xSql & "'" & SESSION("LogonID") & "','" & cfSetDateTime() & "')"
		        
		objConn.Execute xSql,xRecCnt
		        
		If err<>0 Then
			'ロールバック
		    objConn.RollbackTrans
		    Call csOutputLogTxt(err.number, "afDeleteInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))   
		    apIntDefault_ErrCd = SQL_NG
		    Exit Function
		End If
		
		'DELETE処理
		xSql = ""
		xSql = xSql & "DELETE FROM A_日別原価予算F"
		xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd
		xSql = xSql & " AND 店舗CD = " & apIntSelTenpoCd
		xSql = xSql & " AND 売上日 = '" & trim(xNengetuhi(xIdx-1)) & "'"
		    
		objConn.execute xSql, xRecCnt
		    
		If err<>0 Then
		  'ロールバック
		  objConn.RollbackTrans 
		  Call csOutputLogTxt(err.number, "afDeleteInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		  apIntDefault_ErrCd = SQL_NG
		  Exit Function
		End If
    
		'INSERT処理
		xSql = "INSERT INTO A_日別原価予算F"
		xSql = xSql & " ("
		xSql = xSql & "企業CD,店舗CD,売上日,売上年度,"
		xSql = xSql & "金額,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & apLngKigyoCd & "," & apIntSelTenpoCd & ","
		xSql = xSql & "'" & trim(xNengetuhi(xIdx-1)) & "',"
		xSql = xSql & Request("hidSelNendo") & ","
		xSql = xSql & Trim(xGenkaYosan(xIdx)) & ","
		xSql = xSql & "'" & SESSION("LogonID") & "','" & cfSetDateTime() & "')"
		        
		objConn.Execute xSql,xRecCnt
		
		If err<>0 Then
		    'ロールバック
		    objConn.RollbackTrans
		    Call csOutputLogTxt(err.number, "afDeleteInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))   
		    apIntDefault_ErrCd = SQL_NG
		    Exit Function
		End If
	Next
    
	'コミット
	objConn.CommitTrans
	
	apIntDefault_ErrCd = 3
	
	afDeleteInsert = True
	
End Function

Function afGetYoubi(ByVal vYoubiKbn,ByRef rYoubiNm)
'************************************************************************
'*  関数名    : afGetYoubi() 
'*  機能概要  : 曜日設定処理
'*  引数      : vYoubiKbn:曜日区分
'*  戻り値    : rYoubiNm :曜日名
'*  備考      :
'*  更新履歴  : Rev 12.4.27 新規作成 by 橋本
'************************************************************************
  Select Case vYoubiKbn
	Case 1
	    rYoubiNm = "日曜日"
	Case 2
	    rYoubiNm = "月曜日"
	Case 3
	    rYoubiNm = "火曜日"
	Case 4
	    rYoubiNm = "水曜日"
	Case 5
	    rYoubiNm = "木曜日"
	Case 6
	    rYoubiNm = "金曜日"
	Case 7
	    rYoubiNm = "土曜日"
  End Select
  
End Function

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Call asCreateMeisaiJavascript()
	
	Dim xIdx
	Dim xHeaderTitle(15)
	Dim xWidth
	
	xHeaderTitle(0)  = "日付<br>曜日"
	xHeaderTitle(1)  = "売上予算"
	xHeaderTitle(2)  = "売上実績"
	xHeaderTitle(3)  = "前年人件費予算"
	xHeaderTitle(4)  = "前年総人件費実績"
	xHeaderTitle(5)  = "前年総人件費率"
	xHeaderTitle(6)  = "前年PA人件費実績"
	xHeaderTitle(7)  = "前年PA人件費率"
	xHeaderTitle(8)  = "当年人件費予算"
	xHeaderTitle(9)  = "当年予算人件費率"
	xHeaderTitle(10) = "前年原価予算"
	xHeaderTitle(11) = "前年原価実績"
	xHeaderTitle(12) = "前年原価達成率"
	xHeaderTitle(13) = "当年原価予算"
	xHeaderTitle(14) = "原価費構成比"
	xHeaderTitle(15) = "原価率"
	
	If SESSION("PROCID") = "TAF951" Then
		xWidth = "250px"
	Else
		xWidth = "300px"
	End If
%>
<div class="divKensakuJyoken" style="height:30px;width:1000px;">
<table>
	<tr>
		<td width="<%= xWidth %>" nowrap>
		対象年月&nbsp;：<%= Request("selYear") %>年<%= Request("selMonth") %>月度
		</td>
		<% If SESSION("PROCID") = "TAF951" Then %> 
		<td width="<%= xWidth %>" nowrap>
		企業名(R)&nbsp;：<%= Request("hidSelKigyoName") %>
		</td>		
		<% End If %>
		<% If CStr(Session("wk_ComType")) <> CON_TENPO Then %>
		<td width="<%= xWidth %>" nowrap>
		店舗名&nbsp;：<%= Request("hidSelTenpoName") %>
		</td>
		<% End If %>
		<td width="<%= xWidth %>" nowrap>
		前年実績&nbsp;：<%= Request("hidJissekiTxt") %>
		</td>
	</tr>
</table>
</div>
<br>
<span id="idLinkJinkenhi" class="forLinkText" onclick="asjOpenJinkenhiSet()">人件費予算一括設定</span>&nbsp;
<span id="idLinkGenka" class="forLinkText" onclick="asjOpenGenkaSet()">原価予算一括設定</span>
<br>
<br>
<form id="idFrmMeisai" name="frmMeisai" method="post" action="default.asp">
<table class="tbl_radius tbl_shadow tbl_border">
	<tr>
<%	For xIdx = 0 To 15
		Select Case xIdx
		Case 0 %>
		<td class="cell_header cell_center" colspan="2" width="150px" nowrap>
			<table>
				<tr>
					<td style="white-space: nowrap">
					<%= xHeaderTitle(xIdx) %>
					</td>
					<td>
					<img src="<% = G_CON_IMG_BTN_ALL_DISPLAY %>" id="imgDisplayAll" alt="全項目表示" 
					     class="img_button" onclick="asjClickAllDispBtn()" />
		            </td>
				</tr>
			</table>
		</td>
<%		Case 1,2,3,4,5,6,7,10,11,12 %>
		<td class="cell_header cell_nopadding cell_Closable<%=xIdx%>" nowrap onclick="asjClickCellClose(<%=xIdx%>)">
			<div style="width:100%;height:100%;">
			     <div style="text-align:right;">
				     <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" alt="閉じる" class="img_button imgColClose<% = xIdx %>" />
				 </div>
				 <table width="100%">
					<tr>
						<td style="text-align:center;padding-bottom:10px;" nowrap>
						<%= xHeaderTitle(xIdx) %>
						</td>
					</tr>
				</table>
			 </div>
		</td>
<%		Case Else %>
		<td class="cell_header cell_center" style="padding-top:6px;"  nowrap>
		<%= xHeaderTitle(xIdx) %>
		</td>
<%		End Select		
	Next %>
	</tr>
<%  For xIdx = 0 To Ubound(apArrMeisaiData,2) %>
	<tr>
<%      If xIdx = 0 Then %>
		<td class="cell_header cell_center" colspan="2">
		<%= apArrMeisaiData(1,xIdx) %>
		</td>
<%      Else %>
		<td class="cell_field tbl_border cell_center">
		<%= Right(apArrMeisaiData(0,xIdx),5) %>
		<input type="hidden" id="idHidNengetsuhi<%=xIdx%>" name="hidNengetsuhi" value="<%= apArrMeisaiData(0,xIdx) %>">
		</td>
		<td class="cell_field tbl_border cell_center <%= apArrMeisaiData(17,xIdx) %>" id="idLblYoubi<%=xIdx%>">
		<%= apArrMeisaiData(1,xIdx) %>
		</td>
<%      End If %>
		<td class="cell_field tbl_border cell_right cell_Closable1" id="idLblUriageYosan<%=xIdx%>" nowrap>
		<%= FormatNumber(apArrMeisaiData(2,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable2" nowrap>
		<%= FormatNumber(apArrMeisaiData(3,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable3" nowrap>
		<%= FormatNumber(apArrMeisaiData(4,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable4" nowrap>
		<%= FormatNumber(apArrMeisaiData(5,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable5" nowrap>
		<%= apArrMeisaiData(6,xIdx) %>&nbsp;%
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable6" nowrap>
		<%= FormatNumber(apArrMeisaiData(7,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable7" nowrap>
		<%= apArrMeisaiData(8,xIdx) %>&nbsp;%
		</td>
		<td class="cell_field tbl_border cell_right" nowrap
		    <% If xIdx = 0 Then Response.Write("id='idLblJinkenhiYosanTotal' name='LblJinkenhiYosanTotal'") End If %>>
		<% If xIdx = 0 Then%>
		<%= FormatNumber(apArrMeisaiData(9,xIdx), 0, -1, 0, -1) %>
		<% Else %>
			<input type="text" style="text-align:right" id="idTxtJinkenhiYosan<%= xIdx %>" name="txtJinkenhiYosan<%= xIdx %>"
			       value="<%= FormatNumber(apArrMeisaiData(9,xIdx), 0, -1, 0, -1) %>" class="txtNum11" maxlength="11"
			       onBlur="afjJinkenhiYosanProc(<%= xIdx %>,0);" onfocus="this.focus();">
		<% End If %>
		</td>
		<td class="cell_field tbl_border cell_right" id="idLblJinkenhiRitsu<%= xIdx %>" nowrap>
		<%= apArrMeisaiData(10,xIdx) %>&nbsp;%
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable10" nowrap>
		<%= FormatNumber(apArrMeisaiData(11,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable11" nowrap>
		<%= FormatNumber(apArrMeisaiData(12,xIdx), 0, -1, 0, -1) %>
		</td>
		<td class="cell_field tbl_border cell_right cell_Closable12" nowrap>
		<%= apArrMeisaiData(13,xIdx) %>&nbsp;%
		</td>
		<td class="cell_field tbl_border cell_right" nowrap
		    <% If xIdx = 0 Then Response.Write("id='idLblGenkaYosanTotal' name='LblGenkaYosanTotal'") End If %>>
		<% If xIdx = 0 Then %>
		<%= FormatNumber(apArrMeisaiData(14,xIdx), 0, -1, 0, -1) %>
		<% Else %>
			<input type="text" style="text-align:right" id="idTxtGenkaYosan<%= xIdx %>" name="txtGenkaYosan<%= xIdx %>"
			       value="<%= FormatNumber(apArrMeisaiData(14,xIdx), 0, -1, 0, -1) %>" class="txtNum11" maxlength="11"
			       onBlur="afjGenkaYosanProc(<%= xIdx %>,0);" onfocus="this.focus();">
		<% End If %>
		</td>
		<td class="cell_field tbl_border cell_right" id="idLblGenkahiKouseihi<%= xIdx %>" nowrap>
		<% If xIdx  = 0 Then %>
		&nbsp;
		<% Else %>
		<%= apArrMeisaiData(15,xIdx) %>&nbsp;%
		<% End If %>
		</td>
		<td class="cell_field tbl_border cell_right" id="idLblGenkaRitsu<%= xIdx %>" nowrap>
		<%= apArrMeisaiData(16,xIdx) %>&nbsp;%
		</td>
	</tr>
	<input type="hidden" id="idHidJinkenhiErrFlg<%= xIdx %>" name="hidJinkenhiErrFlg" value="0">
	<input type="hidden" id="idHidGenkaErrFlg<%= xIdx %>" name="hidGenkaErrFlg" value="0">
<%  Next %>
</table>
<input type="hidden" id="idHidUpdateFlg"    name="hidExeFlg"     value="0">
<input type="hidden" id="idHidMeisaiCnt"    name="hidMeisaiCnt"  value="<%= Ubound(apArrMeisaiData,2) %>">
<input type="hidden" name="hidSelTenpoCd">
<input type="hidden" name="hidSelNendo" value="<%= apStrSelNendo %>">
<input type="hidden" name="selTenpoList" value="<%= apIntSelTenpoIdx %>">
<input type="hidden" name="selYear"     value="<%= apStrSelNendo %>">
<input type="hidden" name="selMonth"    value="<%= apStrSelGetsudo %>">
<input type="hidden" name="rdoJisseki"  value="<%= apIntRdoJisseki %>">
<input type="hidden" name="selKigyoList" value="<%= apLngKigyoCd %>">
<input type="hidden" name="hidFcKbnFlg" value="<%= apBlnFcKbnFlg %>">
<input type="hidden" name="hidStartDay" value="<%= apStrStartDay %>">
<input type="hidden" name="hidInputChk" value="0">
<input type="hidden" id="idHidSyukusaiCnt" name="hidSyukusaiCnt" value="<%= apIntSyukuSaiJitsuCnt %>">
<% If apIntSyukuSaiJitsuCnt > 0 Then 
       For xIdx = 0 To Ubound(apArrSyukuSaiJitsuData,2) %>
       <input type="hidden" id="idHidSyukuSaiJitsu<%=xIdx%>" 
              name="hidSyukuSaiJitsu" value="<%= apArrSyukuSaiJitsuData(0,xIdx) %>">
<%     Next
   End If %>
<% 'セッションチェック用hidden項目 %>
<% Call csSessionCheck_hiddenHtml() %>
</form>
<script Language="JavaScript">
<!--
	var meisaiCnt = <%= Ubound(apArrMeisaiData,2) %>;          //明細件数
-->
</script>
<%
End Sub

Sub asMakeJinkenhiSetHTML()
'************************************************************************
'*  関数名　　: Sub asMakeJinkenhiSetHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
%>
<form action="javascript:void(0);" method="post" name="frmJinkenhiSet" id="idFrmJinkenhiSet">
	<div align="left" style="width:400px">
		<div class="common_search_div_title">
			<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
			<div style="float:left;">人件費予算一括設定</div>
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="idCloseBtn"
			     class="PopupCloser img_right img_button" onclick="cfClosePopup()"/>
			<div style="clear:both;"></div>
		</div>
		<br>
		<div style="padding-left:50px">
			<table width="200px">
				<tr>
					<td class="cell_header cell_center" width="120px" nowrap>
					人件費案分比率
					</td>
					<td class="cell_field tbl_border cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtJinkenhiRitsu" name="txtJinkenhiRitsu">&nbsp;&nbsp;%
					</td>
				</tr>
			</table>
			<span id="" class="forMessage">
			※売上予算を人件費案分比率にて案分します。
			</span>
		</div>
	</div>
	<br>
	<div style="width:400px">
		<img src="<%=G_CON_IMG_BTN_SUB_HANEI%>" alt="反映" id="idJinkenhiHaneiBtn" class="img_right img_button" onclick="afjInputCheckJinkenhi()"/>
	</div>
	<br>
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub

Sub asMakeGenkaSetHTML()
'************************************************************************
'*  関数名　　: Sub asMakeGenkaSetHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'*          　: Rev 19.10.28  ios12,android9対応(s-978) by 川浪
'************************************************************************
	Dim xIdx
	Dim xYoubi
%>
<form action="default.asp" method="post" name="frmGenkaSet" id="idFrmGenkaSet">
	<div style="width:730px" align="left">
		<div class="common_search_div_title">
			<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
			<div style="float: left;">原価予算一括設定</div>
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="idCloseBtn" class="PopupCloser img_right img_button" onclick="cfClosePopup()"/>
			<div style="clear:both;"></div>
		</div>
		<br>
		<div style="padding-left:40px">
			<table>
				<tr>
					<td class="cell_header cell_center" nowrap>
					原価予算月合計
					</td>
					<td class="cell_field tbl_border" nowrap>
					<input type="text" class="txtNum9" maxlength="9" id="idTxtGenkaGokei" name="txtGenkaGokei">&nbsp;を曜日別構成比で案分
					</td>
				</tr>
			</table>
			<br>
			<table width="640px">
				<tr>
					<td class="cell_header cell_center" width="80px" nowrap>
					曜日
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					日
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					月
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					火
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					水
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					木
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					金
					</td>
					<td class="cell_header cell_center" width="80px" nowrap>
					土
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap>
					曜日別構成比
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi0" name="txtYoubi0">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi1" name="txtYoubi1">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi2" name="txtYoubi2">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi3" name="txtYoubi3">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi4" name="txtYoubi4">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi5" name="txtYoubi5">&nbsp;&nbsp;%
					</td>
					<td class="cell_field cell_center" width="80px" nowrap>
						<input type="text" class="txtNum5" maxlength="5" id="idTxtYoubi6" name="txtYoubi6">&nbsp;&nbsp;%
					</td>
				</tr>
			</table>
			<br>
			<table>
				<tr>
					<td class="cell_header cell_center" width=120px" nowrap>
						祝祭日当日の扱い
					</td>
					<td class="cell_field cell_center" width="100px" nowrap>
						<select id="idSelToujitsu" name="selToujitsu">
						<% For xIdx= 1 To 7
						       Call afGetYoubi(xIdx,xYoubi) %>
							<option value="<%= xIdx %>"><%= xYoubi %></option>
						<% Next %>
						</select>
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" width=120px" nowrap>
						祝祭日前日の扱い
					</td>
					<td class="cell_field cell_center" width="100px" nowrap>
						<select id="idSelZenjitsu" name="selZenjitsu">
						<% For xIdx = 1 To 7
						       Call afGetYoubi(xIdx,xYoubi) %>
							<option value="<%= xIdx %>"><%= xYoubi %></option>
						<% Next %>
						</select>
					</td>
				</tr>
			</table>
		</div>
	</div>
   
	<div style="width:640px; height:25px; padding-bottom: 10px; padding-left:40px;">
		<img src="<%=G_CON_IMG_BTN_SUB_HANEI%>" alt="反映" id="idGenkaHaneiBtn" class="img_right img_button" onclick="afjInputCheckGenka()"/>
	</div>


	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub
%>