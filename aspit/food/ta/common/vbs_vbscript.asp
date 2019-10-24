<!-- vbs_vbscript.asp -->
<%
'************************************************************************
'*  モジュール名	: vbScript汎用関数
'*  機能概要		: 
'*  備考			: 
'*  更新履歴		: Rev 12.4.16  cfGetArchievementRatioByWeekday作成 by 池松
'*                  : Rev 18.8.21 cfGetArchievementRatioByWeekdayに引数追加 by 川村
'************************************************************************
%>

<%
Function cfGetArchievementRatioByWeekday(xKigyoCd, xTenpoCd, xAnalyzeItem, xDateF, xDateT, xHolidaySaleIncludeFlg, ByRef xArrResult)
'************************************************************************
'*  関数名　　: Function cfGetArchievementRatioByWeekday() 
'*  機能概要　: 曜日別達成率を取得する
'*  引数      : xKigyoCd                : 企業CD
'*			  : xTenpoCd                : 店舗CD
'*			  : xAnalyzeItem            : 分析金額【0:総売上+消費税 / 1:総売上 / 2:純売上+消費税 / 3:純売上】
'*			  : xDateF                  : 予測期間開始日
'*			  : xDateT                  : 予測期間終了日
'*            : xHolidaySaleIncludeFlg  : 祝日売上取得ﾌﾗｸﾞ【1：含める 0：含めない】
'*			  : xArrResult              : 曜日別達成率
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　: 戻り値の配列内容は以下の通りとする【曜日別達成率(売上実績 / 売上予算)】
'*			  : xArrResult(0)  : 日曜日
'*			  : xArrResult(1)  : 月曜日
'*			  : xArrResult(2)  : 火曜日
'*			  : xArrResult(3)  : 水曜日
'*			  : xArrResult(4)  : 木曜日
'*			  : xArrResult(5)  : 金曜日
'*			  : xArrResult(6)  : 土曜日
'*  更新履歴　: Rev 12.4.16 新規作成  by 池松
'*            : Rev 18.8.21 引数に祝日売上取得ﾌﾗｸﾞ【1：含める 0：含めない】の追加 by 川村
'************************************************************************
Dim xSql	'SQL文
Dim xCnt	'ﾃﾞｰﾀ取得件数
Dim xArr()	'取得ﾃﾞｰﾀ配列
Dim xIdx	'処理用ｶｳﾝﾀ
Dim xIdx2
Dim xColNm  '取得対象ｶﾗﾑ名
	
	'戻り値初期化
	cfGetArchievementRatioByWeekday = False
	
	'曜日別達成率保存用配列の初期化
	ReDim xArrResult(6)
	
	'配列初期化
	For xIdx = 0 To Ubound(xArrResult)
		xArrResult(xIdx) = 0
	Next

	'カラム名設定
	'分析金額項目により、取得対象カラム名を設定(売上実績)
	Select Case CStr(xAnalyzeItem)
		Case "0" '総売上(税込)
			xColNm = "総売上 + 消費税"
		Case "1" '総売上(税抜)
			xColNm = "総売上"
		Case "2" '純売上(税込)
			xColNm = "純売上 + 消費税"
		Case "3" '純売上(税抜)
			xColNm = "純売上"
	End Select
	
	'売上実績、売上予算の取得
	xSql =        " SELECT "
    xSql = xSql & "   MAIN.企業CD "
    xSql = xSql & "  ,MAIN.店舗CD "
    xSql = xSql & "  ,CASE MAIN.祝日祝前日区分 "
    xSql = xSql & "     WHEN 0 THEN MAIN.曜日区分 "
    xSql = xSql & "     WHEN 1 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "     WHEN 2 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝前日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝前日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "     WHEN 3 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝日かつ祝前日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝日かつ祝前日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "   END 集計曜日区分 "
    xSql = xSql & "  ,SUM(ISNULL(A_日別売上予算F.金額, 0)) AS 曜日別予算合計 "
    xSql = xSql & "  ,SUM(ISNULL(A_日別売上F.実績金額, 0)) AS 曜日別実績合計 "
    xSql = xSql & " FROM "
    xSql = xSql & " ( SELECT "
    xSql = xSql & "     " & xKigyoCd & " AS 企業CD "
    xSql = xSql & "    ," & xTenpoCd & " AS 店舗CD "
    xSql = xSql & "    ,年月日 "
    xSql = xSql & "    ,曜日区分 "
    xSql = xSql & "    ,祝日祝前日区分 "
    xSql = xSql & "   FROM Z_年月日 "
    xSql = xSql & " ) MAIN "
    xSql = xSql & " LEFT JOIN A_日別売上予算F "
    xSql = xSql & "   ON MAIN.企業CD = A_日別売上予算F.企業CD "
    xSql = xSql & "   AND MAIN.店舗CD = A_日別売上予算F.店舗CD "
    xSql = xSql & "   AND MAIN.年月日 = A_日別売上予算F.売上日 "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( SELECT "
    xSql = xSql & "     企業CD "
    xSql = xSql & "    ,店舗CD "
    xSql = xSql & "    ,売上日 "
    xSql = xSql & "    ," & xColNm & " as 実績金額 "
    xSql = xSql & "   FROM A_日別売上F "
    xSql = xSql & " ) A_日別売上F "
    xSql = xSql & "   ON MAIN.企業CD = A_日別売上F.企業CD "
    xSql = xSql & "   AND MAIN.店舗CD = A_日別売上F.店舗CD "
    xSql = xSql & "   AND MAIN.年月日 = A_日別売上F.売上日 "
    xSql = xSql & " LEFT JOIN M_環境設定_売上_基本設定 "
    xSql = xSql & "   ON MAIN.企業CD = M_環境設定_売上_基本設定.企業CD "
    xSql = xSql & " WHERE MAIN.年月日 >= '" & xDateF & "' "
    xSql = xSql & "   AND MAIN.年月日 <= '" & xDateT & "' "

    '祝日の売上を予測期間に含めないとき
    If xHolidaySaleIncludeFlg = 0 Then
        xSql = xSql & " AND MAIN.祝日祝前日区分 <> 1 "
        xSql = xSql & " AND NOT(ISNULL(M_環境設定_売上_基本設定.祝日かつ祝前日取扱区分, 1) = 1 AND MAIN.祝日祝前日区分 = 3)"
    End If

    xSql = xSql & " GROUP BY "
    xSql = xSql & "   MAIN.企業CD "
    xSql = xSql & "  ,MAIN.店舗CD "
    xSql = xSql & "  ,CASE MAIN.祝日祝前日区分 "
    xSql = xSql & "     WHEN 0 THEN MAIN.曜日区分 "
    xSql = xSql & "     WHEN 1 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "     WHEN 2 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝前日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝前日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "     WHEN 3 THEN ( "
    xSql = xSql & "       CASE "
    xSql = xSql & "         WHEN ISNULL(M_環境設定_売上_基本設定.祝日かつ祝前日売上分析曜日区分, 0) > 0 "
    xSql = xSql & "         THEN ISNULL(M_環境設定_売上_基本設定.祝日かつ祝前日売上分析曜日区分, 0) "
    xSql = xSql & "         ELSE MAIN.曜日区分 "
    xSql = xSql & "       END) "
    xSql = xSql & "   END "
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArr,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"cfGetArchievementRatioByWeekday(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'データ無し(達成率は全て0)
			cfGetArchievementRatioByWeekday = True
			Exit Function
	End Select
	
	'データが存在する場合、各曜日の達成率を配列に設定する
	For xIdx = 0 To Ubound(xArr, 2)
		For xIdx2 = 0 To Ubound(xArrResult)
			If CStr(xArr(2, xIdx)) = CStr(xIdx2 + 1) Then
				If CCur(xArr(3, xIdx)) <> 0 Then
					'売上予算が0の場合は曜日別達成率も0
					xArrResult(xIdx2) = cfRoundFormatNumber(CCur(xArr(4, xIdx)) / CCur(xArr(3, xIdx)), 3)
					Exit For
				End If
			End If
		Next
	Next

	'戻り値設定
	cfGetArchievementRatioByWeekday = True
End Function
%>