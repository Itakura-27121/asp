<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->	                <% '共通SQL関数 %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->     	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Nippou.asp
'*  機能概要	: 売上ポータルの日報表示を行う
'*  備考		:
'*  更新履歴	: Rev 11.5.6   新規作成 by 鈴木
'*  			: Rev 12.3.27  年月日のプルダウン化 by 吉村
'*              : Rev 21.1.18  No.223 売上モジュールにおける仕入価格表示の改修（s-1097） by 鈴木
'*              : Rev 25.9.2   V2A9-1257 売上ポータルエラー (help-14140) by 堺
'************************************************************************
	'調査ログ出力対象企業CD (help-14140)
	Const STR_LOG_KIGYO_CODE_H14140_1 = "21517803"
	Const STR_LOG_KIGYO_CODE_H14140_2 = "26510783"
	
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim apblnPrevGatsudoFlag	'前の日が前月度フラグ
	Dim apblnNextGatsudoFlag	'次の日が次月度フラグ
	Dim apintPrevShiftDay		'前の日のシフト日数
	Dim apintPrevShiftMonth		'前の日のシフト月数
	Dim apintNextShiftDay		'次の日のシフト日数
	Dim apintNextShiftMonth		'次の日のシフト月数
	Dim apcurYosanMoney			'予算金額
	Dim apcurJissekiMoney		'実績金額
	Dim apintLastDayOfMonth		'当月末日
	Dim apstrDay				'カレンダー用の「日」(シフト日数=99ならば99)
	
	'引継値格納変数
	Dim apstrLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim apstrSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apstrUriageDate			'売上日(yyyy/mm/dd)
	Dim apintKessanDay			'決算日(d)
	Dim apintShiftMonth			'シフト月数
	Dim apintShiftDay			'シフト日数
	Dim apintBunsekiKingaku		'分析金額
	Dim apstrFcMode				'FCモード
	
	'『M_環境設定_売上_日報設定』のデータ保持用配列
	' 列0 : 項目ID
	' 列1 : 表示項目名
	' 列2 : テーブル名
	' 列3 : 項目名
	' 列4 : 比較対象テーブル名
	' 列5 : 比較対象項目名
	' 列6 : 比較対象JOIN条件
	' 列7 : 基準値区分(0:基準無し 1:比率 2:数値)
	' 列8 : 基準値
	' 列9 : 遷移先URL
	Dim apSettingCnt
	Dim apSettingTbl()
	
	'日報表示用データ配列
	' 列0 : 表示項目名
	' 列1 : 表示値
	' 列2 : 赤字フラグ
	' 列3 : リンク先URL
	Dim apDispDataTbl()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd   = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd     = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrUriageDate     = Trim(CStr(Request("hidDefaultDay")))
	apintKessanDay      = CInt(Trim(CStr(Request("hidKessanDay"))))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintShiftDay       = CInt(Trim(CStr(Request("hidShiftDay"))))
	apintBunsekiKingaku = CInt(Trim(CStr(Request("hidBunsekiKingaku"))))
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrUriageDate = Format(DateAdd("m", apintShiftMonth, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apintShiftDay = 99 Then
		apstrDay = "99"
		apintShiftDay = apintLastDayOfMonth - CInt(Right(apstrUriageDate, 2))
	End If
	If apintShiftDay <> 0 Then
		apstrUriageDate = Format(DateAdd("d", apintShiftDay, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apstrDay <> "99" Then
		apstrDay = Right(apstrUriageDate, 2)
	End If
	
	'調査ログ 
	If apstrLogonKigyoCd = STR_LOG_KIGYO_CODE_H14140_1 Or apstrLogonKigyoCd = STR_LOG_KIGYO_CODE_H14140_2 Then
		Call csOutputLogTxt(err.number,"調査用ログ:(meisai_Ajax_Nippou.asp):Session('PROCID')=" & Session("PROCID"), "Debug","taf000")
	End IF
	
	'--------------------------------------------------------
	' 『M_環境設定_売上_日報設定』からデータ取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_環境設定_売上_日報設定.項目ID"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.表示項目名"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.テーブル名"
	'店舗ユーザまたはFCジー機能の場合、かつ「VS_仕入伝票_売上」からの参照の場合は項目名の先頭に「店舗」を付与
	If (Trim(CStr(Session("wk_ComType"))) = "4") Or (CInt(Right(Session("PROCID"),1)) = 1) Then
		xSql = xSql & "     , IsNull(MNT_項目変換_本部項目_店舗項目.店舗項目名, MNT_環境設定_出力可能項目.項目名) AS 項目名"
	Else
		xSql = xSql & "     , MNT_環境設定_出力可能項目.項目名"
	End If
	xSql = xSql & "     , IsNull(MNT_環境設定_出力可能項目.比率比較項目_ﾃｰﾌﾞﾙ名, '')"
	xSql = xSql & "     , IsNull(MNT_環境設定_出力可能項目.比率比較項目_項目名, '')"
	xSql = xSql & "     , IsNull(MNT_環境設定_出力可能項目.比率比較項目_JOIN条件, '')"
	xSql = xSql & "     , CASE WHEN IsNull(MNT_環境設定_出力可能項目.比率比較項目_ﾃｰﾌﾞﾙ名, '') <> ''" '比率比較項目が取得できなければ比率による基準値判断は不能
	xSql = xSql & "            THEN M_環境設定_売上_日報設定.基準値区分"
	xSql = xSql & "            ELSE CASE WHEN M_環境設定_売上_日報設定.基準値区分 = 1"
	xSql = xSql & "                      THEN 0"
	xSql = xSql & "                      ELSE M_環境設定_売上_日報設定.基準値区分"
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 基準値区分"
	xSql = xSql & "     , M_環境設定_売上_日報設定.基準値"
	Select Case apstrFcMode
		Case "1"
			xSql = xSql & "     , IsNull(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_See, '')"
		Case "2"
			xSql = xSql & "     , IsNull(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Sor, '')"
		Case "3"
			xSql = xSql & "     , IsNull(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL_Svr, '')"
		Case Else
			xSql = xSql & "     , IsNull(MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.遷移先URL, '')"
	End Select
	xSql = xSql & "  FROM M_環境設定_売上_日報設定"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MNT_環境設定_出力可能項目"
	xSql = xSql & "    ON M_環境設定_売上_日報設定.項目ID = MNT_環境設定_出力可能項目.項目ID"
	xSql = xSql & "   AND MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MNT_環境設定_ﾎﾟｰﾀﾙ_遷移"
	xSql = xSql & "    ON M_環境設定_売上_日報設定.機能ID = MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.機能ID"
	xSql = xSql & "   AND MNT_環境設定_ﾎﾟｰﾀﾙ_遷移.ｼｽﾃﾑID = " & SYS_PORTAL_ID_URIAGE
	If (Trim(CStr(Session("wk_ComType"))) = "4") Or (CInt(Right(Session("PROCID"),1)) = 1) Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       MNT_項目変換_本部項目_店舗項目 WITH(NOLOCK)"
		xSql = xSql & "    ON MNT_項目変換_本部項目_店舗項目.ﾃｰﾌﾞﾙ名 = MNT_環境設定_出力可能項目.テーブル名"
		xSql = xSql & "   AND MNT_項目変換_本部項目_店舗項目.本部項目名 = MNT_環境設定_出力可能項目.項目名"
	End If
	xSql = xSql & " WHERE M_環境設定_売上_日報設定.企業CD = (SELECT MAX(企業CD) FROM M_環境設定_売上_日報設定 WHERE 企業CD IN (0, " & apstrLogonKigyoCd & "))"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_環境設定_売上_日報設定.表示順"
	xSql = xSql & "     , M_環境設定_売上_日報設定.項目ID"
	Select Case cfMkArraySearchData(xSql, apSettingCnt, apSettingTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			apSettingCnt = "0"
		Case SQL_SUCCESS
			Redim apDispDataTbl(3, UBound(apSettingTbl, 2))
	End Select
	'遷移先URLが現在のデバイスで利用可能かどうかチェック
	If CInt(apSettingCnt) > 0 Then
		For xIdx = 0 To UBound(apSettingTbl, 2)
			xSql = ""
			xSql = xSql & "SELECT TOP 1 *"
			xSql = xSql & "  FROM M_ﾒﾆｭｰ定義"
			xSql = xSql & " WHERE LinkURL Like '%" & Replace(apSettingTbl(9, xIdx), "../", "") & "%'"
			If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				xSql = xSql & "   AND ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
			ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				xSql = xSql & "   AND ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
			Else
				xSql = xSql & "   AND PC起動区分 <> 9"
			End If
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
					Response.End()
				Case SQL_DATA_NONE
					'現在のデバイスでは利用不可
					apSettingTbl(9, xIdx) = ""
				Case SQL_SUCCESS
			End Select
		Next
	End if
	
	
	'--------------------------------------------------------
	' 表示用データ取得(固定出力)
	'--------------------------------------------------------
	'予算金額取得
	apcurYosanMoney = 0
	xSql = ""
	xSql = xSql & "SELECT Sum(IsNull(金額, 0)) AS 予算金額"
	xSql = xSql & "     , COUNT(*) AS 件数"
	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", apstrUriageDate, apstrUriageDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & " WHERE 売上日 = '" & apstrUriageDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			If CCur(xTempTbl(1, 0)) > 0 Then
				apcurYosanMoney = CCur(xTempTbl(0, 0))
			End If
	End Select
	'実績金額取得
	apcurJissekiMoney = 0
	xSql = ""
	Select Case apintBunsekiKingaku
		Case 0 '総売上(税込)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.総売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 実績金額"
		Case 2 '純売上(税込)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.純売上, 0) + IsNull(A_日別売上F.消費税, 0)) AS 実績金額"
		Case 3 '純売上(税抜)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.純売上, 0)) AS 実績金額"
		Case Else '総売上(税抜)
			xSql = xSql & "SELECT Sum(IsNull(A_日別売上F.総売上, 0)) AS 実績金額"
	End Select
	xSql = xSql & "     , COUNT(*) AS 件数"
	xSql = xSql & "  FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apstrUriageDate, apstrUriageDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True)
	xSql = xSql & " WHERE 売上日 = '" & apstrUriageDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			If CCur(xTempTbl(1, 0)) > 0 Then
				apcurJissekiMoney = CCur(xTempTbl(0, 0))
			End If
	End Select
	
	
	'--------------------------------------------------------
	' 表示用データ取得(ユーザ設定)
	'--------------------------------------------------------
	If CInt(apSettingCnt) > 0 Then
		For xIdx = 0 To UBound(apSettingTbl, 2)
			xSql = ""
			If (apSettingTbl(7, xIdx) = "1") Then
				'比較項目が有る場合
				xSql = xSql & "SELECT IsNull(Sum(IsNull(__JISSEEKI_TBL_ALIAS__." & apSettingTbl(3, xIdx) & ", 0)), 0) AS 実績数"
				xSql = xSql & "     , IsNull(Sum(IsNull(__HIKAKU_TBL_ALIAS__." & apSettingTbl(5, xIdx) & ", 0)), 0) AS 比較数"
				xSql = xSql & "  FROM __JISSEEKI_TBL__"
				xSql = xSql & "  FULL JOIN"
				xSql = xSql & "       __HIKAKU_TBL__"
				xSql = xSql & "       " & apSettingTbl(6, xIdx)	'← JOIN条件
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv)
				xSql = xSql & "       ) WK_選択店舗"
				xSql = xSql & "    ON IsNull(__JISSEEKI_TBL_ALIAS__.企業CD, __HIKAKU_TBL_ALIAS__.企業CD) = WK_選択店舗.企業CD"
				xSql = xSql & "   AND IsNull(__JISSEEKI_TBL_ALIAS__.店舗CD, __HIKAKU_TBL_ALIAS__.店舗CD) = WK_選択店舗.店舗CD"
				xSql = xSql & " WHERE IsNull(__JISSEEKI_TBL_ALIAS__.売上日, __HIKAKU_TBL_ALIAS__.売上日) = '" & apstrUriageDate & "'"
			Else
				'比較項目が無い場合
				If (InStr(apSettingTbl(1, xIdx), "率") > 0) Or (InStr(apSettingTbl(1, xIdx), "比") > 0) Then
					'比率項目の場合
					xSql = xSql & "SELECT CASE WHEN IsNull(Sum(IsNull(__JISSEEKI_TBL_ALIAS__." & apSettingTbl(3, xIdx) & "_分母, 0)), 0) = 0 "
					xSql = xSql & "            THEN 0"
					xSql = xSql & "            ELSE (IsNull(Sum(IsNull(__JISSEEKI_TBL_ALIAS__." & apSettingTbl(3, xIdx) & "_分子, 0)), 0) / IsNull(Sum(IsNull(__JISSEEKI_TBL_ALIAS__." & apSettingTbl(3, xIdx) & "_分母, 0)), 0))"
					xSql = xSql & "        END * 100 AS 実績数"
				Else
					'比率項目以外(金額項目)の場合
					xSql = xSql & "SELECT IsNull(Sum(IsNull(__JISSEEKI_TBL_ALIAS__." & apSettingTbl(3, xIdx) & ", 0)), 0) AS 実績数"
				End If
				xSql = xSql & "  FROM __JISSEEKI_TBL__"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv)
				xSql = xSql & "       ) WK_選択店舗"
				xSql = xSql & "    ON __JISSEEKI_TBL_ALIAS__.企業CD = WK_選択店舗.企業CD"
				xSql = xSql & "   AND __JISSEEKI_TBL_ALIAS__.店舗CD = WK_選択店舗.店舗CD"
				xSql = xSql & " WHERE __JISSEEKI_TBL_ALIAS__.売上日 = '" & apstrUriageDate & "'"
			End If
			'テーブル名を置換
			xSql = Replace(xSql, "__JISSEEKI_TBL__", cfGetJissekiDataSubQuery(apSettingTbl(2, xIdx), apstrUriageDate, apstrUriageDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True))
			xSql = Replace(xSql, "__HIKAKU_TBL__"  , cfGetJissekiDataSubQuery(apSettingTbl(4, xIdx), apstrUriageDate, apstrUriageDate, apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv, "", True))
			xSql = Replace(xSql, "__JISSEEKI_TBL_ALIAS__", apSettingTbl(2, xIdx))
			xSql = Replace(xSql, "__HIKAKU_TBL_ALIAS__", apSettingTbl(4, xIdx))
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
					Response.End()
				Case SQL_DATA_NONE
					apDispDataTbl(0, xIdx) = apSettingTbl(1, xIdx)
					apDispDataTbl(1, xIdx) = "0"
					apDispDataTbl(2, xIdx) = "0"
					apDispDataTbl(3, xIdx) = apSettingTbl(9, xIdx)
				Case SQL_SUCCESS
					apDispDataTbl(0, xIdx) = apSettingTbl(1, xIdx)
					apDispDataTbl(1, xIdx) = xTempTbl(0, 0)
					apDispDataTbl(2, xIdx) = "0"
					Select Case apSettingTbl(7, xIdx)
						Case "1" '比率
							If CCur(xTempTbl(1, 0)) <> 0 Then
								If ((CCur(xTempTbl(0, 0))/CCur(xTempTbl(1, 0)))*100) < CCur(apSettingTbl(8, xIdx)) Then
									apDispDataTbl(2, xIdx) = "1"
								End If
							End If
						Case "2" '数値
							If CCur(xTempTbl(0, 0)) < CCur(apSettingTbl(8, xIdx)) Then
								apDispDataTbl(2, xIdx) = "1"
							End If
					End Select
					apDispDataTbl(3, xIdx) = apSettingTbl(9, xIdx)
			End Select
			
		Next
	End If
	
	'--------------------------------------------------------
	' 日付移動により月度が変わるか判断
	'--------------------------------------------------------
	Dim xintNowDay
	Dim xintLastDay
	xintNowDay = CInt(Right(apstrUriageDate, 2))
	If apintKessanDay = 99 Then
		'当月の末日を取得
		xintLastDay = CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
	Else
		xintLastDay = apintKessanDay
	End If
	'画面制御変数の初期化
	apblnPrevGatsudoFlag = False
	apblnNextGatsudoFlag = False
	apintPrevShiftDay    = apintShiftDay-1
	apintPrevShiftMonth  = apintShiftMonth
	apintNextShiftDay    = apintShiftDay+1
	apintNextShiftMonth  = apintShiftMonth
	'次の日が次月度に含まれる場合
	If (xintNowDay = xintLastDay) Then
		apblnNextGatsudoFlag = True
		If apintKessanDay = 99 Then
			apintNextShiftDay = apintNextShiftDay - xintLastDay
		Else
			apintNextShiftDay = apintNextShiftDay - CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
		End If
		apintNextShiftMonth  = apintNextShiftMonth + 1
	End If
	'前の日が前月度に含まれる場合
	If (apintKessanDay = 99 And xintNowDay = 1) Or ((xintLastDay + 1) = xintNowDay) Then
		apblnPrevGatsudoFlag = True
		apintPrevShiftDay    = apintPrevShiftDay + CInt(Right(Format(DateAdd("d", -1, Left(apstrUriageDate, 7) & "/01"), "yyyy/mm/dd"), 2))
		apintPrevShiftMonth  = apintPrevShiftMonth - 1
	End If
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<table class="tbl_radius tbl_border">
<%'****** 日報ヘッダ ******%>
<tr>
	<td colspan="2" id="idNippouHeader" nowrap>
		<img src="../taf000/images/arrow_left.gif" class="ShiftButtonPrev img_button" alt="前の日へ" WIDTH="26" HEIGHT="25">
		<img src="../taf000/images/arrow_right.gif" class="ShiftButtonNext img_button" alt="次の日へ" WIDTH="26" HEIGHT="25">
		<select id="idNippouHeaderY" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
			<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrUriageDate, 4), NULL) %>
		</select>/<select id="idNippouHeaderM" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
			<% Call csMakeNumberList(1, 12, 2, Mid(apstrUriageDate, 6, 2), NULL) %>
		</select>/<select id="idNippouHeaderD" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
			<% Call csMakeNumberList(1, apintLastDayOfMonth, 2, apstrDay, NULL) %>
			<%
			If apstrDay = "99" Then
				Response.Write "<option value=""99"" selected>末日</option>" & vbCrLf
			Else
				Response.Write "<option value=""99"">末日</option>" & vbCrLf
			End If
			%>
		</select>日報
	</td>
</tr>
<input type="hidden" id="hidNippouHeaderShiftMonth" value="<%= apintShiftMonth%>">
<input type="hidden" id="hidNippouHeaderPrevShiftMonth" value="<%= apintPrevShiftMonth%>">
<input type="hidden" id="hidNippouHeaderNextShiftMonth" value="<%= apintNextShiftMonth%>">
<input type="hidden" id="hidNippouHeaderPrevShiftDay"   value="<%= apintPrevShiftDay%>">
<input type="hidden" id="hidNippouHeaderNextShiftDay"   value="<%= apintNextShiftDay%>">
<input type="hidden" id="hidNippouHeaderPrevGatsudoFlg" value="<%= cfIIf(apblnPrevGatsudoFlag, "true", "false")%>">
<input type="hidden" id="hidNippouHeaderNextGatsudoFlg" value="<%= cfIIf(apblnNextGatsudoFlag, "true", "false")%>">
<%'****** 固定表示項目 ******%>
<%If apcurYosanMoney <> 0 Then%>
<tr>
	<td class="cell_header NippouHeaderCell">
		未達成金額
	</td>
	<td class="cell_field NippouFieldCell">
		<%= FormatNumber((apcurYosanMoney - apcurJissekiMoney), 0)%>
	</td>
</tr>
<tr>
	<td class="cell_header NippouHeaderCell">
		達成率
	</td>
	<td class="cell_field NippouFieldCell">
		<%= FormatNumber((apcurJissekiMoney / apcurYosanMoney)*100, 2)%>％
	</td>
</tr>
<%End If%>
<%'****** ユーザ設定項目 ******%>
<%If CInt(apSettingCnt) > 0 Then%>
<%For xIdx = 0 To UBound(apDispDataTbl, 2)%>
<tr>
	<td class="cell_header NippouHeaderCell">
		<%
		If apDispDataTbl(3, xIdx) = "" Then
			Response.Write(apDispDataTbl(0, xIdx))
		Else%>
			<span class="forLinkText NippouLink" id="hidNippouLink_<%= xIdx%>">
				<%= apDispDataTbl(0, xIdx)%>
			</span>
			<Input type="hidden" id="hidNippouLinkUrl_<%= xIdx%>" value="<%= apDispDataTbl(3, xIdx)%>">
		<%End If%>
	</td>
	<td class="cell_field NippouFieldCell">
		<%If apDispDataTbl(2, xIdx) = "1" Then%>
		<span class="SpanKijyunOut"><%= FormatNumber(apDispDataTbl(1, xIdx), 0)%></span>
		<%Else%>
		<%If (InStr(apDispDataTbl(0, xIdx), "率") > 0) Or (InStr(apDispDataTbl(0, xIdx), "比") > 0) Then%>
		<%'比率項目の場合%>
		<span><%= FormatNumber(apDispDataTbl(1, xIdx), 2)%>%</span>
		<%Else%>
		<span><%= FormatNumber(apDispDataTbl(1, xIdx), 0)%></span>
		<%End If%>
		
		<%End If%>
	</td>
</tr>
<%Next%>
<%End If%>
</table>
<Input type="hidden" id="idHidNippouDate" value="<%= apstrUriageDate%>">

