<!-- configWarning.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<%

'************************************************************************
'*  ファイル名	: configWarning.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告設定））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 14.11.28 勤怠シフト４次対応 by 藤本
'*          	: Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*              : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'************************************************************************

'■定数宣言
Const P_CON_WARNING_MAX = 17

'■変数宣言
'テーブル『M_企業変形』の配列
'  列0 : 変形労働
'  列1 : 年初日
'  列2 : 月初日
'  列3 : 週初曜日
'  列4 : 警告使用開始日
'  列5 : 勤怠実績チェック
'  列6 : シフトチェック
'  列7 : 基本チェック
'  列8 : 個別時間チェック
'  列9 : 留学生管理区分
'  列10: 労基限度設定区分
'  列11: 警告設定日数_パスポート
'  列12: 警告設定日数_ビザ
'  列13: 警告設定日数_在留期間
'  列14: 企業変形詳細ﾊﾟﾀｰﾝ件数
'  列15: 人件費警告金額_交通費
'  列16: 人件費警告金額_ｶｳﾝﾄ金額
'  列17: 日毎労働時間チェック区分
Const P_CON_WARNING_DAY_PASSPORT		= 11
Const P_CON_WARNING_DAY_VISA			= 12
Const P_CON_WARNING_DAY_ZAIRYU			= 13
Const P_CON_KIGYO_HENKEI_PATTERN_CNT	= 14
Const P_CON_WARNING_KINGAKU_KOUTUHI		= 15
Const P_CON_WARNING_KINGAKU_COUNT		= 16
Const P_CON_PER_DAY_WORKTIME_CHECK_KUBUN = 17

Dim apintWarningCnt
Dim aparrWarningTbl()
	
'テーブル『M_企業変形』の配列
'  列0 : 企業CD
'  列1 : 企業略称
'  列2 : 店舗CD
'  列3 : 店舗名称
'  列4 : 送信先ｱﾄﾞﾚｽ
Dim apintWarningMailSendCnt
Dim aparrWarningMailSendTbl()

'テーブル『M_警告カテゴリ設定』の配列
'  列0 : カテゴリCD
'  列1 : カテゴリ名称
'  列2 : カテゴリ詳細区分
'  列3 : 法令警告件数
'  列4 : 警告フラグ
'  列5 : 警告メール送信フラグ
Const P_CON_CATEGORY_CD			= 0
Const P_CON_CATEGORY_TITLE		= 1
Const P_CON_CATEGORY_SYOSAI_KBN = 2
Const P_CON_HOUREI_WARNING_CNT	= 3
Const P_CON_CATEGORY_SYOSAI_CNT	= 4
Const P_CON_WARNING_FLG			= 5
Const P_CON_WARNING_MAIL_FLG	= 6
Dim apintWarningCategoryCnt
Dim aparrWarningCategoryTbl()

Dim apintHoureiTitleRowSpan		'タイトル【法令】のRowSpan

%>

<%
Function afGetWarningSettingData()
'************************************************************************
'*  関数名　　: Function afGetWarningSettingData() 
'*  機能概要　: 警告設定データを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*			  : Rev 14.11.28 勤怠シフト４次対応 by 藤本
'*            : Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*            : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp
Dim xKigyoCD		'-- 引継ぎ企業CD
Dim xSelKigyoCD
Dim xDate

	afGetWarningSettingData = False
	
	xKigyoCD = clng(Trim(CStr(Session("Wk_ComCd"))))
	
	'---------------------------
	' 『M_企業変形』を取得
	'---------------------------
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "       変形労働"
	xSql = xSql & "     , 年初日"
	xSql = xSql & "     , 月初日"
	xSql = xSql & "     , 週初曜日"
	xSql = xSql & "     , 警告使用開始日"
	xSql = xSql & "     , 勤怠チェック"
	xSql = xSql & "     , シフトチェック"
	xSql = xSql & "     , 共通チェック"
	xSql = xSql & "     , 労働時間チェック"
	xSql = xSql & "     , 留学生管理区分"
	xSql = xSql & "     , 労基限度設定区分 "
	xSql = xSql & "     , 警告設定日数_パスポート "
	xSql = xSql & "     , 警告設定日数_ビザ "
	xSql = xSql & "     , 警告設定日数_在留期間 "
	xSql = xSql & "     , 企業変形詳細ﾊﾟﾀｰﾝ件数.件数 "
	xSql = xSql & "     , 人件費警告金額_交通費 "
	xSql = xSql & "     , 人件費警告金額_ｶｳﾝﾄ金額 "
	xSql = xSql & "     , 日毎労働時間チェック区分 "
	xSql = xSql & " FROM"
	xSql = xSql & "		M_企業変形"
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "     SELECT "
	xSql = xSql & "       企業CD,COUNT(*) AS 件数 "
	xSql = xSql & "     FROM"
	xSql = xSql & "       M_企業変形詳細ﾊﾟﾀｰﾝ "
	xSql = xSql & "     GROUP BY 企業CD "
	xSql = xSql & "   ) 企業変形詳細ﾊﾟﾀｰﾝ件数  "
	xSql = xSql & "  ON M_企業変形.企業CD = 企業変形詳細ﾊﾟﾀｰﾝ件数.企業CD "
	xSql = xSql & " WHERE"
	xSql = xSql & "	M_企業変形.企業CD = " & xKigyoCD
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintWarningCnt, aparrWarningTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetWarningSettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		'-- デフォルト値を配列格納
		redim preserve aparrWarningTbl(P_CON_WARNING_MAX, 0)

		for xIdx = 0 to P_CON_WARNING_MAX
			
			select case xIdx
			case 1
				aparrWarningTbl(xIdx, 0) = Right(apstrNendoStartDay, 5)
			case 2
				if Day(apstrNendoStartDay) < 27 then
					aparrWarningTbl(xIdx, 0) = cfZeroFmt(Day(apstrNendoStartDay), 2)
				else
					'-- 日付が27日以降でれば翌月の1日を「年初日」「月初日」にセット
					xDate = Left(Dateadd("m", 1, apstrNendoStartDay), 7) & "/01"
					
					aparrWarningTbl(1, 0)		= Right(xDate, 5)
					aparrWarningTbl(xIdx, 0)	= cfZeroFmt(Day(xDate), 2)
				end if
			case 3
				'-- M_企業の週初曜日を取得
				xSql = "SELECT 週初曜日 FROM M_企業 WHERE 企業CD = " & xKigyoCD
				select case cfGetSearchData(xSql,xTemp,false)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetWarningSettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
					apintPortal_ErrorCd = 99
					Exit Function
				end select

				aparrWarningTbl(xIdx, 0) = cint(xTemp) - 1
			case 4
				aparrWarningTbl(xIdx, 0) = Dateadd("d", 1, cfSetDatetime())
			case P_CON_WARNING_KINGAKU_KOUTUHI, P_CON_WARNING_KINGAKU_COUNT
				'人件費警告金額_交通費, 人件費警告金額_ｶｳﾝﾄ金額
				aparrWarningTbl(xIdx, 0) = 1
			case else
				aparrWarningTbl(xIdx, 0) = 0
			end select
		next
	End Select


	'---------------------------
	' メールアドレス等を取得
	'---------------------------
	if apintPortal_FcMode = 1 then 
		xSelKigyoCD = 0
	else
		xSelKigyoCD = xKigyoCD
	end if

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		  対象店舗TBL.企業CD"
	xSql = xSql & "		, 対象店舗TBL.企業略称"
	xSql = xSql & "		, 対象店舗TBL.店舗CD"
	xSql = xSql & "		, 対象店舗TBL.店舗名称"
	xSql = xSql & "		, ISNULL(ﾒｰﾙｱﾄﾞﾚｽ設定TBL.送信先ｱﾄﾞﾚｽ, '')"
	'-- FROM
	xSql = xSql & " FROM"
	'-- 店舗ﾃﾞｰﾀ
	xSql = xSql &	" ("
	xSql = xSql &	"  SELECT M_店舗.企業CD"
	xSql = xSql &	"		, M_企業.企業略称"
	xSql = xSql &	"		, M_店舗.店舗CD"
	xSql = xSql &	"		, 店舗名称"
	xSql = xSql &	"		, M_店舗.企業CD 表示順"
	xSql = xSql &	"  FROM M_店舗"
	'-- 閉店店舗対応
	xSql = xSql &	"  INNER JOIN"
	xSql = xSql &	"       (" & cfGetSelectedTenpoSubQuery(apintPortal_FcMode, apstrPortal_LogonKigyoCD, apstrPortal_UserID, 2, apstrMeisai_KitenDay, xSelKigyoCD, 0)
	xSql = xSql &	"       ) WK_企業"
	xSql = xSql &	"    ON M_店舗.企業CD = WK_企業.企業CD"
	xSql = xSql &	"   AND M_店舗.店舗CD = WK_企業.店舗CD"
	xSql = xSql &	"  LEFT JOIN"
	xSql = xSql &	"		M_企業"
	xSql = xSql &	"    ON M_店舗.企業CD = M_企業.企業CD"
	if apintPortal_FcMode = 2 then
		xSql = xSql & " WHERE M_店舗.企業CD = " & xKigyoCD
	end if
	xSql = xSql &	"  UNION"
	xSql = xSql &	"  SELECT"
	xSql = xSql &	"		" & xKigyoCD & " 企業CD, '本部一括受け' 企業略称"
	xSql = xSql &	"		, 0 店舗CD, '本部一括受け' 店舗名称, 0 表示順"
	xSql = xSql &	"  FROM	M_企業"
	xSql = xSql &	" ) AS 対象店舗TBL"
	'-- JOIN
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			 企業CD"
	xSql = xSql & "			,店舗CD"
	xSql = xSql & "			,送信先ｱﾄﾞﾚｽ"
	xSql = xSql & "		FROM"
	xSql = xSql & "			M_環境設定_勤怠_ﾒｰﾙ送信設定"
	xSql = xSql & " ) ﾒｰﾙｱﾄﾞﾚｽ設定TBL"
	xSql = xSql & "	ON"
	xSql = xSql & "		ﾒｰﾙｱﾄﾞﾚｽ設定TBL.企業CD = 対象店舗TBL.企業CD"
	xSql = xSql & " AND ﾒｰﾙｱﾄﾞﾚｽ設定TBL.店舗CD = 対象店舗TBL.店舗CD"	

	'-- ORDER BY
	xSql = xSql & " ORDER BY"
	xSql = xSql & "		対象店舗TBL.表示順"
	xSql = xSql & "		,対象店舗TBL.店舗CD"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintWarningMailSendCnt, aparrWarningMailSendTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetWarningSettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	End Select
	
	
	'---------------------------
	' 『M_警告カテゴリ設定』(Left Join)『MNT_警告カテゴリ』を取得
	'---------------------------
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   MNT_警告カテゴリ.カテゴリCD "
	xSql = xSql & "   , MNT_警告カテゴリ.カテゴリ名称 AS タイトル "
	xSql = xSql & "   , MNT_警告カテゴリ.カテゴリ詳細区分 "
	xSql = xSql & "   , ( "
	xSql = xSql & "     SELECT "
	xSql = xSql & "       COUNT(*) "
	xSql = xSql & "     FROM"
	xSql = xSql & "       MNT_警告カテゴリ  "
	xSql = xSql & "     WHERE "
	xSql = xSql & "       法令フラグ = 1 "
	xSql = xSql & "   ) AS 法令警告件数 "
	xSql = xSql & "   , ( "
	xSql = xSql & "     SELECT "
	xSql = xSql & "       COUNT(*) "
	xSql = xSql & "     FROM"
	xSql = xSql & "       MNT_警告カテゴリ  "
	xSql = xSql & "     WHERE "
	xSql = xSql & "       MNT_警告カテゴリ.カテゴリ詳細区分 <> 0 "
	xSql = xSql & "   ) AS 詳細区分表示件数 "
	xSql = xSql & "   , ISNULL(M_警告カテゴリ設定.警告フラグ, CASE WHEN MNT_警告カテゴリ.カテゴリCD IN ( 13 , 14 ) THEN 'False' ELSE 'True' END) "
	xSql = xSql & "   , ISNULL(M_警告カテゴリ設定.警告メール送信フラグ, CASE WHEN MNT_警告カテゴリ.カテゴリCD IN ( 13 , 14 ) THEN 'False' ELSE 'True' END) "
	xSql = xSql & " FROM"
	xSql = xSql & "   MNT_警告カテゴリ "
	xSql = xSql & "   LEFT JOIN M_警告カテゴリ設定 "
	xSql = xSql & "     ON MNT_警告カテゴリ.カテゴリCD = M_警告カテゴリ設定.カテゴリCD "
	xSql = xSql & "    AND 企業CD = " & Session ("Wk_ComCd") 
	xSql = xSql & " ORDER BY "
	xSql = xSql & "   法令フラグ DESC "
	xSql = xSql & "   , 表示順 "
	xSql = xSql & "   , MNT_警告カテゴリ.カテゴリCD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintWarningCategoryCnt, aparrWarningCategoryTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetWarningSettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintHoureiTitleRowSpan = 0
	Case Else
		'法令タイトルのRowSpan値を計算
		apintHoureiTitleRowSpan = CDbl(aparrWarningCategoryTbl(P_CON_HOUREI_WARNING_CNT,0))
		For xIdx = 0 to CDbl(aparrWarningCategoryTbl(P_CON_HOUREI_WARNING_CNT,0)) - 1
			If( CDbl(aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_KBN,xIdx)) = 1 )Then
				apintHoureiTitleRowSpan = apintHoureiTitleRowSpan + 4
			End If
		Next
	End Select

	'正常終了
	afGetWarningSettingData = True
	
End Function
%>


<%
Function afRegistSettingWarningData()
'************************************************************************
'*  関数名　　: Function afRegistSettingWarningData() 
'*  機能概要　: 環境設定を登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*			  : Rev 14.11.28 勤怠シフト４次対応 by 藤本
'*            : Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*            : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'************************************************************************
Dim xIdx
Dim xSql
Dim xKigyoCD
Dim xKigyoCDCsv
Dim xTenpoCDCsv
Dim xMailAddressCsv
Dim xMailDataCnt
Dim xDate
Dim xStrCategoryCdList
	
On Error Resume Next
	
	afRegistSettingWarningData = False
	
	xKigyoCD		= clng(Trim(CStr(Session("Wk_ComCd"))))
	xKigyoCDCsv		= split(Trim(CStr(Request("hidMailKigyo"))), ",")
	xTenpoCDCsv		= split(Trim(CStr(Request("hidMailTenpo"))), ",")
	xMailAddressCsv	= split(Trim(CStr(Request("txtMailSendAddress"))), ",")
	xMailDataCnt	= Trim(CStr(Request("hidMailDataCnt")))
	xDate			= cfSetDatetime()
	xStrCategoryCdList = split(Trim(CStr(Request("hidStrCategoryCdList"))), ",")
	
	'トランザクション開始
	objConn.begintrans
	
	'--------------------------------------------------------
	' 『M_企業変形』の登録
	'--------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_企業変形"
	xSql = xSql & " WHERE"
	xSql = xSql & "		企業CD = " & xKigyoCD

	'SQL実行
	objConn.execute xSql 
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	'**** INSERT ****
	xSql = ""
	xSql = xSql & "INSERT INTO M_企業変形"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 変形労働"
	xSql = xSql & "     , 年初日"
	xSql = xSql & "     , 月初日"
	xSql = xSql & "     , 週初曜日"
	xSql = xSql & "     , 警告使用開始日"
	xSql = xSql & "     , 勤怠チェック"
	xSql = xSql & "     , シフトチェック"
	xSql = xSql & "     , 共通チェック"
	xSql = xSql & "     , 労働時間チェック"
	xSql = xSql & "     , 留学生管理区分"
	xSql = xSql & "     , 労基限度設定区分 "
	xSql = xSql & "     , 警告設定日数_パスポート "
	xSql = xSql & "     , 警告設定日数_ビザ "
	xSql = xSql & "     , 警告設定日数_在留期間 "
	xSql = xSql & "     , 人件費警告金額_交通費 "
	xSql = xSql & "     , 人件費警告金額_ｶｳﾝﾄ金額 "
	xSql = xSql & "     , 日毎労働時間チェック区分 "
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "     " & xKigyoCD
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoHenkeiWork")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYear_Month"))) & "'"
	xSql = xSql & "     ,  " & cint(Trim(CStr(Request("selMonth_Day"))))
	xSql = xSql & "     ,  " & Trim(CStr(Request("selWeek_WeekDay")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidWarnStartDate"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoKintaiCheck")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoShiftCheck")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoBaseCheck")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoTimeCheck")))
	xSql = xSql & "     ,  " & cint(Trim(CStr(Request("hidFSKanriKbn"))))
	xSql = xSql & "     ,  " & cint(Trim(CStr(Request("rdoRoukiGendoSetteiKbn"))))
	xSql = xSql & "     ,  " & cfNullToDefault(Request("GaikokujinYukokigen_passport"),0)
	xSql = xSql & "     ,  " & cfNullToDefault(Request("GaikokujinYukokigen_visa"),0)
	xSql = xSql & "     ,  " & cfNullToDefault(Request("GaikokujinYukokigen_zairyu"),0)
	xSql = xSql & "     ,  " & cfiif( CStr(Request("JinkenhiKeikoku_Koutuhi")) = "on" , 1 , 0 )
	xSql = xSql & "     ,  " & cfiif( CStr(Request("JinkenhiKeikoku_Count")) = "on" , 1 , 0 )
	xSql = xSql & "     ,  " & Trim(CStr(Request("rdoPerDayWorkTimeCheckKubun")))
	xSql = xSql & "     , '" & apstrPortal_UserID & "'"
	xSql = xSql & "     , '" & xDate & "'"
	xSql = xSql & ")"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If


	'---------------------------------------------------------
	' 『M_環境設定_勤怠_ﾒｰﾙ送信設定』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_環境設定_勤怠_ﾒｰﾙ送信設定"
	xSql = xSql & " WHERE "
	For xIdx = 0 To cint(Trim(CStr(Request("hidMailDataCnt"))))
		if xIdx > 0 then
			xSql = xSql & "	OR "
		end if
		xSql = xSql & "		   (企業CD = " & Trim(CStr(xKigyoCDCsv(xIdx)))
		xSql = xSql & "		AND 店舗CD = " & Trim(CStr(xTenpoCDCsv(xIdx))) & ")"
	Next
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If

	'**** INSERT ****
	For xIdx = 0 To cint(Trim(CStr(Request("hidMailDataCnt"))))
		
		'-- 入力なしは登録しない
		if Trim(CStr(xMailAddressCsv(xIdx))) <> "" then
			xSql = ""
			xSql = xSql & "INSERT INTO M_環境設定_勤怠_ﾒｰﾙ送信設定"
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 送信先ｱﾄﾞﾚｽ"
			xSql = xSql & "     , ﾕｰｻﾞID"	
			xSql = xSql & "     , 更新日付"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "        " & Trim(CStr(xKigyoCDCsv(xIdx)))
			xSql = xSql & "     ,  " & Trim(CStr(xTenpoCDCsv(xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(xMailAddressCsv(xIdx))) & "'"
			xSql = xSql & "     , '" & apstrPortal_UserID & "'"
			xSql = xSql & "     , '" & xDate & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
			    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			    apintPortal_ErrorCd = 99
			    'ロールバック
				objConn.RollBackTrans
				Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
				Exit Function
			Else
				Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
			End If
		end if
	Next
	
	
	'--------------------------------------------------------
	' 『M_警告カテゴリ設定』の登録
	'--------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_警告カテゴリ設定"
	xSql = xSql & " WHERE"
	xSql = xSql & "		企業CD = " & xKigyoCD

	'SQL実行
	objConn.execute xSql 
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	'**** INSERT ****
	For xIdx = 0 To UBound(xStrCategoryCdList)
		xSql = ""
		xSql = xSql & "INSERT INTO M_警告カテゴリ設定"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , カテゴリCD"
		xSql = xSql & "     , 警告フラグ"
		xSql = xSql & "     , 警告メール送信フラグ"
		xSql = xSql & "     , ﾕｰｻﾞID"	
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "        " & xKigyoCD
		xSql = xSql & "     ,  " & Trim(xStrCategoryCdList(xIdx))
		xSql = xSql & "     , '" & cfiif( CStr(Request("chkChkWarningCategory_" & Trim(xStrCategoryCdList(xIdx)))) = "on" , True , False ) & "'"
		xSql = xSql & "     , '" & cfiif( CStr(Request("chkChkWarningCategory_" & Trim(xStrCategoryCdList(xIdx)) & "_mail")) = "on" , True , False ) & "'"
		xSql = xSql & "     , '" & apstrPortal_UserID & "'"
		xSql = xSql & "     , '" & xDate & "'"
		xSql = xSql & ")"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
		    Call csOutputLogTxt(err.number, "afRegistSettingWarningData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		    apintPortal_ErrorCd = 99
		    'ロールバック
			objConn.RollBackTrans
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
			Exit Function
		Else
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
		End If
	Next
		
	'コミット
	objConn.committrans
	
	'正常終了
	afRegistSettingWarningData = True
	
End Function
%>

