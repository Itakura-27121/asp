<%
'************************************************************************
'*  ファイル名	: vbscript_meisai.asp
'*  機能概要	: 明細画面の共通関数
'*  備考		:
'*  更新履歴	: 2011/03/31 Ver 001 版数を001とする by 鈴木
'*				: Rev 12.2.14 店舗単価対応、操作ログ出力対応 by 田坂
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.8.3 配送パターンが複数の場合に締時間チェックが正しく行なわれないバグ修正 by 鈴木
'*				: Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*				: Rev 14.9.22 発注量制限対応  by 鈴木
'************************************************************************
	'■定数宣言
	'ワークデータ配列の列番号 ※afGetWkのSELECT順と合わせておくこと
	Const G_CON_WKCOL_KIGYO      = 0
	Const G_CON_WKCOL_TENPO      = 1
	Const G_CON_WKCOL_BUMON      = 2
	Const G_CON_WKCOL_BASEDAY    = 3
	Const G_CON_WKCOL_SYOKUCD    = 4
	Const G_CON_WKCOL_SYOKUNM    = 5
	Const G_CON_WKCOL_KIKAKU     = 6
	Const G_CON_WKCOL_IRISU      = 7
	Const G_CON_WKCOL_SU0        = 8
	Const G_CON_WKCOL_SU1        = 9
	Const G_CON_WKCOL_SU2        = 10
	Const G_CON_WKCOL_SU3        = 11
	Const G_CON_WKCOL_SU4        = 12
	Const G_CON_WKCOL_SU5        = 13
	Const G_CON_WKCOL_SU6        = 14
	Const G_CON_WKCOL_ZENSU      = 15
	Const G_CON_WKCOL_TANKA      = 16
	Const G_CON_WKCOL_KINGAKU    = 17
	Const G_CON_WKCOL_GYOSYACD   = 18
	Const G_CON_WKCOL_GYOSYANM   = 19
	Const G_CON_WKCOL_BUNRUICD   = 20
	Const G_CON_WKCOL_BUNRUINM   = 21
	Const G_CON_WKCOL_TANI       = 22
	Const G_CON_WKCOL_KAISI      = 23
	Const G_CON_WKCOL_END        = 24
	Const G_CON_WKCOL_RUIKEI     = 25
	Const G_CON_WKCOL_RUIKEIKIN  = 26
	Const G_CON_WKCOL_NOUHIN0    = 27
	Const G_CON_WKCOL_NOUHIN1    = 28
	Const G_CON_WKCOL_NOUHIN2    = 29
	Const G_CON_WKCOL_NOUHIN3    = 30
	Const G_CON_WKCOL_NOUHIN4    = 31
	Const G_CON_WKCOL_NOUHIN5    = 32
	Const G_CON_WKCOL_NOUHIN6    = 33
	Const G_CON_WKCOL_GYOSYOKUCD = 34
	Const G_CON_WKCOL_TANKTAN    = 35	'単価単位(在庫単位)
	Const G_CON_WKCOL_HACHIRI    = 36	'発注入数
	Const G_CON_WKCOL_HACHTAN    = 37	'発注単位
	Const G_CON_WKCOL_TEKIYO     = 38	'摘要区分
	Const G_CON_WKCOL_TEKIYOCD0  = 39	'摘要CD0
	Const G_CON_WKCOL_TEKIYOCD1  = 40	'摘要CD1
	Const G_CON_WKCOL_TEKIYOCD2  = 41	'摘要CD2
	Const G_CON_WKCOL_TEKIYOCD3  = 42	'摘要CD3
	Const G_CON_WKCOL_TEKIYOCD4  = 43	'摘要CD4
	Const G_CON_WKCOL_TEKIYOCD5  = 44	'摘要CD5
	Const G_CON_WKCOL_TEKIYOCD6  = 45	'摘要CD6
	Const G_CON_WKCOL_TEKIYO0    = 46	'摘要文言0
	Const G_CON_WKCOL_TEKIYO1    = 47	'摘要文言1
	Const G_CON_WKCOL_TEKIYO2    = 48	'摘要文言2
	Const G_CON_WKCOL_TEKIYO3    = 49	'摘要文言3
	Const G_CON_WKCOL_TEKIYO4    = 50	'摘要文言4
	Const G_CON_WKCOL_TEKIYO5    = 51	'摘要文言5
	Const G_CON_WKCOL_TEKIYO6    = 52	'摘要文言6
	Const G_CON_WKCOL_SU         = 53	'発注量（基点日前日）
	Const G_CON_WKCOL_SEIGEN     = 54	'発注制限数
	Const G_CON_WKCOL_SEIGENWEEK = 55	'週間発注制限数
	'■変数宣言
	Dim agintError			'エラーコード
	Dim aglngKigyoCd		'企業CD
	Dim aglngChikuCd		'地区CD
	Dim aglngTenpoCd		'店舗CD
	Dim agintTenpoKbn		'店舗区分
	Dim aglngBumonCd		'部門CD
	Dim aglngKamokuCd		'科目CD
	Dim agstrHaisoKbn		'配送区分(0:通常仕入先, 1:配送部門)
	Dim aglngHBunruiCd		'発注分類CD
	Dim aglngBunruiCd		'大分類CD
	Dim aglngGyosyaCd		'仕入先CD
	Dim agstrUserID			'ﾕｰｻﾞID
	Dim agstrWkTime			'WK登録用作成日時
	Dim agintHyojiKensu		'1ﾍﾟｰｼﾞの最大表示件数
	Dim agstrHyojiResult	'改ﾍﾟｰｼﾞ判断ﾌﾗｸﾞ
	Dim aglngRecNum			'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	Dim aglngRecCnt			'ﾚｺｰﾄﾞ件数
	Dim agstrBaseDay		'基点日
	Dim agstrHattyuDay		'発注日
	Dim agcurTotalKingaku	'金額合計
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agstrSessionID		'ｾｯｼｮﾝID
	Dim agstrWkData()		'WKから取得したﾃﾞｰﾀ(表示用)
	Dim agintWkFlg			'WK作成ﾌﾗｸﾞ
	Dim agstrShimeOut()		'締時間を過ぎた仕入先
	Dim agErrCnt			'更新不可仕入先件数
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
%>

<%
Sub asGetPostValues()
'************************************************************************
'*  関数名		: Sub asGetPostValues
'*  版数		: 001
'*  機能概要	: ポストされた値を取得データを取得
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 2011/03/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
	aglngKigyoCd   = Session("wk_ComCd")		'企業CD
	aglngTenpoCd   = Request("hidTenpoCd")		'店舗CD
	agintTenpoKbn  = Request("hidTenpoKbn")		'店舗区分
	aglngBumonCd   = Request("hidBumonCd")		'部門CD
	aglngKamokuCd  = Request("hidKamokuCd")		'科目CD
	If aglngKamokuCd = "" Then
		aglngKamokuCd = 0
	End If
	agstrUserID     = Session("LogonID")		'ﾛｸﾞｲﾝﾕｰｻﾞID
	
	agintPhase      = Request("hidPhase")		'ﾌｪｰｽﾞ
	agstrHattyuDay  = Request("hidHattyuDay")	'発注日
	agstrBaseDay    = Request("hidBaseDay")
	agstrWkTime     = Request("hidWkTime")		'WK登録用作成日時
	If agstrWkTime = "" Then
		agstrWkTime = Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
	End If
	aglngHBunruiCd  = Request("selHBunrui")		'発注分類CD
	aglngBunruiCd   = Request("selDaibunrui")	'大分類CD
	aglngGyosyaCd   = Right(Request("selShiiresaki"), 8)	'仕入先CDまたは配送部門CD
	If aglngGyosyaCd = "00000000" Or aglngGyosyaCd = ""  Then
		aglngGyosyaCd = "0"
	End If
	If left(aglngGyosyaCd,1) = "h" Then
		'配送部門CDが検索条件
		aglngGyosyaCd = right(aglngGyosyaCd, Len(aglngGyosyaCd)-1)
		agstrHaisoKbn = "1"
	Else
		'仕入先CDが検索条件
		agstrHaisoKbn = "0"
	End If
	agstrSessionID  = Session.SessionID			'SESSIONID
	agintWkFlg      = Request("hidWkCreate")	'WK作成ﾌﾗｸﾞ
	
	aglngRecNum     = Request("hidRecNum")		'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	agintHyojiKensu = Request("selKensu")		'表示件数
	
End Sub
%>

<%
Function afGetChikuCode()
'************************************************************************
'*  関数名　　: function afGetChikuCode() 
'*  版数　　　: 001
'*  機能概要　: 地区ｺｰﾄﾞを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/09/22 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xTemp
	Dim xOrder()
	Dim xSql

	afGetChikuCode = False
	
	xSql = ""
	xSql = xSql & "SELECT 地区CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, aglngChikuCd, False)
		Case SQL_DATA_NONE
			agintError = 3
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetChikuCode(vbscript_meisai.asp):" & err.Description, "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select
	
	'正常終了
	afGetChikuCode = True
	
End Function
%>

<%
Function afChkHacchuDay()
'************************************************************************
'*  関数名　　: afChkHacchuDay() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日が現在日以上かチェック
'*  引数　　　: 無し
'*  戻り値　　: True:入力発注日は現在日以降 False:入力発注日は現在日より過去
'*  備考　　　:
'*  更新履歴　: 2007/11/12 Rev7.11.12 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xKirikaeTime
	Dim xToday
	
	afChkHacchuDay = False

	' 発注日切替時刻を取得
	xSql = "select 発注日切替時間 from M_ｺﾝﾄﾛｰﾙ where ID = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_SUCCESS
			xKirikaeTime = CStr(xTemp)
		Case Else
			Call csOutputLogTxt(Err.Number, "afChkHacchuDay(vbscript_meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select

	' システム日時を取得し、切替時刻と比較して発注想定日を求める
	xToday = cfSetDateTime()
	If CStr(xKirikaeTime) >= CStr(Mid(xToday, 12, 5)) Then
		' 日付は切り替わっていないので前日にする
		xToday = Left(DateAdd("d", -1, xToday), 10)
	Else
		xToday = Left(xToday, 10)
	End If

	' 求められた発注想定日と保持している発注想定日を比較
	If CDate(agstrHattyuDay) < CDate(xToday) Then
		' 日付が切り替わってしまっているのでエラーとして発注条件指定画面に戻るように画面表示
		Call csOutputLogTxt(0, "日付跨ぎ発生：発注想定日：" & agstrHattyuDay & ", 計算日付：" & xToday, "Error", "ghf110")
		agintError = 10
		Exit Function
	End If
	
	'入力日付が現在日以降
	afChkHacchuDay = True
	
End Function
%>


<%
Function afGetHaisoData(xHaisou())
'************************************************************************
'*  関数名		: afGetHaisoData() 
'*  版数		: 001
'*  機能概要	: 配送情報を取得
'*  引数		: xHaisou :配送情報
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2002/09/26 Ver 001 版数を001とする  by 山村
'*				: 2005/07/12 Ver 002 配送部門・配送パターン対応  by toho大森
'************************************************************************
	Dim xSql				'SQL
	Dim xBWeekDay			'基点曜日
	Dim xHWeekDay			'発注曜日
	Dim xWk_Haisou()		'配送部門配列
	Dim xWk_Haisou2()		'仕入先配列
	Dim xCalender()			'仕入先ｶﾚﾝﾀﾞ
	Dim xTempCalender()		'仕入先ｶﾚﾝﾀﾞ
	Dim xRow				'ｶｳﾝﾀ
	Dim xCol				'ｶｳﾝﾀ
	Dim xShimeTime			'締時間
	Dim xKirikaeTime		'発注日切替時間
	Dim xNow				'現在日(発注日切り替え時間考慮済み)
	Dim xTime				'現在時刻(発注日切り替え時間考慮済み)
	Dim xTemp				'Temp
	Dim xTempCol			'Temp
	Dim xTempDay			'Temp
	Dim xHBDaySpan			'発注日から基点日までの間隔
	Dim xDaySpan			'基点日からの間隔(ｶｳﾝﾀ)
	Dim xBaseDayTo			'基点日+6日
	Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
	Dim xChkTime			'発注締時間(発注日込)
	Dim xNohinKbn			'当日納品区分
	Dim xCnt				'ﾊﾟﾀｰﾝ件数
	Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ

	'配列の列添え字用定数
	Const PCOL_GYOSYA    = 0	'仕入先CD
	Const PCOL_EIGYO     = 1	'営業所CD
	Const PCOL_NOUHIN1   = 2	'納品日1
	Const PCOL_NOUHIN2   = 3	'納品日2
	Const PCOL_NOUHIN3   = 4	'納品日3
	Const PCOL_NOUHIN4   = 5	'納品日4
	Const PCOL_NOUHIN5   = 6	'納品日5
	Const PCOL_NOUHIN6   = 7	'納品日6
	Const PCOL_NOUHIN7   = 8	'納品日7
	Const PCOL_SHIME     = 9	'発注締時間
	Const PCOL_HAIPTNCD  = 10	'配送ﾊﾟﾀｰﾝCD
	Const PCOL_TOUNOUKBN = 11	'当日納品区分
	Const PCOL_HAISOUCD  = 12	'配送部門CD
	Const PCOL_LAST      = 12

On Error Resume Next

	afGetHaisoData = False
	
	'M_ｺﾝﾄﾛｰﾙから発注切替時間取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xStr, xKirikaeTime, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description, "Error","ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agintError = 99
			Exit Function
	End Select
	'現在日設定
	If CStr(xKirikaeTime) >= CStr(mid(agstrWkTime,12,5)) Then
		'ｼｽﾃﾑ日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + int(left(mid(agstrWkTime,12,5),2)),2)
		xTime = xTemp & right(mid(agstrWkTime,12,5),3)
		xNow = left(dateadd("d",-1,agstrWkTime),10) 
	Else
		'ｼｽﾃﾑ日付
		xTime = mid(agstrWkTime,12,5)
		xNow = left(agstrWkTime,10) 
	End If

	xCnt = 0	'ﾊﾟﾀｰﾝ件数


	'配送部門(配送ﾊﾟﾀｰﾝ取得)
	If CStr(aglngGyosyaCd) = "0" Or CStr(agstrHaisoKbn) = "1" Then
		'配送パターン情報を取得
		xSql = ""
		xSql = xSql & "SELECT 配送部門CD"
		xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , COUNT(当日納品区分)"
		xSql = xSql & "     , MAX(当日納品区分)"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "  FROM (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD"
		xSql = xSql & "             , M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "             , 当日納品区分"
		xSql = xSql & "             , M_店舗.店舗名称"
		xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_配送ﾊﾟﾀｰﾝ設定"
		xSql = xSql & "                 WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & "                   AND 配送ﾊﾟﾀｰﾝCD <> 0"
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "               ) M_配送ﾊﾟﾀｰﾝ設定"
		xSql = xSql & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD = M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               M_店舗"
		xSql = xSql & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = M_店舗.店舗CD"
		xSql = xSql & "         WHERE M_配送ﾊﾟﾀｰﾝ.企業CD = " & aglngKigyoCd
		If aglngGyosyaCd <> "0" Then
			xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & aglngGyosyaCd
		End If
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT M_店舗.店舗CD 配送部門CD"
		xSql = xSql & "             , M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "             , 当日納品区分"
		xSql = xSql & "             , M_店舗.店舗名称"
		xSql = xSql & "          FROM M_店舗"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_配送ﾊﾟﾀｰﾝ設定"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 配送ﾊﾟﾀｰﾝCD = 0"
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "               ) M_配送ﾊﾟﾀｰﾝ設定"
		xSql = xSql & "            ON M_店舗.企業CD = M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xSql = xSql & "           AND M_店舗.店舗CD = M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xSql = xSql & "         WHERE M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & "           AND M_店舗.店舗区分 = 2" 
		If aglngGyosyaCd <> "0" Then
			xSql = xSql & "           AND M_店舗.店舗CD=" & aglngGyosyaCd 
		End If
		xSql = xSql & "       ) TBL_配送ﾊﾟﾀｰﾝ"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       配送部門CD, 配送ﾊﾟﾀｰﾝCD, 店舗名称"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       1, 2"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xHaisoPtn, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
				agintError = 99
				Exit Function
				
			Case SQL_SUCCESS
				'▼▼▼▼▼▼▼ 配送パターン別ループ ▼▼▼▼▼▼▼
				For xRowPtn = 0 To UBound(xHaisoPtn, 2)
					
					xChkTime = ""
					xNohinKbn = xHaisoPtn(3,xRowPtn)

					'店舗-配送設定されている配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝ取得
					xSql = ""
					xSql = xSql & "SELECT 0 AS 仕入先CD"
					xSql = xSql & "     , 0 AS 営業所CD"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日1,TBL_地区配送.納品日1),TBL_企業配送.納品日1),0) 納品日1"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日2,TBL_地区配送.納品日2),TBL_企業配送.納品日2),0) 納品日2"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日3,TBL_地区配送.納品日3),TBL_企業配送.納品日3),0) 納品日3"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日4,TBL_地区配送.納品日4),TBL_企業配送.納品日4),0) 納品日4"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日5,TBL_地区配送.納品日5),TBL_企業配送.納品日5),0) 納品日5"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日6,TBL_地区配送.納品日6),TBL_企業配送.納品日6),0) 納品日6"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.納品日7,TBL_地区配送.納品日7),TBL_企業配送.納品日7),0) 納品日7"
					xSql = xSql & "     , NULL AS 発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "     , IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_地区配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
					xSql = xSql & "     , M_配送店舗設定.配送部門CD"
					xSql = xSql & "  FROM (SELECT 企業CD"
					xSql = xSql & "             , 店舗CD"
					xSql = xSql & "             , 配送部門CD"
					xSql = xSql & "          FROM M_配送店舗設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd 
					If xHaisoPtn(0,xRowPtn) <> "" Then
						xSql = xSql & "           AND 配送部門CD = " & xHaisoPtn(0,xRowPtn) 
					End If
					xSql = xSql & "         UNION "
					xSql = xSql & "        SELECT 企業CD"
					xSql = xSql & "             , 店舗CD"
					xSql = xSql & "             , 配送部門CD"
					xSql = xSql & "          FROM VM_企業店舗食材"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd 
					If xHaisoPtn(0,xRowPtn) <> "" Then
						xSql = xSql & "           AND 配送部門CD = " & xHaisoPtn(0,xRowPtn) 
					Else
						xSql = xSql & "           AND 配送部門CD <> 0"
					End If
					xSql = xSql & "       ) M_配送店舗設定"
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       M_店舗"
					xSql = xSql & "    ON M_配送店舗設定.企業CD    = M_店舗.企業CD"
					xSql = xSql & "   AND M_配送店舗設定.配送部門CD = M_店舗.店舗CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT 企業CD"
					xSql = xSql & "             , 配送部門CD"
					xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "             , 当日納品区分"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 地区CD = 0"
					xSql = xSql & "           AND 店舗CD = 0"
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分 = " & xNohinKbn
					End If
					xSql = xSql & "         UNION "
					xSql = xSql & "        SELECT 企業CD"
					xSql = xSql & "             , 配送部門CD"
					xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "             , 当日納品区分"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 地区CD = " & aglngChikuCd 
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分 = " & xNohinKbn
					End If
					xSql = xSql & "         UNION "
					xSql = xSql & "        SELECT 企業CD"
					xSql = xSql & "             , 配送部門CD"
					xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "             , 当日納品区分"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分 = " & xNohinKbn
					End If
					xSql = xSql & "       ) TBL_配送"
					xSql = xSql & "    ON M_店舗.企業CD = TBL_配送.企業CD"
					xSql = xSql & "   AND M_店舗.店舗CD = TBL_配送.配送部門CD"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       (SELECT *"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 地区CD = 0"
					xSql = xSql & "           AND 店舗CD = 0"
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分=" & xNohinKbn
					End If
					xSql = xSql & "       ) TBL_企業配送"
					xSql = xSql & "    ON TBL_配送.企業CD       = TBL_企業配送.企業CD"
					xSql = xSql & "   AND TBL_配送.配送部門CD   = TBL_企業配送.配送部門CD"
					xSql = xSql & "   AND TBL_配送.配送ﾊﾟﾀｰﾝCD  = TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "   AND TBL_配送.当日納品区分 = TBL_企業配送.当日納品区分"
					xSql = xSql & "  LEFT JOIN "
					xSql = xSql & "       (SELECT *"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 地区CD = " & aglngChikuCd
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分 = " & xNohinKbn
					End If
					xSql = xSql & "       ) TBL_地区配送"
					xSql = xSql & "    ON TBL_配送.企業CD       = TBL_地区配送.企業CD"
					xSql = xSql & "   AND TBL_配送.配送部門CD   = TBL_地区配送.配送部門CD"
					xSql = xSql & "   AND TBL_配送.配送ﾊﾟﾀｰﾝCD  = TBL_地区配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "   AND TBL_配送.当日納品区分 = TBL_地区配送.当日納品区分"
					xSql = xSql & "  LEFT JOIN "
					xSql = xSql & "       (SELECT *"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ設定"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
					xSql = xSql & "           AND 店舗CD = " & aglngTenpoCd
					If xNohinKbn <> "" Then
						xSql = xSql & "           AND 当日納品区分 = " & xNohinKbn
					End If
					xSql = xSql & "       ) TBL_店舗配送"
					xSql = xSql & "    ON TBL_配送.企業CD       = TBL_店舗配送.企業CD"
					xSql = xSql & "   AND TBL_配送.配送部門CD   = TBL_店舗配送.配送部門CD"
					xSql = xSql & "   AND TBL_配送.配送ﾊﾟﾀｰﾝCD  = TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & "   AND TBL_配送.当日納品区分 = TBL_店舗配送.当日納品区分"
					xSql = xSql & "  LEFT JOIN "
					xSql = xSql & "       (SELECT *"
					xSql = xSql & "          FROM M_配送ﾊﾟﾀｰﾝ"
					xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd 
					xSql = xSql & "       ) M_配送ﾊﾟﾀｰﾝ"
					xSql = xSql & "    ON TBL_配送.企業CD      = M_配送ﾊﾟﾀｰﾝ.企業CD"
					xSql = xSql & "   AND TBL_配送.配送部門CD  = M_配送ﾊﾟﾀｰﾝ.配送部門CD"
					xSql = xSql & "   AND TBL_配送.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & " WHERE M_配送店舗設定.企業CD = " & aglngKigyoCd 
					xSql = xSql & "   AND M_配送店舗設定.店舗CD = " & aglngTenpoCd 
					If xHaisoPtn(1, xRowPtn) <> "" Then
						xSql = xSql & "   AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) = " & xHaisoPtn(1,xRowPtn)
					End If
					'SQL実行
					Select Case cfMkArraySearchData(xSql, xTemp, xWk_Haisou, False)
						Case SQL_DATA_NONE
							'何もしない
							
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
							agintError = 99
							Exit Function
							
						Case SQL_SUCCESS
							
							xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
							xBWeekDay = Weekday(agstrBaseDay)		'基点曜日
							xHWeekDay = WeekDay(agstrHattyuDay)		'発注曜日
	
							'xHaisouが未定義か判定：未定義は↑のSQLレコード数分確保
''							If isnumeric(UBound(xHaisou,2)) = False Then
							If IsArray(xHaisou) = False Then
								ReDim xHaisou(PCOL_LAST, UBound(xWk_Haisou,2))
							Else				  '定義済は現状の配列行数 + 1にSQLレコード数を加算し確保
								ReDim Preserve xHaisou(PCOL_LAST,(UBound(xHaisou,2) + 1) + UBound(xWk_Haisou,2))
							End If

							'▽▽▽▽▽▽▽ 配送設定別ループ ▽▽▽▽▽▽▽
							For xRow = 0 To UBound(xWk_Haisou,2)
								'初期値設定(標準配送)
								xHaisou(PCOL_GYOSYA,xCnt)    = xWk_Haisou(PCOL_GYOSYA,xRow)		'仕入先CD
								xHaisou(PCOL_EIGYO,xCnt)     = xWk_Haisou(PCOL_EIGYO,xRow)		'営業所CD
								xHaisou(PCOL_HAIPTNCD,xCnt)  = xWk_Haisou(PCOL_HAIPTNCD,xRow)	'配送ﾊﾟﾀｰﾝCD
								xHaisou(PCOL_TOUNOUKBN,xCnt) = xWk_Haisou(PCOL_TOUNOUKBN,xRow)	'当日納品区分
								xHaisou(PCOL_HAISOUCD,xCnt)  = xWk_Haisou(PCOL_HAISOUCD,xRow)	'配送部門CD

								'納品日をセット
								For xCol = PCOL_NOUHIN1 To PCOL_NOUHIN7
									xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									if xWk_Haisou(xCol,xRow) = "" or isNull(xWk_Haisou(xCol,xRow)) then 
										xTemp = xCol - 2
										if xTemp < 1 then 
											xTemp = xTemp + 7
										end if
									else
										xTemp = xWk_Haisou(xCol,xRow)
									end if
									xTempCol = xCol - (xBWeekDay - 1) 
									if xTempCol < PCOL_NOUHIN1 then
										xTempCol = xTempCol + 7
									end if
									xHaisou(xTempCol,xCnt) = xTemp
								Next
								For xCol = PCOL_NOUHIN1 To PCOL_NOUHIN7
									xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									if cint(xHBDaySpan) > 7 then
										if cint(xHaisou(xCol,xCnt)) > 0 then
											xHaisou(xCol,xCnt) = cint(xHaisou(xCol,xCnt)) + 10
										end if
									end if
								Next
								
								'① 休日の設定
								For xDaySpan = 0 To 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'配送部門カレンダから該当データ抽出
									xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
									xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
									xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
									xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									if clng(xHaisou(PCOL_TOUNOUKBN,xCnt)) = 1 then
										xSql = xSql & " AND 発注日=''"	'休日区分ON
									end if
									xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
									'SQL実行
									select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
										case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										case SQL_SUCCESS
											if cstr(xCalender(0,0)) = "0" then	'休日区分が0：休日は納品なし
												xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
											end if
									end select
								Next

								'② 納品日の一時取消(納品日の変更対応)
								For xDaySpan = 0 To 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'配送部門カレンダから例外納品日を調べる
									xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
									xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
									xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
									xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
									'SQL実行
									Select Case cfMkArraySearchData(xSql, xTemp, xCalender, False)
										Case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										Case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
											xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
											xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
											xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
											xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
											xSql = xSql & "   AND 納品日 = '" & xCalender(2,0) & "'"
											xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
											xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
											xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
											xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
											'SQL実行
											select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
												case SQL_NG
													Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
													agintError = 99
													exit function
												case SQL_SUCCESS
													if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
													'ｶﾚﾝﾀﾞの採用				   
														'配送追加
														if xCalender(3,0) <> xCalender(2,0) then '当日発注でない
															xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
														end if
													end if
											end select
									End Select
								Next

								'③休日の設定(臨時配送設定)
								For xDaySpan = 0 To 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'配送部門カレンダから例外納品日を調べる
									xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
									xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
									xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
									xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
									'SQL実行
									select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
										case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
											xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
											xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
											xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
											xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
											xSql = xSql & "   AND 納品日 = '" & xCalender(2,0) & "'"
											xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
											xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
											xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
											xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
											'SQL実行
											select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
												case SQL_NG
													Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
													agintError = 99
													exit function
												case SQL_SUCCESS
													if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
													'ｶﾚﾝﾀﾞの採用				   
														'配送追加
														if xCalender(3,0) >= agstrHattyuDay AND xCalender(3,0) <> xCalender(2,0) then 'まだ発注日が過ぎていない　&　当日発注でない
															xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = WeekDay(xCalender(3,0))
															if (xHBDaySpan > 7) And (xCalender(3,0) <> agstrHattyuDay) then
																xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) + 10
															end if
														end if
													end if
											end select
									end select
								Next
										
								xDaySpan = DateDiff("d",agstrBaseDay,agstrHattyuDay)
								'日付<=発注日は入力不可("0")にする
								xTemp = PCOL_NOUHIN7-(6-xDaySpan)
								if xTemp > PCOL_NOUHIN7 then
									xTemp = PCOL_NOUHIN7
								end if
								for xCol = PCOL_NOUHIN1 to xTemp
									xHaisou(xCol,xCnt) = "0"
								next
								for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
									if cint(xHaisou(xCol,xCnt)) > 0 and cint(xHaisou(xCol,xCnt)) < 8 then
										xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
										xDaySpan = cint(WeekDay(xTempDay))-cint(xHaisou(xCol,xCnt))
										if xDaySpan <= 0 then
											xDaySpan = xDaySpan + 7
										end if
										xTempDay = Format(DateAdd("d",-1*xDaySpan,xTempDay),"yyyy/mm/dd")
										if agstrHattyuDay > xTempDay then
											xHaisou(xCol,xCnt) = "0"
										end if
									end if
								next
								
								if xNow = agstrHattyuDay then
									'発注締時間の取得
									if cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,_ 
														xWk_Haisou(PCOL_HAISOUCD,xRow),agstrHattyuDay,_
														xNohinKbn,xWk_Haisou(PCOL_HAIPTNCD,xRow),xShimeTime) = false then
										agintError = 99
										exit function
									end if
									If Cstr(Trim(xShimeTime)) = "" Then
										'締時間の設定が無い場合、「検索データ無し」と表示させる
										agintError = SQL_DATA_NONE
										Exit Function
									End If

									'締時刻(切替時間考慮)
									if cstr(xKirikaeTime) >= cstr(xShimeTime) then
										xTemp = 24 + int(left(xShimeTime,2)) 
										xShimeTime = xTemp & right(xShimeTime,3)
									end if
									'締時間を過ぎている
									if xTime >= xShimeTime then
										for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN1 + 6
											if cint(xHaisou(xCol,xCnt)) = cint(xHWeekDay) then
												xHaisou(xCol,xCnt) = "0"
											end if
										next
									end if
								end if

								xCnt = xCnt + 1		'ﾊﾟﾀｰﾝ件数
							next
							'△△△△△△△ 配送設定別ループ △△△△△△△
							
					end select
				Next
				'▲▲▲▲▲▲▲ 配送パターン別ループ ▲▲▲▲▲▲▲
		End Select
	End If

	'仕入先(配送ﾊﾟﾀｰﾝ取得)
	If CStr(aglngGyosyaCd)="0" Or CStr(agstrHaisoKbn) = "0" Then
		xSql = ""
		xSql = xSql & "SELECT 仕入先CD"
		xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , COUNT(当日納品区分)"
		xSql = xSql & "     , MAX(当日納品区分)"
		xSql = xSql & "     , 仕入先略称"
		xSql = xSql & "     , 営業所CD"
		xSql = xSql & "  FROM (SELECT M_企業仕入先.仕入先CD"
		xSql = xSql & "             , M_企業仕入先.仕入先略称"
		xSql = xSql & "             , IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "             , IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xSql = xSql & "             , IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xSql = xSql & "          FROM (SELECT *"
		xSql = xSql & "                  FROM M_店舗仕入先選択"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 店舗CD = " & aglngTenpoCd 
		If CStr(aglngGyosyaCd) <> "0" Then
			xSql = xSql & "                   AND 仕入先CD = " & aglngGyosyaCd
		End If
		xSql = xSql & "               ) M_店舗仕入先選択"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_企業仕入先"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd 
		If CStr(aglngGyosyaCd) <> "0" Then
			xSql = xSql & "                   AND 仕入先CD=" & aglngGyosyaCd
		End If
		xSql = xSql & "               ) M_企業仕入先"
		xSql = xSql & "            ON M_店舗仕入先選択.企業CD   = M_企業仕入先.企業CD"
		xSql = xSql & "           AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_仕入先営業所設定"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "               ) M_仕入先営業所設定"
		xSql = xSql & "            ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
		xSql = xSql & "           AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "           AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD"
		xSql = xSql & "                     , 仕入先CD"
		xSql = xSql & "                     , 当日納品区分"
		xSql = xSql & "                     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                  FROM (SELECT TMP_基本.企業CD"
		xSql = xSql & "                             , TMP_基本.仕入先CD "
		xSql = xSql & "                             , IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xSql = xSql & "                             , IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                          FROM (SELECT *"
		xSql = xSql & "                                  FROM M_店舗仕入先選択"
		xSql = xSql & "                                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                                   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "                               ) TMP_基本"
		xSql = xSql & "                          LEFT JOIN"
		xSql = xSql & "                               (SELECT 企業CD"
		xSql = xSql & "                                     , 仕入先CD"
		xSql = xSql & "                                     , 当日納品区分"
		xSql = xSql & "                                     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                                  FROM M_配送基本"
		xSql = xSql & "                                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                                   AND 当日納品区分 = 0"
		xSql = xSql & "                                   AND 配送ﾊﾟﾀｰﾝCD = 0"
		xSql = xSql & "                               ) M_配送基本 "
		xSql = xSql & "                            ON TMP_基本.企業CD = M_配送基本.企業CD"
		xSql = xSql & "                           AND TMP_基本.仕入先CD = M_配送基本.仕入先CD"
		xSql = xSql & "                         UNION "
		xSql = xSql & "                        SELECT 企業CD"
		xSql = xSql & "                             , 仕入先CD"
		xSql = xSql & "                             , 当日納品区分"
		xSql = xSql & "                             , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                          FROM M_配送基本"
		xSql = xSql & "                         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                           AND 当日納品区分 = 0"
		xSql = xSql & "                           AND 配送ﾊﾟﾀｰﾝCD <> 0 "
		xSql = xSql & "                       ) M_配送基本"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "                 UNION "
		xSql = xSql & "                SELECT M_配送基本地区.企業CD"
		xSql = xSql & "                     , M_配送基本地区.仕入先CD"
		xSql = xSql & "                     , 当日納品区分"
		xSql = xSql & "                     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                  FROM M_配送基本地区"
		xSql = xSql & "                 INNER JOIN"
		xSql = xSql & "                       (SELECT *"
		xSql = xSql & "                          FROM M_仕入先営業所設定"
		xSql = xSql & "                         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                           AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "                       ) M_仕入先営業所設定"
		xSql = xSql & "                    ON M_配送基本地区.企業CD = M_仕入先営業所設定.企業CD"
		xSql = xSql & "                   AND M_配送基本地区.仕入先CD = M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "                   AND M_配送基本地区.地区CD = M_仕入先営業所設定.営業所CD"
		xSql = xSql & "                 WHERE M_配送基本地区.企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "                 UNION "
		xSql = xSql & "                SELECT 企業CD"
		xSql = xSql & "                     , 仕入先CD"
		xSql = xSql & "                     , 当日納品区分"
		xSql = xSql & "                     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                  FROM M_配送基本店舗"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "               ) M_配送ﾊﾟﾀｰﾝ"
		xSql = xSql & "            ON M_店舗仕入先選択.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD"
		xSql = xSql & "           AND M_店舗仕入先選択.仕入先CD = M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT TMP_基本.企業CD"
		xSql = xSql & "                     , TMP_基本.仕入先CD"
		xSql = xSql & "                     , IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xSql = xSql & "                     , IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                  FROM (SELECT *"
		xSql = xSql & "                          FROM M_店舗仕入先選択"
		xSql = xSql & "                         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                           AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "                       ) TMP_基本"
		xSql = xSql & "                  LEFT JOIN"
		xSql = xSql & "                       (SELECT *"
		xSql = xSql & "                          FROM M_配送基本"
		xSql = xSql & "                         WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                           AND 当日納品区分 = 0"
		xSql = xSql & "                           AND 配送ﾊﾟﾀｰﾝCD = 0"
		xSql = xSql & "                       ) M_配送基本 "
		xSql = xSql & "                    ON TMP_基本.企業CD = M_配送基本.企業CD"
		xSql = xSql & "                   AND TMP_基本.仕入先CD = M_配送基本.仕入先CD"
		xSql = xSql & "                 UNION "
		xSql = xSql & "                SELECT 企業CD"
		xSql = xSql & "                     , 仕入先CD"
		xSql = xSql & "                     , 当日納品区分"
		xSql = xSql & "                     , 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "                  FROM M_配送基本"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 当日納品区分 = 0"
		xSql = xSql & "                   AND 配送ﾊﾟﾀｰﾝCD <> 0"
		xSql = xSql & "               ) TBL_企業配送"
		xSql = xSql & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD       = TBL_企業配送.企業CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.仕入先CD     = TBL_企業配送.仕入先CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  = TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.当日納品区分 = TBL_企業配送.当日納品区分"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_配送基本地区"
		xSql = xSql & "                 WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & "                   AND 当日納品区分=0 "
		xSql = xSql & "               ) TBL_営業所配送"
		xSql = xSql & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD          = TBL_営業所配送.企業CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.仕入先CD        = TBL_営業所配送.仕入先CD"
		xSql = xSql & "           AND M_仕入先営業所設定.営業所CD = TBL_営業所配送.地区CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD     = TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.当日納品区分    = TBL_営業所配送.当日納品区分"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_配送基本店舗"
		xSql = xSql & "                 WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "                   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "                   AND 当日納品区分 = 0 "
		xSql = xSql & "               ) TBL_店舗配送"
		xSql = xSql & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD       = TBL_店舗配送.企業CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.仕入先CD     = TBL_店舗配送.仕入先CD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  = TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "           AND M_配送ﾊﾟﾀｰﾝ.当日納品区分 = TBL_店舗配送.当日納品区分"
		xSql = xSql & "         WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
		xSql = xSql & "       ) TBL_配送ﾊﾟﾀｰﾝ"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       仕入先CD,配送ﾊﾟﾀｰﾝCD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xHaisoPtn, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
				agintError = 99
				Exit Function
			Case SQL_SUCCESS
				'▼▼▼▼▼▼▼ 配送パターン別ループ ▼▼▼▼▼▼▼
				For xRowPtn = 0 To UBound(xHaisoPtn,2)
					xChkTime=""
					xNohinKbn=xHaisoPtn(3,xRowPtn)

					'仕入先の配送ﾊﾟﾀｰﾝ取得
					xSql = "SELECT M_企業仕入先.仕入先CD,IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) 納品日1"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) 納品日2"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) 納品日3"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) 納品日4"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) 納品日5"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) 納品日6"
					xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) 納品日7"
					xSql = xSql & ",M_企業仕入先.発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
					xSql = xSql & ",0 AS 配送部門CD "
					xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd 
					if xHaisoPtn(0,xRowPtn) <> "0" then
						xSql = xSql & " AND 仕入先CD=" & xHaisoPtn(0,xRowPtn)
					end if
					xSql = xSql & ") M_店舗仕入先選択"
					xSql = xSql & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & aglngKigyoCd 
					if xHaisoPtn(0,xRowPtn) <> "0" then
						xSql = xSql & " AND 仕入先CD=" & xHaisoPtn(0,xRowPtn)
					end if
					xSql = xSql & ") M_企業仕入先"
					xSql = xSql & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
					xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
					xSql = xSql & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
					xSql = xSql & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
					xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
					xSql = xSql & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
					xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn)
					xSql = xSql & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD "
					xSql = xSql & "                  FROM (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn) & ") M_配送基本地区"
					xSql = xSql & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
					xSql = xSql & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
					xSql = xSql & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
					xSql = xSql & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
					xSql = xSql & "                  WHERE M_配送基本地区.企業CD=" & aglngKigyoCd 
					xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn)
					xSql = xSql & ") TBL_配送"
					xSql = xSql & "        ON M_店舗仕入先選択.企業CD=TBL_配送.企業CD"
					xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=TBL_配送.仕入先CD"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd
					xSql = xSql & ") TBL_企業配送"
					xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
					xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_企業配送.仕入先CD"
					xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & aglngKigyoCd
					xSql = xSql & ") TBL_営業所配送"
					xSql = xSql & "        ON TBL_配送.企業CD=TBL_営業所配送.企業CD"
					xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_営業所配送.仕入先CD"
					xSql = xSql & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
					xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
					xSql = xSql & ") TBL_店舗配送"
					xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
					xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_店舗配送.仕入先CD"
					xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & " (SELECT * FROM M_仕入先配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & aglngKigyoCd 
					xSql = xSql & ") M_仕入先配送ﾊﾟﾀｰﾝ"
					xSql = xSql & "        ON TBL_配送.企業CD=M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
					xSql = xSql & "       AND TBL_配送.仕入先CD=M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
					xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
					xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
					if xHaisoPtn(5,xRowPtn)<>"" then
						xSql = xSql & " AND IsNull(M_仕入先営業所設定.営業所CD,0)=" & xHaisoPtn(5,xRowPtn)
					end if
					if xHaisoPtn(1,xRowPtn)<>"" then
						xSql = xSql & " AND IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)=" & xNohinKbn
						xSql = xSql & " AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)=" & xHaisoPtn(1,xRowPtn)
					end if
					xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,IsNull(M_仕入先営業所設定.営業所CD,0)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6)"
					xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7)"
					xSql = xSql & "         ,M_企業仕入先.発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)"
					xSql = xSql & "         ,IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)"
					xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
					xSql = xSql & "	        ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) DESC"
					'SQL実行
					select case cfMkArraySearchData(xSql,xTemp,xWk_Haisou2,false)
						case SQL_NG
							Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
							agintError = 99
							exit function
						case SQL_DATA_NONE
							'何もしない
						case SQL_SUCCESS
							
							xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
							xBWeekDay = Weekday(agstrBaseDay)		'基点曜日
							xHWeekDay = WeekDay(agstrHattyuDay)		'発注曜日

							'xHaisouが未定義か判定：未定義は↑のSQLレコード数分確保
							if isnumeric(ubound(xHaisou,2)) = false then
								ReDim xHaisou(PCOL_LAST,ubound(xWk_Haisou2,2))
							else				  '定義済は現状の配列行数 + 1にSQLレコード数を加算し確保
								ReDim preserve xHaisou(PCOL_LAST,(ubound(xHaisou,2) + 1) + ubound(xWk_Haisou2,2))
							end if

							'▽▽▽▽▽▽▽ 配送設定別ループ ▽▽▽▽▽▽▽
							For xRow = 0 To UBound(xWk_Haisou2,2)
								'初期値設定(標準配送)
								xHaisou(PCOL_GYOSYA,xCnt)    = xWk_Haisou2(PCOL_GYOSYA,xRow)	'仕入先CD
								xHaisou(PCOL_EIGYO,xCnt)     = xWk_Haisou2(PCOL_EIGYO,xRow)		'営業所CD
								xHaisou(PCOL_HAIPTNCD,xCnt)  = xWk_Haisou2(PCOL_HAIPTNCD,xRow)	'配送ﾊﾟﾀｰﾝCD
								xHaisou(PCOL_TOUNOUKBN,xCnt) = xWk_Haisou2(PCOL_TOUNOUKBN,xRow)	'当日納品区分
								xHaisou(PCOL_HAISOUCD,xCnt)  = xWk_Haisou2(PCOL_HAISOUCD,xRow)	'配送部門CD

								'納品日
								for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
									xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									if xWk_Haisou2(xCol,xRow) = "" or isNull(xWk_Haisou2(xCol,xRow)) then 
										xTemp = xCol - 2
										if xTemp < 1 then 
											xTemp = xTemp + 7
										end if
									else
										xTemp = xWk_Haisou2(xCol,xRow)
									end if
									xTempCol = xCol - (xBWeekDay - 1) 
									if xTempCol < PCOL_NOUHIN1 then
										xTempCol = xTempCol + 7
									end if
									xHaisou(xTempCol,xCnt) = xTemp
								next
								for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
									xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									if cint(xHBDaySpan) > 7 then
										if cint(xHaisou(xCol,xCnt)) > 0 then
											xHaisou(xCol,xCnt) = cint(xHaisou(xCol,xCnt)) + 10
										end if
									end if
								next

								'①休日の設定
								for xDaySpan = 0 to 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'仕入先カレンダから該当データ抽出
									xSql = " SELECT 休日区分,日付,納品日,配送ﾊﾟﾀｰﾝCD,営業所CD "
									xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
									xSql = xSql & "   AND 日付 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
									if clng(xHaisou(PCOL_TOUNOUKBN,xCnt)) = 1 then
										xSql = xSql & " AND 休日区分=0"
									end if
									xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
									'SQL実行
									select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
										case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										case SQL_SUCCESS
											if cstr(xCalender(0,0)) ="0" then	'休日区分が0：休日は納品なし
												xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
											end if
									end select
								next

								'②納品日の一時取消(納品日の変更対応)
								for xDaySpan = 0 to 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'仕入先カレンダから例外納品日を調べる
									xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
									xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
									xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
									xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
									'SQL実行
									select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
										case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
											xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
											xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
											xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
											xSql = xSql & "   AND 日付 = '" & xCalender(2,0) & "'"
											xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
											xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
											xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
											xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
											xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
											'SQL実行
											select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
												case SQL_NG
													Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
													agintError = 99
													exit function
												case SQL_SUCCESS
													if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
													'ｶﾚﾝﾀﾞの採用				   
														'配送追加
														if xCalender(3,0) <> xCalender(2,0) then '当日発注でない
															xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
														end if
													end if
											end select
									end select
								next

								'③休日の設定(臨時配送設定)
								for xDaySpan = 0 to 6
									xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
									xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
									'仕入先カレンダから例外納品日を調べる
									xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
									xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
									xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
									xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
									xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
									xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
									xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
									xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
									xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
									'SQL実行
									select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
										case SQL_NG
											Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
											agintError = 99
											exit function
										case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
											xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
											xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
											xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
											xSql = xSql & "   AND 日付 = '" & xCalender(2,0) & "'"
											xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
											xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
											xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
											xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
											xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
											'SQL実行
											select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
												case SQL_NG
													Call csOutputLogTxt(err.number, "afGetHaisoData(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
													agintError = 99
													exit function
												case SQL_SUCCESS
													if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
													'ｶﾚﾝﾀﾞの採用				   
														'配送追加
														if xCalender(3,0) >= agstrHattyuDay AND xCalender(3,0) <> xCalender(2,0) then 'まだ発注日が過ぎていない　&　当日発注でない
															xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = WeekDay(xCalender(3,0))
															if (xHBDaySpan > 7) And (xCalender(3,0) <> agstrHattyuDay) then
																xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) + 10
															end if
														end if
													end if
											end select
									end select
								next
										
								xDaySpan = DateDiff("d",agstrBaseDay,agstrHattyuDay)
								'日付<=発注日は入力不可("0")にする
								xTemp = PCOL_NOUHIN7-(6-xDaySpan)
								if xTemp > PCOL_NOUHIN7 then
									xTemp = PCOL_NOUHIN7
								end if
								for xCol = PCOL_NOUHIN1 to xTemp
									xHaisou(xCol,xCnt) = "0"
								next
								for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
									if cint(xHaisou(xCol,xCnt)) > 0 and cint(xHaisou(xCol,xCnt)) < 8 then
										xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
										xDaySpan = cint(WeekDay(xTempDay))-cint(xHaisou(xCol,xCnt))
										if xDaySpan <= 0 then
											xDaySpan = xDaySpan + 7
										end if
										xTempDay = Format(DateAdd("d",-1*xDaySpan,xTempDay),"yyyy/mm/dd")
										if agstrHattyuDay > xTempDay then
											xHaisou(xCol,xCnt) = "0"
										end if
									end if
								next
								
								if xNow = agstrHattyuDay then
									'発注締時間の取得
									if cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xWk_Haisou2(PCOL_GYOSYA,xRow),_ 
														xWk_Haisou2(PCOL_EIGYO,xRow),agstrHattyuDay,_
														xNohinKbn,xWk_Haisou2(PCOL_HAIPTNCD,xRow),xShimeTime) = false then
										agintError = 99
										exit function
									end if

									'締時刻(切替時間考慮)
									if cstr(xKirikaeTime) >= cstr(xShimeTime) then
										xTemp = 24 + int(left(xShimeTime,2)) 
										xShimeTime = xTemp & right(xShimeTime,3)
									end if
									'締時間を過ぎている
									if xTime >= xShimeTime then
										for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN1 + 6
											if cint(xHaisou(xCol,xCnt)) = cint(xHWeekDay) then
												xHaisou(xCol,xCnt) = "0"
											end if
										next
									end if
								end if

								xCnt = xCnt + 1		'ﾊﾟﾀｰﾝ件数
							Next
							'△△△△△△△ 配送設定別ループ △△△△△△△
					End Select
				Next
				'▲▲▲▲▲▲▲ 配送パターン別ループ ▲▲▲▲▲▲▲
		End Select
	End If
	
	'正常終了
	afGetHaisoData = True

End Function

Function afCreateWK() 
'************************************************************************
'*  関数名　　: afCreateWK() 
'*  機能概要　: ワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/12 Ver 002 科目・配送部門・配送パターン対応  by toho大森
'*  　　　　　: 2005/07/13 Ver 003 金額計算時に発注入数を加味するように修正  by toho大森
'*            : 2007/08/07 Ver 004 配送データがない場合、検索結果がエラーとなるバグ修正 by 飯塚
'*            : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*            : Rev 12.2.14 店舗単価対応 by 田坂
'*            : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
	Dim xSql			'SQL
	Dim xRow			'ｶｳﾝﾀ
	Dim xCol			'ｶｳﾝﾀ
	Dim xCnt			'ｶｳﾝﾀ
	Dim xWKSyokuzai()	'食材格納
	Dim xWKSu()			'発注予定数量
	Dim xHattyuSu()		'WK挿入用
	Dim xWhere			'WHERE文
	Dim xJoin			'発注分類JOIN
	Dim xYusenNo		'優先順位
	Dim	xBaseDayTo		'基点日+6日
	Dim xHaisou		    '配送情報
	Dim xHaisouCol
	Dim xHaisouRow
	Dim xTempDiff
	Dim xStaCnt

	Dim xTanka			'単価
	Dim xIrisu			'入数

	'[xHattyuSu配列変数用添字定数]
	Const PCOL_SYOKUCD              = 0	 '[xWKSyokuzai]企業食材CD
	Const PCOL_SYOKUNM              = 1	 '[xWKSyokuzai]企業食材名称
	Const PCOL_BUNRUICD             = 2	 '[xWKSyokuzai]大分類CD
	Const PCOL_BUNRUINM             = 3	 '[xWKSyokuzai]大分類名称
	Const PCOL_YUSEN                = 4	 '[xWKSyokuzai]優先順位
	Const PCOL_GYOSYACD             = 5	 '[xWKSyokuzai]仕入先CD
	Const PCOL_GYOSYANM             = 6	 '[xWKSyokuzai]仕入先略称
	Const PCOL_KIKAKU               = 7	 '[xWKSyokuzai]規格
	Const PCOL_TANKA                = 8	 '[xWKSyokuzai]店舗売価
	Const PCOL_TANI                 = 9  '[xWKSyokuzai]単位名称
	Const PCOL_IRISU                = 10 '[xWKSyokuzai]発注入数
	Const PCOL_TORIATUKAIKAISIBI    = 11 '[xWKSyokuzai]取扱開始日
	Const PCOL_TORIATUKAISHUURYOUBI = 12 '[xWKSyokuzai]取扱終了日
	Const PCOL_SU0                  = 13 '[xWKSu]発注数量0(1列目)：添え字は～19まで
	Const PCOL_TOURUI               = 20 '[xWKSuより計算]当週累計発注数量
	Const PCOL_ZENRUI               = 21 '[xWKSu]前週累計発注数量
	Const PCOL_GOUKEI               = 22 '[xWKSuより計算]発注合計額
	Const PCOL_NOUHINFLG            = 23 '[xWKSu]発注日0(1列目)：添え字は～29まで → 納品可否の判定フラグ
	Const PCOL_GYOSYOKU             = 30 '[xWKSyokuzai]業者食材CD
	Const PCOL_HAISOUKB             = 31 '[xWKSyokuzai]配送区分
	Const PCOL_HAISOUCD             = 32 '[xWKSyokuzai]配送部門CD
	Const PCOL_FURIGAKU             = 33 '[xWKSyokuzai]振替単価
	Const PCOL_FURIKBN              = 34 '[xWKSyokuzai]振替単価適用区分
	Const PCOL_HANKBN               = 35 '[xWKSyokuzai]半製品区分
	Const PCOL_HANGENKA             = 36 '[xWKSyokuzai]半製品原価
	Const PCOL_HONBUIRI             = 37 '[xWKSyokuzai]本部入数
	Const PCOL_HAISO_PTN            = 38 '[xWKSyokuzai]配送ﾊﾟﾀｰﾝCD
	Const PCOL_EIGYOCD              = 39 '[xWKSyokuzai]営業所CD
	Const PCOL_KAMOKUCD             = 40 '[aglngKamokuCd → Request("hidKamokuCd")]科目CD
	Const PCOL_TEKIYO               = 41 '摘要区分
	Const PCOL_KAMOKU               = 42 '科目
	Const PCOL_TBUNRUICD            = 43 '[xWKSyokuzai]中分類CD
	Const PCOL_SYOKUNM_KANA         = 44 '[xWKSyokuzai]企業食材ｶﾅ名称
	Const PCOL_LAST                 = 44

	'[xWKSyokuzai配列変数用添字定数]
	Const PCOL2_KAISIBI     = 13 '開始日
	Const PCOL2_SHUURYOUBI  = 14 '終了日

On Error Resume Next

	afCreateWK = False
	
	xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
	
	'ワークテーブルの既存データを削除
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WH_週間発注入力"
	xSql = xSql & " WHERE 基点日 <> '" & agstrBaseDay & "'"
	xSql = xSql & "   AND SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'" 
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		agintError = 99
		Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
		Exit Function
	End If
	
	'☆☆☆　Satus表示
	call csSetPGSTATUS_Bar(1)
	
	'SQLの共通部分を先に作成
	if aglngHBunruiCd <> "0" then
		'発注分類CDによる絞込み
		if left(aglngHBunruiCd,1) = "G" then
			'業態ｵｰﾀﾞﾌﾞｯｸ
			xJoin = " LEFT JOIN M_店舗 "
			xJoin =	xJoin & "   ON MAIN.企業CD = M_店舗.企業CD "
			xJoin =	xJoin & "  AND MAIN.店舗CD = M_店舗.店舗CD "
			xJoin =	xJoin & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON MAIN.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
			xJoin =	xJoin & "  AND MAIN.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(aglngHBunruiCd,len(aglngHBunruiCd)-1)
			xWhere = " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		else
			xJoin = " LEFT JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 発注分類CD=" & aglngHBunruiCd & ") M_ｵｰﾀﾞﾌﾞｯｸ"
			xJoin =	xJoin & "   ON MAIN.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND MAIN.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xJoin =	xJoin & "  AND MAIN.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHBunruiCd
			xWhere = " AND M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		end if
	else
		xJoin = ""
		xWhere = ""
		xYusenNo = "0"
	end if
	'WHERE文作成
	if aglngBunruiCd <> "NOSELECT" then
		xWhere = xWhere & " AND MAIN.大分類CD = " & aglngBunruiCd
	end if		
	if trim(Request("txtSyokuzai")) <> "" then
		xWhere = xWhere & " AND (MAIN.企業食材名称 like '%" & Request("txtSyokuzai") & "%' OR MAIN.企業食材ｶﾅ名称 like '%" & cfConvertToHanKana(Request("txtSyokuzai")) & "%') "
	end if		
	
	'食材の取得(発行)
	xSql = ""
	xSql = xSql & "SELECT MAIN.企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , MAIN.大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "     , " & xYusenNo
	'                   配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & "     , CASE WHEN MAIN.配送部門CD <> 0 " 
	xSql = xSql & "            THEN (CASE WHEN " & agintTenpoKbn & " = 2"
	'                                     配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "                       THEN MAIN.仕入先CD"
	xSql = xSql & "                       ELSE 0"
	xSql = xSql & "                   END )" 
	xSql = xSql & "            ELSE MAIN.仕入先CD"
	xSql = xSql & "        END AS 仕入先CD " 
	xSql = xSql & "     , CASE WHEN MAIN.配送部門CD <> 0 " 
	xSql = xSql & "            THEN (CASE WHEN " & agintTenpoKbn & " = 2"
	'                                     配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "                       THEN M_企業仕入先.仕入先略称 " 
	xSql = xSql & "                       ELSE 配送部門名"
	xSql = xSql & "                   END )" 
	xSql = xSql & "            ELSE M_企業仕入先.仕入先略称"
	xSql = xSql & "        END AS 仕入先略称" 
	xSql = xSql & "     , MAIN.規格"

    xSql = xSql & "     , CASE "
    xSql = xSql & "         WHEN ISNULL(MAIN.新単価開始日, '9999/99/99') > '" & agstrBaseDay & "' "
    xSql = xSql & "         THEN DBO.FN_GETTENPOSHIIRETANKA( "
    xSql = xSql & "             MAIN.本部旧売価"
    xSql = xSql & "             , MAIN.店舗旧売価"
    xSql = xSql & "             , MAIN.店舗単価適用ﾌﾗｸﾞ"
    xSql = xSql & "             , VM_店舗仕入単価設定.UP率"
    xSql = xSql & "             , VM_店舗仕入単価設定.UP額"
    xSql = xSql & "             , VM_店舗仕入単価端数設定.端数処理区分"
    xSql = xSql & "             , VM_店舗仕入単価端数設定.端数桁数"
    xSql = xSql & "         ) "
    xSql = xSql & "         WHEN ISNULL(MAIN.新単価開始日, '9999/99/99') <= '" & agstrBaseDay & "' "
    xSql = xSql & "         THEN DBO.FN_GETTENPOSHIIRETANKA( "
    xSql = xSql & "             MAIN.本部新売価"
    xSql = xSql & "             , MAIN.店舗新売価"
    xSql = xSql & "             , MAIN.店舗単価適用ﾌﾗｸﾞ"
    xSql = xSql & "             , VM_店舗仕入単価設定.UP率"
    xSql = xSql & "             , VM_店舗仕入単価設定.UP額"
    xSql = xSql & "             , VM_店舗仕入単価端数設定.端数処理区分"
    xSql = xSql & "             , VM_店舗仕入単価端数設定.端数桁数"
    xSql = xSql & "         ) "
    xSql = xSql & "         ELSE 0 "
    xSql = xSql & "         END 店舗売価"

	xSql = xSql & "     , M_発注単位.単位名称"
	xSql = xSql & "     , 発注入数"
	xSql = xSql & "     , MAIN.取扱開始日"
	xSql = xSql & "     , MAIN.取扱終了日"
	xSql = xSql & "     , MAIN.開始日"
	xSql = xSql & "     , MAIN.終了日"
	xSql = xSql & "     , MAIN.業者食材CD"
	'                     配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & "     , CASE WHEN MAIN.配送部門CD <> 0 " 
	xSql = xSql & "            THEN (CASE WHEN " & agintTenpoKbn & " = 2"
	'                                     配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "                       THEN 0 " 
	xSql = xSql & "                       ELSE MAIN.配送区分"
	xSql = xSql & "                   END )" 
	xSql = xSql & "            ELSE MAIN.配送区分"
	xSql = xSql & "        END AS 配送区分" 
	xSql = xSql & "     , MAIN.配送部門CD " 
	xSql = xSql & "     , 振替単価 " 
	xSql = xSql & "     , 振替単価適用区分 " 
	xSql = xSql & "     , MAIN.半製品区分,MAIN.半製品原価 "
	xSql = xSql & "     , MAIN.本部入数 "
	xSql = xSql & "     , CASE WHEN MAIN.配送部門CD <> 0 " 
	'                          配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "            THEN MAIN.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "            ELSE MAIN.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝCD " 
	xSql = xSql & "     , IsNull(M_摘要管理.摘要区分, 0)"
	xSql = xSql & "     , M_大分類.科目CD"
	xSql = xSql & "     , MAIN.中分類CD "
	xSql = xSql & "     , 企業食材ｶﾅ名称"
	xSql = xSql & "  FROM (SELECT * FROM VM_店舗使用食材一覧 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") AS MAIN"
	xSql = xSql & "  LEFT JOIN M_企業仕入先 "
	xSql = xSql & "    ON MAIN.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND MAIN.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "  LEFT JOIN M_単位 M_発注単位"
	xSql = xSql & "    ON MAIN.発注単位 = M_発注単位.単位CD"
	xSql = xSql & "  LEFT JOIN M_大分類 M_大分類"
	xSql = xSql & "    ON MAIN.企業CD = M_大分類.企業CD"
	xSql = xSql & "   AND MAIN.大分類CD = M_大分類.大分類CD" & xJoin
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,'(配送)' + 店舗名称 配送部門名 FROM M_店舗 WHERE 店舗区分=2) WK_配送部門"
	xSql = xSql & "    ON MAIN.企業CD = WK_配送部門.企業CD"
	xSql = xSql & "   AND MAIN.配送部門CD = WK_配送部門.配送部門CD" 
	xSql = xSql & "  LEFT JOIN WH_週間発注入力"
	xSql = xSql & "    ON MAIN.企業CD = WH_週間発注入力.企業CD"
	xSql = xSql & "   AND MAIN.店舗CD = WH_週間発注入力.店舗CD"
	xSql = xSql & "   AND MAIN.企業食材CD = WH_週間発注入力.食材CD"
	xSql = xSql & "   AND CASE WHEN MAIN.配送部門CD <> 0 " 
	xSql = xSql & "            THEN (CASE WHEN " & agintTenpoKbn & " = 2"
	xSql = xSql & "                       THEN MAIN.仕入先CD"
	xSql = xSql & "                       ELSE 0"
	xSql = xSql & "                   END )" 
	xSql = xSql & "            ELSE MAIN.仕入先CD"
	xSql = xSql & "        END = WH_週間発注入力.仕入先CD"
	xSql = xSql & "   AND WH_週間発注入力.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND WH_週間発注入力.作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "  LEFT JOIN M_摘要管理 "
	xSql = xSql & "    ON MAIN.企業CD = M_摘要管理.企業CD"
	xSql = xSql & "   AND MAIN.仕入先CD = M_摘要管理.仕入先CD"

    xSql = xSql & "  LEFT JOIN VM_店舗仕入単価設定 "
    xSql = xSql & "     ON MAIN.企業CD = VM_店舗仕入単価設定.企業CD "
    xSql = xSql & "     AND MAIN.店舗CD = VM_店舗仕入単価設定.店舗CD "
    xSql = xSql & "     AND MAIN.企業食材CD = VM_店舗仕入単価設定.企業食材CD "
    xSql = xSql & "     AND VM_店舗仕入単価設定.開始日 <= '" & agstrBaseDay & "' "
    xSql = xSql & "     AND VM_店舗仕入単価設定.終了日 > '" & agstrBaseDay & "' "
    xSql = xSql & "     AND MAIN.仕入先CD = VM_店舗仕入単価設定.仕入先CD "
    xSql = xSql & "  LEFT JOIN VM_店舗仕入単価端数設定 "
    xSql = xSql & "     ON MAIN.企業CD = VM_店舗仕入単価端数設定.企業CD "
    xSql = xSql & "     AND MAIN.店舗CD = VM_店舗仕入単価端数設定.店舗CD "

	xSql = xSql & " WHERE MAIN.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND MAIN.店舗CD = " & aglngTenpoCd
	xSql = xSql & "   AND WH_週間発注入力.食材CD IS NULL "
	xSql = xSql & "   AND MAIN.終了日 > '" & agstrBaseDay & "'"
	xSql = xSql & "   AND MAIN.開始日 <= '" & xBaseDayTo & "'"
	xSql = xSql & "   AND MAIN.取扱開始日 <= '" & xBaseDayTo & "'"
	xSql = xSql & "   AND MAIN.取扱終了日 >= '" & agstrBaseDay & "'"
	xSql = xSql & xWhere
	If CCur(aglngGyosyaCd) <> 0 Then
		xSql = xSql & "   AND CASE WHEN MAIN.配送部門CD <> 0 " 
		xSql = xSql & "            THEN MAIN.配送部門CD " 
		xSql = xSql & "            ELSE MAIN.仕入先CD"
		xSql = xSql & "        END = " & aglngGyosyaCd
	End If
	xSql = xSql & " ORDER BY 6,1"
	'Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Debug", "ghf110")
	
	'SQL実行	   
	Select Case cfMkArraySearchData(xSql, xCnt, xWKSyokuzai, False)
		Case SQL_DATA_NONE
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(19)
			afCreateWK = True
			Exit Function
		Case SQL_NG	
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(19)
			Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = SQL_NG
			Exit Function
	End Select

	'☆☆☆　Satus表示
	Call csSetPGSTATUS_Bar(1)

	'◆ワークテーブル格納用配列の定義◆
	Redim Preserve xHattyuSu(PCOL_LAST, xCnt - 1)
	For xRow = 0 To xCnt - 1
		'xWKSyokuzai配列の1列目から入数の列までxHattyuSu配列に格納
		'  企業食材CD／企業食材名称／大分類CD／大分類名称／優先順位／
		'  仕入先CD／仕入先略称／規格／店舗新売価／単位名称／発注入数
		For xCol = 0 To PCOL_IRISU
			xHattyuSu(xCol,xRow) = xWKSyokuzai(xCol,xRow)
		Next

		xHattyuSu(PCOL_GYOSYOKU, xRow) = xWKSyokuzai(PCOL_IRISU+5, xRow)	'業者食材CD

        '取扱開始日(取扱開始日 or 開始日で遅い日付を利用)
 		if xWKSyokuzai(PCOL_TORIATUKAIKAISIBI,xRow) < xWKSyokuzai(PCOL2_KAISIBI,xRow) then
 			xHattyuSu(PCOL_TORIATUKAIKAISIBI,xRow) =  xWKSyokuzai(PCOL2_KAISIBI,xRow)
 		else
 			xHattyuSu(PCOL_TORIATUKAIKAISIBI,xRow) =  xWKSyokuzai(PCOL_TORIATUKAIKAISIBI,xRow)
 		end if

        '取扱終了日(取扱終了日 or 終了日-1日で早い日付を利用)
 		If xWKSyokuzai(PCOL_TORIATUKAISHUURYOUBI,xRow) < xWKSyokuzai(PCOL2_SHUURYOUBI,xRow) then
 			xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow) =  xWKSyokuzai(PCOL_TORIATUKAISHUURYOUBI,xRow)
 		Else
            If xWKSyokuzai(PCOL2_SHUURYOUBI,xRow) = "9999/99/99" then
                xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow) =  xWKSyokuzai(PCOL_TORIATUKAISHUURYOUBI,xRow)
            Else
 			    xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow) = Format(DateAdd("d",-1,xWKSyokuzai(PCOL2_SHUURYOUBI,xRow)),"yyyy/mm/dd")
            End If
 		End If

		'ZEROｾｯﾄ
		'xWKSu配列の1列目から6列目までxHattyuSu配列に格納
		for xCol = 0 to 6
			xHattyuSu(xCol+PCOL_SU0,xRow) = 0	'発注数量
			xHattyuSu(xCol+23,xRow) = ""				'発注日
		next
		xHattyuSu(PCOL_ZENRUI,xRow) = 0				'前回予定数量

		xHattyuSu(PCOL_HAISOUKB,xRow)  = xWKSyokuzai(PCOL_IRISU+6,xRow)	'配送区分
		xHattyuSu(PCOL_HAISOUCD,xRow)  = xWKSyokuzai(PCOL_IRISU+7,xRow)	'配送部門CD
		xHattyuSu(PCOL_FURIGAKU,xRow)  = xWKSyokuzai(PCOL_IRISU+8,xRow)	'振替単価
		xHattyuSu(PCOL_FURIKBN,xRow)   = xWKSyokuzai(PCOL_IRISU+9,xRow)	'振替単価適用区分
		xHattyuSu(PCOL_HANKBN,xRow)    = xWKSyokuzai(PCOL_IRISU+10,xRow)'半製品区分
		xHattyuSu(PCOL_HANGENKA,xRow)  = xWKSyokuzai(PCOL_IRISU+11,xRow)'半製品原価
		xHattyuSu(PCOL_HONBUIRI,xRow)  = xWKSyokuzai(PCOL_IRISU+12,xRow)'本部入数
		xHattyuSu(PCOL_HAISO_PTN,xRow) = xWKSyokuzai(PCOL_IRISU+13,xRow)'配送ﾊﾟﾀｰﾝCD
		xHattyuSu(PCOL_KAMOKUCD,xRow)  = xWKSyokuzai(PCOL_IRISU+15,xRow)'科目CD
		xHattyuSu(PCOL_TBUNRUICD,xRow)  = xWKSyokuzai(PCOL_IRISU+16,xRow)'中分類CD
		xHattyuSu(PCOL_SYOKUNM_KANA,xRow)  = xWKSyokuzai(PCOL_IRISU+17,xRow)'企業食材ｶﾅ名称
		if xHattyuSu(PCOL_HAISOUCD,xRow)<>"0" then	
			xHattyuSu(PCOL_TEKIYO,xRow) = 0
		else
			xHattyuSu(PCOL_TEKIYO,xRow) = xWKSyokuzai(PCOL_IRISU+14,xRow)	'適用区分
		end if
	next


	'◆配送データ取得◆
	If Not afGetHaisoData(xHaisou) Then
		'agintErrorにエラーコード代入済み
		Exit Function
	End If
	'配送データがなかった場合、関数を抜ける
	If Not isArray(xHaisou) Then
		agintError = SQL_DATA_NONE
		Exit Function
	End If
	
	xStaCnt=0
	For xRow = 0 To xCnt - 1
		'処理の経過ステータス表示
		if xCnt/8*xStaCnt<xRow then
			call csSetPGSTATUS_Bar(1)
			xStaCnt=xStaCnt+1
		end if

		'配送ﾊﾟﾀｰﾝ(配送部門CD含む)のマッチングチェック
		if isArray(xHaisou) then
			for xHaisouRow = 0 to ubound(xHaisou,2)
				'配送ﾊﾟﾀｰﾝが一致したﾃﾞｰﾀのみ処理
				if clng(xHaisou(10,xHaisouRow))=clng(xHattyuSu(PCOL_HAISO_PTN,xRow)) And _
				   clng(xHaisou(12,xHaisouRow))=clng(xHattyuSu(PCOL_HAISOUCD,xRow))  And _
				   (ccur(xHaisou(0,xHaisouRow))=ccur(xHattyuSu(PCOL_GYOSYACD,xRow))  or ccur(xHaisou(0,xHaisouRow))=0) then
					exit for
				end if
			next
			'見つからない場合はエラー
			if xHaisouRow > ubound(xHaisou,2) then
				for xHaisouCol = 2 to 8
					xHattyuSu(xHaisouCol+21,xRow) = 0
				next
				'その他項目値の格納
				xHattyuSu(PCOL_EIGYOCD,xRow)   = 0	'営業所CD
				xHattyuSu(PCOL_HAISOUCD,xRow)  = 0	'配送部門CD
				xHattyuSu(PCOL_GYOSYACD,xRow)  = 0	'仕入先CD
			else
				'配送データから納品可否フラグ値を格納
				for xHaisouCol = 2 to 8
					'配送日の格納 ⇒ 週間発注では発注日がNOT NULLは発注締済みとなる
					if xHattyuSu(xHaisouCol+21,xRow)="" or isNull(xHattyuSu(xHaisouCol+21,xRow)) then
						xHattyuSu(xHaisouCol+21,xRow) = xHaisou(xHaisouCol,xHaisouRow)
					else
						xHattyuSu(xHaisouCol+21,xRow) = 0
					end if
				next
				'その他項目値の格納
				xHattyuSu(PCOL_EIGYOCD,xRow)   = xHaisou(1,xHaisouRow)	'営業所CD
				xHattyuSu(PCOL_HAISO_PTN,xRow) = xHaisou(10,xHaisouRow)	'配送ﾊﾟﾀｰﾝCD
				xHattyuSu(PCOL_HAISOUCD,xRow)  = xHaisou(12,xHaisouRow)	'配送部門CD
			end if
		end if

		'開始日考慮
		if agstrBaseDay < xHattyuSu(PCOL_TORIATUKAIKAISIBI,xRow) then
			xTempDiff = DateDiff("d",agstrBaseDay,xHattyuSu(PCOL_TORIATUKAIKAISIBI,xRow)) - 1
			for xHaisouCol = PCOL_NOUHINFLG to PCOL_NOUHINFLG + xTempDiff
				if xHaisouCol > PCOL_NOUHINFLG + 6 then Exit for
				xHattyuSu(xHaisouCol,xRow) = "-1"	'納品対象外
			next
		end if
		'終了日考慮
		if xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow) < xBaseDayTo then
			xTempDiff = DateDiff("d",xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow),xBaseDayTo) - 1
			for xHaisouCol = PCOL_NOUHINFLG + 6 to PCOL_NOUHINFLG + 6 - xTempDiff step -1
				if xHaisouCol < PCOL_NOUHINFLG then Exit for
				xHattyuSu(xHaisouCol,xRow) = "-1"	'納品対象外
			next
		end if

		'集計項目の初期化
		xHattyuSu(PCOL_GOUKEI,xRow) = 0		'発注合計額
		xHattyuSu(PCOL_TOURUI,xRow) = 0		'当週発注数量
		for xHaisouCol = 0 to 6
			'納品対象外の日の判定
			if cint(xHattyuSu(PCOL_NOUHINFLG+xHaisouCol,xRow)) = -1 then
				xHattyuSu(PCOL_SU0+xHaisouCol,xRow) = 0
			end if
		next

		'半製品の判定
		if xHattyuSu(PCOL_HANKBN,xRow)="1" then
			xTanka = xHattyuSu(PCOL_HANGENKA,xRow)
		else
			xTanka = xHattyuSu(PCOL_TANKA,xRow)
		end if
						
		'配送部門ﾁｪｯｸ(配送部門CD<>0 AND 配送部門CD<>検索店舗CD)
		if clng(xHattyuSu(PCOL_HAISOUCD,xRow)) <> 0 _
			and clng(xHattyuSu(PCOL_HAISOUCD,xRow)) <> clng(aglngTenpoCd) then
			'振替単価計算
			select case cint(xHattyuSu(PCOL_FURIKBN,xRow))
			case 0		'UP率
				xTanka = ccur(xTanka)*(1+ccur(xHattyuSu(PCOL_FURIGAKU,xRow))/100)		
			case 1		'UP額
				xTanka = ccur(xTanka)+ccur(xHattyuSu(PCOL_FURIGAKU,xRow))		
			case else	'固定金額
				xTanka = xHattyuSu(PCOL_FURIGAKU,xRow)	'店舗単価
			end select

			xIrisu = xHattyuSu(PCOL_HONBUIRI,xRow)		'本部入数
		else
			xIrisu = xHattyuSu(PCOL_IRISU,xRow)			'発注入数
		end if

		'発注合計額の計算 → 入数追加
		xHattyuSu(PCOL_GOUKEI,xRow)=FormatNumber(ccur(xHattyuSu(PCOL_TOURUI,xRow))*ccur(xIrisu)*ccur(xTanka),0,,,0)
		
		'ワークデータ追加 ※配送部門CDか仕入先CDがある場合
		If CLng(xHattyuSu(PCOL_HAISOUCD, xRow)) <> 0 Or CLng(xHattyuSu(PCOL_GYOSYACD, xRow)) <> 0 Then
			xSql = " INSERT INTO WH_週間発注入力 ("
			xSql = xSql & " SESSIONID,作成日時,企業CD,店舗CD,部門CD,基点日"
			xSql = xSql & ",食材CD,食材名,食材ｶﾅ名,規格,入数,発注量0"
			xSql = xSql & ",発注量1,発注量2,発注量3,発注量4,発注量5"
			xSql = xSql & ",発注量6,前週累計,単価,金額,仕入先CD"
			xSql = xSql & ",仕入先名,大分類CD,大分類名,中分類CD,優先順位,発注単位"
			xSql = xSql & ",開始日,終了日,納品日0,納品日1,納品日2"
			xSql = xSql & ",納品日3,納品日4,納品日5,納品日6,業者食材CD"
			xSql = xSql & ",営業所CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,摘要区分,科目CD"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & agstrSessionID & "','" & agstrWkTime & "'," & aglngKigyoCd
			xSql = xSql & ","  & aglngTenpoCd & "," & aglngBumonCd & ",'" & agstrBaseDay & "'"
			xSql = xSql & ",'" & xHattyuSu(PCOL_SYOKUCD,xRow) & "','"& xHattyuSu(PCOL_SYOKUNM,xRow) & "','"& xHattyuSu(PCOL_SYOKUNM_KANA,xRow) & "'"
			xSql = xSql & ",'" & xHattyuSu(PCOL_KIKAKU,xRow)  & "'," & xIrisu
			xSql = xSql & ","  & xHattyuSu(PCOL_SU0,xRow)     & ","  & xHattyuSu(PCOL_SU0+1,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_SU0+2,xRow)   & ","  & xHattyuSu(PCOL_SU0+3,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_SU0+4,xRow)   & ","  & xHattyuSu(PCOL_SU0+5,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_SU0+6,xRow)   & ","  & xHattyuSu(PCOL_ZENRUI,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_TANKA,xRow)   & ","  & xHattyuSu(PCOL_GOUKEI,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_GYOSYACD,xRow)    & ",'"  & xHattyuSu(PCOL_GYOSYANM,xRow)
			xSql = xSql & "'," & xHattyuSu(PCOL_BUNRUICD,xRow)    & ",'"  & xHattyuSu(PCOL_BUNRUINM,xRow)
			xSql = xSql & "'," & xHattyuSu(PCOL_TBUNRUICD,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_YUSEN,xRow)       & ",'"  & xHattyuSu(PCOL_TANI,xRow) & "'"
			xSql = xSql & ",'" & xHattyuSu(PCOL_TORIATUKAIKAISIBI,xRow)    & "','" & xHattyuSu(PCOL_TORIATUKAISHUURYOUBI,xRow) & "'"
			xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG,xRow)   & ","   & xHattyuSu(PCOL_NOUHINFLG+1,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+2,xRow) & ","   & xHattyuSu(PCOL_NOUHINFLG+3,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+4,xRow) & ","   & xHattyuSu(PCOL_NOUHINFLG+5,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+6,xRow) & ",'"  & xHattyuSu(PCOL_GYOSYOKU,xRow)
			xSql = xSql & "'," & xHattyuSu(PCOL_EIGYOCD,xRow)     & ","   & xHattyuSu(PCOL_HAISOUCD,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_HAISO_PTN,xRow) & ","  & xHattyuSu(PCOL_TEKIYO,xRow)
			xSql = xSql & ","  & xHattyuSu(PCOL_KAMOKUCD,xRow) & ")"
			'Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Debug", "ghf110")
			
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
				agintError = SQL_NG
				Exit Function
			End If
		End If
		
	Next
	
	'日別のデータ更新
	For xCol=0 to 6
		xSql = ""
		xSql = xSql & "UPDATE WH_週間発注入力 "
		xSql = xSql & "   SET 発注量"   & xCol & " = IsNull(WK_発注予定.発注予定数量,0)"
		xSql = xSql & "     , 納品日"   & xCol & " = CASE WHEN IsNull(WK_発注予定.発注日,'')='' THEN (CASE WHEN IsNull(M_店休日.年月日,'')='' THEN WH_週間発注入力.納品日" & xCol & " ELSE 0 END) ELSE 0 END "
		xSql = xSql & "     , 摘要CD"   & xCol & " = IsNull(WK_発注予定.摘要CD,0)"
		xSql = xSql & "     , 摘要名称" & xCol & " = IsNull(WK_発注予定.摘要名称,'')"
		xSql = xSql & "     , 摘要文言" & xCol & " = IsNull(WK_発注予定.摘要文言,'')"
		xSql = xSql & "     , 金額 = 金額 + IsNull(WK_発注予定.発注予定金額,0)"
		xSql = xSql & "  FROM WH_週間発注入力"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT H_発注予定F.企業CD"
		xSql = xSql & "             , H_発注予定F.店舗CD"
		xSql = xSql & "             , H_発注予定F.部門CD"
		xSql = xSql & "             , H_発注予定F.仕入先CD"
		xSql = xSql & "             , H_発注予定F.企業食材CD"
		xSql = xSql & "             , H_発注予定F.発注予定数量"
		xSql = xSql & "             , H_発注予定F.発注予定金額"
		xSql = xSql & "             , H_発注予定F.発注日"
		xSql = xSql & "             , H_発注予定F.納品日"
		xSql = xSql & "             , H_発注予定F.摘要CD"
		xSql = xSql & "             , M_摘要名称.摘要名称"
		xSql = xSql & "             , H_発注予定F.摘要文言"
		xSql = xSql & "             , CASE WHEN H_発注予定F.科目CD=0 THEN M_大分類.科目CD ELSE H_発注予定F.科目CD END 科目CD"		
		xSql = xSql & "          FROM H_発注予定F"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業食材"
		xSql = xSql & "            ON H_発注予定F.企業CD=M_企業食材.企業CD"
		xSql = xSql & "           AND H_発注予定F.企業食材CD=M_企業食材.企業食材CD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "                M_大分類"
		xSql = xSql & "            ON M_企業食材.企業CD=M_大分類.企業CD"
		xSql = xSql & "           AND M_企業食材.大分類CD=M_大分類.大分類CD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "                M_摘要名称"
		xSql = xSql & "            ON H_発注予定F.企業CD=M_摘要名称.企業CD"
		xSql = xSql & "           AND H_発注予定F.仕入先CD=M_摘要名称.仕入先CD"
		xSql = xSql & "           AND H_発注予定F.摘要CD=M_摘要名称.摘要CD"		
		xSql = xSql & "         WHERE H_発注予定F.企業CD=" & aglngKigyoCd
		xSql = xSql & "           AND H_発注予定F.店舗CD=" & aglngTenpoCd 
		xSql = xSql & "           AND H_発注予定F.部門CD=" & aglngBumonCd
		xSql = xSql & "           AND H_発注予定F.納品日='" & Format(DateAdd("d",xCol,agstrBaseDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "           AND (   H_発注予定F.科目CD = " & aglngKamokuCd
		xSql = xSql & "                OR (    H_発注予定F.科目CD = 0"
		xSql = xSql & "                    AND M_大分類.科目CD = " & aglngKamokuCd
		xSql = xSql & "                   )"
		xSql = xSql & "               )"
		xSql = xSql & "       ) WK_発注予定"
		xSql = xSql & "    ON WH_週間発注入力.企業CD = WK_発注予定.企業CD"
		xSql = xSql & "   AND WH_週間発注入力.店舗CD = WK_発注予定.店舗CD"
		xSql = xSql & "   AND WH_週間発注入力.部門CD = WK_発注予定.部門CD"
		xSql = xSql & "   AND WH_週間発注入力.仕入先CD = WK_発注予定.仕入先CD"
		xSql = xSql & "   AND WH_週間発注入力.食材CD = WK_発注予定.企業食材CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_店休日"
		xSql = xSql & "         WHERE 納品区分=1"
		xSql = xSql & "           AND M_店休日.年月日='" & Format(DateAdd("d",xCol,agstrBaseDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "       ) M_店休日"
		xSql = xSql & "    ON WH_週間発注入力.企業CD = M_店休日.企業CD"
		xSql = xSql & "   AND WH_週間発注入力.店舗CD = M_店休日.店舗CD"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
		xSql = xSql & "   AND 更新ﾌﾗｸﾞ  = 0"
		xSql = xSql & "   AND 納品日" & xCol & "<>-1"
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = SQL_NG
			Exit Function
		End If
		
		'☆☆☆　Satus表示
		call csSetPGSTATUS_Bar(1)
		
	Next
	
	'基点日の前日発注量更新
	xSql = ""
	xSql = xSql & "UPDATE WH_週間発注入力"
	xSql = xSql & "   SET 発注量 = IsNull(WK_発注予定.発注予定数量,0)"
	xSql = xSql & "  FROM WH_週間発注入力"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT H_発注予定F.企業CD"
	xSql = xSql & "             , H_発注予定F.店舗CD"
	xSql = xSql & "             , H_発注予定F.部門CD"
	xSql = xSql & "             , H_発注予定F.仕入先CD"
	xSql = xSql & "             , H_発注予定F.企業食材CD"
	xSql = xSql & "             , H_発注予定F.発注予定数量"
	xSql = xSql & "             , CASE WHEN H_発注予定F.科目CD=0 THEN M_大分類.科目CD ELSE H_発注予定F.科目CD END 科目CD"
	xSql = xSql & "          FROM H_発注予定F"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_企業食材"
	xSql = xSql & "            ON H_発注予定F.企業CD=M_企業食材.企業CD"
	xSql = xSql & "           AND H_発注予定F.企業食材CD=M_企業食材.企業食材CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_大分類"
	xSql = xSql & "            ON M_企業食材.企業CD=M_大分類.企業CD"
	xSql = xSql & "           AND M_企業食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & "         WHERE H_発注予定F.企業CD=" & aglngKigyoCd
	xSql = xSql & "           AND H_発注予定F.店舗CD=" & aglngTenpoCd 
	xSql = xSql & "           AND H_発注予定F.部門CD=" & aglngBumonCd 
	xSql = xSql & "           AND H_発注予定F.納品日='" & Format(DateAdd("d",-1,agstrBaseDay),"yyyy/mm/dd") & "'"
	xSql = xSql & "           AND (   H_発注予定F.科目CD = " & aglngKamokuCd
	xSql = xSql & "                OR (    H_発注予定F.科目CD = 0"
	xSql = xSql & "                    AND M_大分類.科目CD = " & aglngKamokuCd
	xSql = xSql & "                   )"
	xSql = xSql & "               )"
	xSql = xSql & "       ) WK_発注予定"
	xSql = xSql & "    ON WH_週間発注入力.企業CD=WK_発注予定.企業CD"
	xSql = xSql & "   AND WH_週間発注入力.店舗CD=WK_発注予定.店舗CD"
	xSql = xSql & "   AND WH_週間発注入力.部門CD=WK_発注予定.部門CD"
	xSql = xSql & "   AND WH_週間発注入力.仕入先CD=WK_発注予定.仕入先CD"
	xSql = xSql & "   AND WH_週間発注入力.食材CD=WK_発注予定.企業食材CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "   AND 更新ﾌﾗｸﾞ = 0"
	xSql = xSql & "   AND 納品日 <> -1"
	'SQL実行
	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
		agintError = SQL_NG
		exit function
	end if

	'前週実績/更新ﾌﾗｸﾞの更新
	xSql = ""
	xSql = xSql & "UPDATE WH_週間発注入力"
	xSql = xSql & "   SET 前週累計 = IsNull(WK_発注予定.前週発注量,0)"
	xSql = xSql & "     , 更新ﾌﾗｸﾞ = 1"
	xSql = xSql & "  FROM WH_週間発注入力"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT H_発注予定F.企業CD"
	xSql = xSql & "             , H_発注予定F.店舗CD"
	xSql = xSql & "             , H_発注予定F.部門CD"
	xSql = xSql & "             , H_発注予定F.仕入先CD"
	xSql = xSql & "             , H_発注予定F.企業食材CD"
	xSql = xSql & "             , SUM(H_発注予定F.発注予定数量) 前週発注量"
	xSql = xSql & "             , CASE WHEN H_発注予定F.科目CD=0 THEN M_大分類.科目CD ELSE H_発注予定F.科目CD END 科目CD"
	xSql = xSql & "          FROM H_発注予定F"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_企業食材"
	xSql = xSql & "            ON H_発注予定F.企業CD = M_企業食材.企業CD"
	xSql = xSql & "           AND H_発注予定F.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_大分類"
	xSql = xSql & "            ON M_企業食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "           AND M_企業食材.大分類CD = M_大分類.大分類CD"
	xSql = xSql & "         WHERE H_発注予定F.企業CD = " & aglngKigyoCd
	xSql = xSql & "           AND H_発注予定F.店舗CD = " & aglngTenpoCd 
	xSql = xSql & "           AND H_発注予定F.部門CD = " & aglngBumonCd 
	xSql = xSql & "           AND H_発注予定F.納品日 >= '" & Format(DateAdd("d",-7,agstrBaseDay),"yyyy/mm/dd") & "'"
	xSql = xSql & "           AND H_発注予定F.納品日 <= '" & Format(DateAdd("d",-1,agstrBaseDay),"yyyy/mm/dd") & "'"
	xSql = xSql & "           AND (   H_発注予定F.科目CD = " & aglngKamokuCd
	xSql = xSql & "                OR (    H_発注予定F.科目CD = 0"
	xSql = xSql & "                    AND M_大分類.科目CD = " & aglngKamokuCd
	xSql = xSql & "                   )"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               H_発注予定F.企業CD"
	xSql = xSql & "             , H_発注予定F.店舗CD"
	xSql = xSql & "             , H_発注予定F.部門CD"
	xSql = xSql & "             , H_発注予定F.仕入先CD"
	xSql = xSql & "             , H_発注予定F.企業食材CD"
	xSql = xSql & "             , CASE WHEN H_発注予定F.科目CD=0 THEN M_大分類.科目CD ELSE H_発注予定F.科目CD END"
	xSql = xSql & "       ) WK_発注予定"
	xSql = xSql & "    ON WH_週間発注入力.企業CD = WK_発注予定.企業CD"
	xSql = xSql & "   AND WH_週間発注入力.店舗CD = WK_発注予定.店舗CD"
	xSql = xSql & "   AND WH_週間発注入力.部門CD = WK_発注予定.部門CD"
	xSql = xSql & "   AND WH_週間発注入力.仕入先CD = WK_発注予定.仕入先CD"
	xSql = xSql & "   AND WH_週間発注入力.食材CD = WK_発注予定.企業食材CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "   AND 更新ﾌﾗｸﾞ = 0"
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afCreateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
		agintError = SQL_NG
		Exit Function
	End If
	
	'☆☆☆　Satus表示
	For xRow = xStaCnt To 7
		Call csSetPGSTATUS_Bar(1)
	Next
	
	'正常終了
	afCreateWK = True
	
End Function

Function afUpdateWK() 
'************************************************************************
'*  関数名　　: afUpdateWK() 
'*  版数　　　: 001
'*  機能概要　: ワークデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/13 Ver 002 金額計算時に発注入数を加味するように修正  by toho大森
'************************************************************************
	Dim xSql		'SQL
	Dim xResult		'検索結果
	Dim xRow		'ｶｳﾝﾀ
	Dim xIdx		'ｶｳﾝﾀ
	Dim xHattyuSu()
	Dim xTempSu

On Error Resume Next

	afUpdateWK = False
	
	'表示件数取得
	xTempSu = Split(Request("hidSyokuzaiCD"),",")
	'配列定義
	Redim Preserve xHattyuSu(11, UBound(xTempSu))
	
	'食材CDｾｯﾄ
	For xRow = 0 To UBound(xHattyuSu,2)
		xHattyuSu(7,xRow) = Trim(xTempSu(xRow))
	Next
	'仕入先CDｾｯﾄ
	xTempSu = Split(Request("hidShiireCd"),",")
	For xRow = 0 To UBound(xHattyuSu, 2)
		xHattyuSu(9,xRow) = CCur(Trim(xTempSu(xRow)))
	Next
	'仕入先食材CDｾｯﾄ
	xTempSu = Split(Request("hidGSyokuzaiCD"),",")
	For xRow = 0 To UBound(xHattyuSu, 2)
		xHattyuSu(10,xRow) = CStr(Trim(xTempSu(xRow)))
	Next
	'単価ｾｯﾄ
	xTempSu = Split(Request("hidTanka"),",")
	For xRow = 0 To UBound(xHattyuSu, 2)
		xHattyuSu(8,xRow) = Trim(xTempSu(xRow))
	Next
	'入数ｾｯﾄ
	xTempSu = Split(Request("hidIrisu"),",")
	For xRow = 0 To UBound(xHattyuSu, 2)
		xHattyuSu(11,xRow) = Trim(xTempSu(xRow))
	Next
	'数量ｾｯﾄ
	For xIdx = 0 To 6
		If UBound(xHattyuSu,2) = 0 Then
			If Trim(Request("txtSu" & xIdx)) = "" Then
				xHattyuSu(xIdx,0) = 0
			Else
				xHattyuSu(xIdx,0) = CCur(Request("txtSu" & xIdx))
			End If
		Else		
			xTempSu = Split(Request("txtSu" & xIdx),",")
			For xRow = 0 To UBound(xHattyuSu, 2)
				If Trim(xTempSu(xRow)) = "" Then
					xHattyuSu(xIdx,xRow) = 0
				Else
					xHattyuSu(xIdx,xRow) = CCur(xTempSu(xRow))
				End If
			Next
		End If
	Next
	
	'**** トランザクション ****
	objConn.beginTrans
	
	For xRow = 0 To UBound(xHattyuSu, 2)
		xSql = ""
		xSql = xSql & "UPDATE WH_週間発注入力"
		xSql = xSql & "   SET 発注量0 = " & xHattyuSu(0,xRow)
		xSql = xSql & "     , 発注量1 = " & xHattyuSu(1,xRow)
		xSql = xSql & "     , 発注量2 = " & xHattyuSu(2,xRow)
		xSql = xSql & "     , 発注量3 = " & xHattyuSu(3,xRow)
		xSql = xSql & "     , 発注量4 = " & xHattyuSu(4,xRow)
		xSql = xSql & "     , 発注量5 = " & xHattyuSu(5,xRow)
		xSql = xSql & "     , 発注量6 = " & xHattyuSu(6,xRow)
		xSql = xSql & "     , 金額 = ROUND(" & ((xHattyuSu(0,xRow) + xHattyuSu(1,xRow) + xHattyuSu(2,xRow) + xHattyuSu(3,xRow) + xHattyuSu(4,xRow) + xHattyuSu(5,xRow) + xHattyuSu(6,xRow)) * xHattyuSu(8,xRow) * xHattyuSu(11,xRow)) & ", 2, 0)"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "   AND 食材CD = '" & xHattyuSu(7,xRow) & "'"
		xSql = xSql & "   AND 仕入先CD = " & xHattyuSu(9,xRow)
		xSql = xSql & "   AND 業者食材CD = '" & xHattyuSu(10,xRow) & "'"
		'SQL実行   
		objConn.execute xSql
		If err <> 0 Then
			'**** ロールバック ****
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = SQL_NG
			Exit Function
		End If
	Next
	
	'**** コミット ****
	objConn.CommitTrans
	
	'正常終了
	afUpdateWK = True
	
End Function
%>


<%
Function afUpdateYoteiF() 
'************************************************************************
'*  関数名　　: afUpdateYoteiF() 
'*  機能概要　: WK→H_発注予定F
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/12 Ver 002 科目・配送部門・配送パターン対応  by toho大森
'*  　　　　　: 2005/07/13 Ver 003 金額計算時に発注入数を加味するように修正  by toho大森
'*			  : Rev 12.2.14 操作ログ出力対応 by 田坂
'************************************************************************
	Dim xSql			'SQL
	Dim xRow			'ｶｳﾝﾀ
	Dim xIdx			'ｶｳﾝﾀ
	Dim xCnt			'ｶｳﾝﾀ
	Dim xUpdShiire()	'更新仕入先
	Dim xTemp			'Temp
	Dim xUpdTime		'更新日付
	Dim xWkTime			'WK作成日時(発注日切り替え時間考慮済み)
	Dim xNowTime		'更新日付(発注日切り替え時間考慮済み)
	Dim xKirikaeTime	'発注日切替時間
	Dim xStaCnt			'ステータス表示カウント
	Dim xNumber         'ステータス表示計算用数値
	Dim xUpdIdx			'INDEX
	Dim xWkData()		'更新対照ﾃﾞｰﾀ
	Dim xChkTime		'更新ﾁｪｯｸ時間	
	Dim xUpdDate		'更新日付
	Dim xShimeFlg		'締またぎﾌﾗｸﾞ
	Dim xToDay			'本日度
    Dim xUpdateCount    '更新件数
    Dim xShinkiFlg      '新規フラグ
    Dim xExecuteFlg     '実行ありフラグ

On Error Resume Next

	afUpdateYoteiF = False

    '操作ログ出力(更新開始)
    Call asPutUserActionLog_Update_Start

	xUpdTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")	
		   
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_Bar(1)

	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xSql, xKirikaeTime, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateYoteiF(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			agintError = 99
			Exit Function
	End Select
	
	'WK日設定
	if cstr(xKirikaeTime) >= cstr(mid(agstrWkTime,12,5)) then
		'WK日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + int(left(mid(agstrWkTime,12,5),2)),2) 
		xTemp = xTemp & right(mid(agstrWkTime,12,5),3)
		xWkTime = left(dateadd("d",-1,agstrWkTime),10) & " " & xTemp
	else
		'WK日付
		xWkTime = left(agstrWkTime,16)
	end if

	'更新日設定
	if cstr(xKirikaeTime) >= cstr(mid(xUpdTime,12,5)) then
		'更新日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + int(left(mid(xUpdTime,12,5),2)),2)
		xTemp = xTemp & right(mid(xUpdTime,12,5),3)
		xNowTime = left(dateadd("d",-1,xUpdTime),10) & " " & xTemp
	else
		'更新日付
		xNowTime = left(xUpdTime,16)
	end if
	
	'日付またぎﾁｪｯｸ
	if Left(xWkTime,10) <> Left(xNowTime,10) then
		agintError = 12
		Exit Function
	end if


	'更新対象仕入先検索
	xSql = ""
	xSql = xSql & "SELECT 基点日"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 配送部門CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "  FROM WH_週間発注入力"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "' "
	xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       基点日, 仕入先CD, 配送部門CD, 仕入先名, 営業所CD, 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       仕入先CD, 配送部門CD, 基点日"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xUpdShiire, False)	
		Case SQL_DATA_NONE
			agintError = 5
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateYoteiF(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = 99
			Exit Function
	End Select
	
	'他ﾕｰｻﾞからの更新ﾁｪｯｸ
	For xRow = 0 To UBound(xUpdShiire, 2)
		xSql = ""
		xSql = xSql & "SELECT 更新日付"
		xSql = xSql & "  FROM H_発注予定F"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "   AND 部門CD = " & aglngBumonCd
		xSql = xSql & "   AND 更新日付 > '" & agstrWkTime & "'"
		xSql = xSql & "   AND 納品日 IN("
		For xIdx = 0 To 6 
			xSql = xSql & "'" & Format(DateAdd("d",xIdx,xUpdShiire(0,xRow)),"yyyy/mm/dd") & "',"
		Next
		xSql = left(xSql,len(xSql) - 1)		'カンマカット
		xSql = xSql & "       ) "
		xSql = xSql & "   AND 仕入先CD = " & xUpdShiire(1,xRow)
		xSql = xSql & "   AND 本部配送部門CD = " & xUpdShiire(2,xRow) 
		'SQL実行
		Select Case cfGetSearchData(xSql, xTemp, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afUpdateYoteiF(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
				agintError = 99
				Exit Function
			Case SQL_SUCCESS
				'他ユーザからの更新有り,更新は不可
				agintError = 10
				Exit Function
		End Select
	Next

	If CStr(xKirikaeTime) >= CStr(mid(agstrWkTime,12,5)) Then
		xToDay = left(dateadd("d",-1,agstrWkTime),10)
	Else
		'システム日付
		xToDay = left(agstrWkTime,10)
	End If

	agErrCnt=0
    xUpdateCount = 0    '更新件数初期化
	'▼▼▼▼▼▼▼ 仕入先、営業所、配送部門別ループ ▼▼▼▼▼▼▼
	For xRow=0 To UBound(xUpdShiire,2)
		
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	'更新日付
		xShimeFlg = false	'初期化

		
		If xUpdShiire(2,xRow) = "0" Then
			'◆◆◆ 仕入先 ◆◆◆
			
			'発注締時間の取得
			xTemp=""
			If Not cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(4,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp) Then
				agintError = 99
				Exit Function
			End If
			if xTemp <> "" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrWkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrWkTime and xChkTime <= xUpdDate then
					redim preserve agstrShimeOut(2,agErrCnt)
					agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrShimeOut(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			
			'当日ﾁｪｯｸ
			if xShimeFlg=false then
				'発注締時間の取得
				xTemp=""	'初期化
				if not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) Then
					agintError = 99
					Exit Function
				End If
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrWkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrWkTime and xChkTime <= xUpdDate then
						redim preserve agstrShimeOut(2,agErrCnt)
						agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrShimeOut(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
		Else
			'◆◆◆ 配送部門 ◆◆◆
			
			'発注締時間の取得
			xTemp=""
			if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) Then
				agintError = 99
				Exit Function
			End If
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrWkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrWkTime and xChkTime <= xUpdDate then
					redim preserve agstrShimeOut(2,agErrCnt)
					agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrShimeOut(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			
			'当日ﾁｪｯｸ
			if xShimeFlg=false then
				xTemp=""	'初期化
				'発注締時間の取得
				if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) Then
					agintError = 99
					Exit Function
				End If
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrWkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrWkTime and xChkTime <= xUpdDate then
						redim preserve agstrShimeOut(2,agErrCnt)
						agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrShimeOut(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
			
		End If

		If xShimeFlg = False Then
			'ワークデータ取得
			xSql = ""
			xSql = xSql & "SELECT 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 基点日"
			xSql = xSql & "     , 食材CD"
			xSql = xSql & "     , 発注量0, 発注量1, 発注量2, 発注量3, 発注量4, 発注量5, 発注量6"
			xSql = xSql & "     , 単価"
			xSql = xSql & "     , 仕入先CD"
			xSql = xSql & "     , 納品日0, 納品日1, 納品日2, 納品日3, 納品日4, 納品日5, 納品日6"
			xSql = xSql & "     , 配送部門CD"
			xSql = xSql & "     , 仕入先名"
			xSql = xSql & "     , isNull(営業所CD, 0)"
			xSql = xSql & "     , 科目CD"
			xSql = xSql & "     , 入数"
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
			xSql = xSql & "     , 摘要CD0, 摘要CD1, 摘要CD2 ,摘要CD3, 摘要CD4, 摘要CD5 ,摘要CD6"
			xSql = xSql & "     , 摘要文言0, 摘要文言1, 摘要文言2, 摘要文言3, 摘要文言4, 摘要文言5, 摘要文言6"
			xSql = xSql & "  FROM WH_週間発注入力 "
			xSql = xSql & " WHERE SESSIONID  = '" & agstrSessionID & "'"
			xSql = xSql & "   AND 作成日時   = '" & agstrWkTime & "'"
			xSql = xSql & "   AND 部門CD     = " & aglngBumonCd 
			xSql = xSql & "   AND 仕入先CD   = " & xUpdShiire(1,xRow) 
			xSql = xSql & "   AND 配送部門CD = " & xUpdShiire(2,xRow)
			xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = " & xUpdShiire(5,xRow)
			xSql = xSql & "   AND 基点日     = '" & xUpdShiire(0,xRow) & "'"
			'SQL実行 
			Select Case cfMkArraySearchData(xSql, xTemp, xWkData, False)	
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afUpdateYoteiF(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
					agintError = 99
					Exit Function
				Case SQL_SUCCESS
					xStaCnt = 1
					if CInt((CInt(ubound(xWkData,2))+1)*(CInt(ubound(xUpdShiire,2))+1)) > 17 then
						xNumber = Fix(CInt((CInt(ubound(xWkData,2))+1)*(CInt(ubound(xUpdShiire,2))+1))/18)
					else
						xNumber = 1
					end if
					
					'***** トランザクション開始 *****
					objConn.BeginTrans
					xExecuteFlg = False
					'▽▽▽▽▽▽▽ ワークデータ別ループ ▽▽▽▽▽▽▽
					For xUpdIdx = 0 To UBound(xWkData,2)
						
                        xShinkiFlg = False
						'↓↓↓↓↓↓↓ 日別ループ ↓↓↓↓↓↓↓
						For xIdx = 0 To 6 
							
							'納品日=0は納品不可日(または締め済み)なので除外
							If CInt(xWkData(14+xIdx, xUpdIdx)) > 0 Then
								'SQL発行
								xSql = " SELECT 更新日付 FROM H_発注予定F "
								xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
								xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
								xSql = xSql & "   AND 部門CD = " & aglngBumonCd
								'科目追加
								If (aglngKamokuCd = "0") Or (CStr(aglngKamokuCd) = CStr(xWkData(24,xUpdIdx))) Then
									xSql = xSql & "   AND 科目CD = 0"
								Else
									xSql = xSql & "   AND 科目CD = " & aglngKamokuCd
								End If 
								xSql = xSql & "   AND 仕入先CD = " & xWkData(13,xUpdIdx) 
								xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "'"
								xSql = xSql & "   AND 企業食材CD  = '" & xWkData(4,xUpdIdx) & "'" 
								Select Case cfGetSearchData(xSql, xTemp, False)
									Case SQL_SUCCESS
										'既に存在する場合、数量更新
										xSql = ""
										xSql = "UPDATE H_発注予定F SET "
										xSql = xSql & "発注予定数量 = " & xWkData(5+xIdx,xUpdIdx)
										xSql = xSql & ",摘要CD = " & xWkData(27+xIdx,xUpdIdx)
										xSql = xSql & ",摘要文言 = '" & xWkData(34+xIdx,xUpdIdx) & "'"
										xSql = xSql & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
										xSql = xSql & ",更新日付 = '" & xUpdDate
										xSql = xSql & "',発注予定金額 = " & xWkData(5+xIdx,xUpdIdx) * xWkData(25,xUpdIdx) * xWkData(12,xUpdIdx) & " "	'入数追加
										xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
										xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
										xSql = xSql & "   AND 部門CD = " & aglngBumonCd
										If (aglngKamokuCd = "0") Or (CStr(aglngKamokuCd) = CStr(xWkData(24,xUpdIdx))) Then
											xSql = xSql & "   AND 科目CD = 0"
										Else
											xSql = xSql & "   AND 科目CD = " & aglngKamokuCd
										End If 
										xSql = xSql & "   AND 仕入先CD = " & xWkData(13,xUpdIdx) 
										xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "'"
										xSql = xSql & "   AND 企業食材CD  = '" & xWkData(4,xUpdIdx) & "'" 
									Case SQL_DATA_NONE
										'登録(発注量が0なら登録しない)
										xSql = ""
										If CCur(xWkData(5+xIdx, xUpdIdx)) > 0 Then	
											xSql = "INSERT INTO H_発注予定F("
											xSql = xSql & " 企業CD,店舗CD,部門CD,科目CD,仕入先CD,"
											xSql = xSql & " 本部配送部門CD,発注日,納品日,"
											xSql = xSql & " 企業食材CD,発注予定数量,"
											xSql = xSql & " ﾕｰｻﾞID,更新日付,発注予定金額,"		'入数追加
											xSql = xSql & " 営業所CD,配送ﾊﾟﾀｰﾝCD"
											xSql = xSql & ",摘要CD,摘要文言"
											xSql = xSql & ") VALUES("		'配送ﾊﾟﾀｰﾝCD追加
											xSql = xSql & aglngKigyoCd & "," & aglngTenpoCd & "," 
											xSql = xSql & aglngBumonCd & ","
											If CStr(aglngKamokuCd) = CStr(xWkData(24,xUpdIdx)) Then
												'指定科目と食材に紐つく科目が同じ場合、科目CD=0で登録
												xSql = xSql & "0,"
											Else
												xSql = xSql & aglngKamokuCd & ","
											End If
											xSql = xSql & xWkData(13,xUpdIdx) & "," & xWkData(21,xUpdIdx) & ",'','"
											xSql = xSql & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "','"
											xSql = xSql & xWkData(4,xUpdIdx) & "'," & xWkData(5+xIdx,xUpdIdx) & ",'" & agstrUserID & "','" & xUpdDate & "',"
											xSql = xSql & xWkData(5+xIdx,xUpdIdx) * xWkData(25,xUpdIdx) * xWkData(12,xUpdIdx) & ","
											xSql = xSql & xWkData(23,xUpdIdx) & "," & xWkData(26,xUpdIdx) 
											xSql = xSql & "," & xWkData(27+xIdx,xUpdIdx) & ",'" & xWkData(34+xIdx,xUpdIdx) & "')"

                                            xShinkiFlg = True
										End If
									Case Else
										xSql = ""
								End Select

								'SQL実行
								If xSql <> "" Then
                                    '操作ログ出力(更新)
                                    Call asPutUserActionLog_Update(xWkData(4,xUpdIdx),Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd"),xWkData(5+xIdx,xUpdIdx),xWkData(5+xIdx,xUpdIdx) * xWkData(25,xUpdIdx) * xWkData(12,xUpdIdx),xShinkiFlg)
                                    xUpdateCount = xUpdateCount + 1
                                    xExecuteFlg = True

									objConn.execute xSql
									If err<>0 Then
										'***** ロールバック *****
										objConn.RollbackTrans
										Call csOutputLogTxt(err.number, "afUpdateYoteiF(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
                                        Call asPutUserActionLog("ロールバック")
										agintError = 99								
										Exit Function
									End If
								End If	
							End If
							
						Next
						'↑↑↑↑↑↑↑ 日別ループ ↑↑↑↑↑↑↑
						
						'☆☆☆　Satus表示
						if CInt(xStaCnt) > CInt(xNumber) then
							call csSetPGSTATUS_Bar(1)
							xStaCnt = 0
						end if
						xStaCnt = xStaCnt + 1
					
					Next
					'△△△△△△△ ワークデータ別ループ △△△△△△△
					
					'***** コミット *****
					objConn.CommitTrans
                    If xExecuteFlg Then
                        Call asPutUserActionLog("コミット")
                    End If
					
			End Select	
		End If
		
	Next
	'▲▲▲▲▲▲▲ 仕入先、営業所、配送部門別ループ ▲▲▲▲▲▲▲
	
	'☆☆☆　Satus表示
	For xRow=xStaCnt To 19
		Call csSetPGSTATUS_Bar(1)
	Next
	
	xCnt = cfArrayCount(agstrShimeOut,2) 
	If xCnt > 0 Then
		agintError = 11
		Exit Function
	End If

    '操作ログ出力(更新終了)
    Call asPutUserActionLog_Update_End(xUpdateCount)
	
	'正常終了
	afUpdateYoteiF = True
	
End Function
%>

<%
Function afGetWK() 
'************************************************************************
'*  関数名		: afGetWK() 
'*  版数		: 001
'*  機能概要	: 表示用ワークデータの取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/09/18 Ver 001 版数を001とする  by 山村
'*				: 2007/08/06 Rev 7.8.6 発注済検索ボタン機能変更対応 by 飯塚
'*				: 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭
'*				: 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*				: Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
	Dim xSql			'SQL
	Dim xWhere			'WHERE文
	Dim xJoin			'発注分類JOIN
	Dim xYusen			'優先順位

	afGetWK = false

	'JOIN,WHERE文作成
	if aglngHBunruiCd <> "0" then
	'発注分類CDによる絞込み
		if left(aglngHBunruiCd,1) = "G" then
		'業態ｵｰﾀﾞﾌﾞｯｸ
			xJoin = " LEFT JOIN M_店舗 "
			xJoin =	xJoin & "   ON WH_週間発注入力.企業CD = M_店舗.企業CD "
			xJoin =	xJoin & "  AND WH_週間発注入力.店舗CD = M_店舗.店舗CD "
			xJoin =	xJoin & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON WH_週間発注入力.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
			xJoin =	xJoin & "  AND WH_週間発注入力.食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(aglngHBunruiCd,len(aglngHBunruiCd)-1)
			xWhere = " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusen = " M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		else
			xJoin = " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON WH_週間発注入力.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND WH_週間発注入力.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xJoin =	xJoin & "  AND WH_週間発注入力.食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHBunruiCd
			xWhere = " AND M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusen = " M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		end if
	else
		xYusen = "WH_週間発注入力.企業CD"
	end if
	
	'WHERE文作成
	if aglngBunruiCd <> "NOSELECT" then
		xWhere = xWhere & " AND WH_週間発注入力.大分類CD = " & aglngBunruiCd
	end if		
	if ccur(aglngGyosyaCd) <> 0 then
		'仕入先か配送部門か判断
		if agstrHaisoKbn = 1 then	'配送部門への発注
			xWhere = xWhere & " AND WH_週間発注入力.配送部門CD = " & aglngGyosyaCd
		else						'仕入先への発注
			xWhere = xWhere & " AND WH_週間発注入力.仕入先CD = " & aglngGyosyaCd
		end if
	end if
	if Request("hidZumi")="1" or  Request("hidZumi")="2" then
		xWhere = xWhere & " AND (発注量0+発注量1+発注量2+発注量3+発注量4+発注量5+発注量6) <> 0" 
	end if
	if trim(Request("txtSyokuzai")) <> "" then
		xWhere = xWhere & " AND (WH_週間発注入力.食材名 like '%" & Request("txtSyokuzai") & "%' OR WH_週間発注入力.食材ｶﾅ名 like '%" & cfConvertToHanKana(Request("txtSyokuzai")) & "%') "
	end if
	
	xSql = ""
	xSql = xSql & "SELECT WH_週間発注入力.企業CD"
	xSql = xSql & "     , WH_週間発注入力.店舗CD"
	xSql = xSql & "     , WH_週間発注入力.部門CD"
	xSql = xSql & "     , 基点日"
	xSql = xSql & "     , WH_週間発注入力.食材CD"
	xSql = xSql & "     , 食材名"
	xSql = xSql & "     , WH_週間発注入力.規格"
	xSql = xSql & "     , 入数"
	xSql = xSql & "     , 発注量0, 発注量1, 発注量2, 発注量3, 発注量4, 発注量5, 発注量6"
	xSql = xSql & "     , 前週累計"
	xSql = xSql & "     , 単価"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , WH_週間発注入力.仕入先CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , WH_週間発注入力.大分類CD"
	xSql = xSql & "     , 大分類名"
	xSql = xSql & "     , WH_週間発注入力.発注単位"
	xSql = xSql & "     , 開始日"
	xSql = xSql & "     , 終了日"
	xSql = xSql & "     , (発注量0+発注量1+発注量2+発注量3+発注量4+発注量5+発注量6)"
	xSql = xSql & "     , (SELECT SUM(食材計.金額)"
	xSql = xSql & "          FROM (SELECT 金額"
	xSql = xSql & "                  FROM WH_週間発注入力"
	xSql = xSql & "                       " & xJoin
	xSql = xSql & "                 WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "                   AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "                     " & xWhere
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WH_週間発注入力.食材CD,金額"
	xSql = xSql & "               ) 食材計"
	xSql = xSql & "       ) AS 金額計"
	xSql = xSql & "     , 納品日0,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,WH_週間発注入力.業者食材CD"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , WH_週間発注入力.摘要区分"
	xSql = xSql & "     , WH_週間発注入力.摘要CD0, WH_週間発注入力.摘要CD1, WH_週間発注入力.摘要CD2, WH_週間発注入力.摘要CD3, WH_週間発注入力.摘要CD4, WH_週間発注入力.摘要CD5, WH_週間発注入力.摘要CD6"
	xSql = xSql & "     , WH_週間発注入力.摘要文言0, WH_週間発注入力.摘要文言1, WH_週間発注入力.摘要文言2, WH_週間発注入力.摘要文言3, WH_週間発注入力.摘要文言4, WH_週間発注入力.摘要文言5, WH_週間発注入力.摘要文言6"
	xSql = xSql & "     , 発注量"
	If Session("wk_ComType") = "4" Then
		xSql = xSql & "     , IsNull(M_食材別発注制限設定.発注制限数, 0), IsNull(M_食材別発注制限設定.週間発注制限数, 0)"
	Else
		xSql = xSql & "     , 0, 0"
	End If
	xSql = xSql & "  FROM WH_週間発注入力"
	xSql = xSql & "     " & xJoin
	If Session("wk_ComType") = "4" Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_食材別発注制限設定"
		xSql = xSql & "    ON M_食材別発注制限設定.企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND M_食材別発注制限設定.店舗CD = " & aglngTenpoCd
		xSql = xSql & "   AND M_食材別発注制限設定.企業食材CD = WH_週間発注入力.食材CD"
	End If
	
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'" & xWhere
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     " & xYusen
	xSql = xSql & "     , WH_週間発注入力.大分類CD, WH_週間発注入力.中分類CD, WH_週間発注入力.食材CD"
	xSql = xSql & "     , WH_週間発注入力.仕入先CD, WH_週間発注入力.業者食材CD"
	'Call csOutputLogTxt(err.number, "afGetWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Debug", "ghf110")
	
	'SQL実行
	agstrHyojiResult = cfMkSearchTbl(xSql, Request("hidPageHoukou"), agintHyojiKensu, aglngRecNum, aglngRecCnt, agstrWkData, False)
	Select Case agstrHyojiResult
		Case SQL_NG 
			Call csOutputLogTxt(err.number, "afGetWK(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf110")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			agintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	'正常終了
	afGetWK = True
	
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=3"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(vbscript_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afNull(xNumber)
'************************************************************************
'*  関数名　　: afNull() 
'*  版数　　　: 001
'*  機能概要　: ZEROｻﾌﾟﾚｽ
'*  引数　　　: 数値
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'************************************************************************
	If CCur(xNumber) = 0 Then
		afNull = ""
	Else
		afNull = xNumber
	End If
End Function
%>

