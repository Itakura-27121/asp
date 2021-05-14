
<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      : Rev 13.4.25 新規作成 by 佐藤
'*          　      : Rev 13.8.8  人件費複数計上バグ対応 by 土井
'*          　		: Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　      : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*          　      : Rev 19.2.4 No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*                  : Rev 19.3.20 勤怠基本マスタ未登録時のバグ対応 by 岩武
'*                  : Rev 21.5.12 No.175 FC機能の強化 by 倉元
'************************************************************************
%>
Response.Charset = "Shift_JIS"
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%

'ページ遷移時Wk抽出条件
Dim apstrSelectSysDate      'Wk作成日時
Dim apstrSelectTenpoCd      '明細表示対象店舗CD

Dim apstrPgID				'TFR020;通常 TFR021;FCｼﾞｰ TFR022;FCｻﾞｰ TFR023;SVR

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(0:選択なし、その他:選択店舗CDのCSV)

Dim apstrReqDateY			'選択対象年(From)
Dim apstrReqDateM			'選択対象月(From)
Dim apstrReqDateD			'選択対象日(From)

Dim apstrReqDateToY			'選択対象年(To)
Dim apstrReqDateToM			'選択対象月(To)
Dim apstrReqDateToD			'選択対象日(To)

Dim apstrMeisaiData()       '明細表示用取得データ
Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL
Dim apintWkCreate
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か
Dim apstrBaseDate			'基点日
Dim apintDispMode           '表示モード【1:検索実行 2:プレビュー】
Dim apintAddJyoken          '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】

Dim apintTenpoCnt			'店舗件数

Dim apstrSelTenpoData()     '店舗セレクトボックス用データ
Dim apstrDispKigyoNm

Dim agstrAllTenpoData		'全店舗ﾃﾞｰﾀ
Dim aglngTotalData			'検索データ総数
Dim agstrTblData()			'検索データ
Dim agstrResultFlg			'検索結果フラグ

Dim apstrKintaiUseKubun     '勤怠使用区分

'------------------------------------------
' GFR020
'------------------------------------------
'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

Dim agintKigyoCd		'企業CD
Dim agstrTenpoData

'帳票表示設定取得関数用
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim apstrMinusDispKbn	'帳票ﾏｲﾅｽ表示区分(0:-黒字 1:▲赤字)

Dim agintKeihiHyoujiKbn	'経費表示区分(0:予算 1:実績)
Dim agintJinkenhiHyoujiKbn	'人件費表示区分(0:勤怠 1:経費)
Dim agintSyuukei		'週計(0:週初曜日 1:月初)
Dim agintSyuukeiKbn		'週計区分(0:日明細 1:週計 2:帳票出力対象外)
Dim agintKingakuKbn		'金額表示区分(0:本部 1:店舗)
Dim apintKoutuuhi		'交通費表示(0:人件費に含む 1:表示しない)
Dim apintCountMoney		'ｶｳﾝﾄ金額(0:人件費に含む 1:表示しない)
Dim apintFurikaeHyoji   '社内間振替区分(-1:項目表示なし 0:仕入に含む 1:表示なし)

Dim apintDateMode		'日付モード
Dim agstrNengetu		'年月
Dim agstrNengetuTo		'年月(To)
Dim agstrTargetNengetsu	'年月(××××年××月度 OR ××××年××月××日)
Dim agstrDateF(3)		'日付FROM
Dim agstrDateT(3)		'日付TO

Dim agstrSyuukeiDateF	'週計開始日
Dim agstrSyuukeiDateT	'週計終了日


Dim agstrSQL			'SQL文
Dim agstrShimebi()		'締め日

Dim agintMarumeKubun	'丸め区分(0:四捨五入 1:切り上げ 2:切捨て)

Dim agintTenpoCnt
Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnMeisaiKeisenFlg		'明細罫線フラグ

'対象期間区分
Const P_CON_KIKAN_SINGLE_MONTH			= 1		'単月指定
Const P_CON_KIKAN_RANGE					= 2		'範囲指定	

Const P_CON_COL_KIGYOCD = 0			'企業CD
Const P_CON_COL_KIGYONM = 1			'企業名称
Const P_CON_COL_TENPOCD = 2			'店舗CD
Const P_CON_COL_TENPONM = 3			'店舗名称
Const P_CON_COL_KIGYONM_R = 4		'企業名称R

Const P_CON_COL_NENGETSU = 5		'対象年月
Const P_CON_COL_NENGAPPI = 6		'年月日
Const P_CON_COL_TENKO = 7			'天候
Const P_CON_COL_URIAGE = 8			'純売上
Const P_CON_COL_SHIIRE = 9			'伝票合計金額
Const P_CON_COL_JINKENHI = 10		'人件費
Const P_CON_COL_KEIHI = 11			'予算金額

Const P_CON_COL_SHUKEIKBN = 12		'週計区分

Const P_CON_COL_BUNSEKI = 13		'分析金額区分

Const P_CON_COL_YOUBI_COLOR = 14	'曜日文字色スタイルクラス名

'勤怠使用区分
Const P_CON_KINTAI_USE_KUBUN_BOTH        = "0"   '勤怠2018以前と勤怠2018移行済みが混在する場合(FCｼﾞｰ, FCｻﾞｰ, SVR)
Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018 = "1"   '勤怠2018以前
Const P_CON_KINTAI_USE_KUBUN_AFTER_2018  = "2"   '勤怠2018移行済み

	Call csMonitorLog("crw.asp		", "START")
	
	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

	Call csMonitorLog("crw.asp	", "END" & vbCrLf)
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'*          　: Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
	Dim apstrTempDate
	Dim apstrDateDiff
	Dim apintLoop
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTempFromDate		'一時保存用変数(対象日From)
	Dim xTempEndDate		'一時保存用変数(対象日To)
	Dim xTempKessanbi		'一時保存用変数(決算日)
	Dim xTempGastudoFLG		'一時保存用変数(月度フラグ)
	Dim xTempSyuSyoYoubi	'一時保存用変数(週初曜日)
	Dim xSougoukeiFLG       '総合計出力フラグ
	Dim xIntCnt
	Dim xstrTempGatsudo
	Dim xstrKigyoCd
	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintDispMode      = Request("dispMode")		'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate      = Request("wkCreateFlg")		'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectSysDate = Request("wkCreateDate")	'Wk作成日付

	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID    = Session.SessionID
	apstrSysDate      = cfSetDatetime()
	apstrSvrUserId    = Session("LogonId")				'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd      = Trim(CStr(Session("wk_BrcCD")))	'店舗CD


	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn = Request("tenpoKbn")						'店舗区分
	apintFcKbn = Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID  = Trim(CStr(SESSION("PROCID")))
	apstrReqSelKigyoCd = CStr(Request("selKigyoList"))		'選択企業CD
	apstrReqSelTenpoCd = CStr(Request("selTenpoList"))		'選択店舗CD
	apintAddJyoken     = Request("addJyokenTenpo")			'検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apstrSelectTenpoCd = Request("searchTenpoCd")			'検索対象店舗CD(明細HTML表示時のみ)
	apintDateMode	   = CInt(Request("rdoDateMode"))
	apstrReqDateY      = Request("dateTargetDateFrom_Y")
	apstrReqDateM      = Request("dateTargetDateFrom_M")
	apstrReqDateD	   = Request("dateTargetDateFrom_D")
	
	If apintDateMode = P_CON_KIKAN_SINGLE_MONTH Then
		agstrNengetu		= Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M")
	Else
		apstrReqDateToY     = Request("dateTargetDateTo_Y")
		apstrReqDateToM     = Request("dateTargetDateTo_M")
		apstrReqDateToD		= Request("dateTargetDateTo_D")
		agstrNengetu		= Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D")
		agstrNengetuTo		= Request("dateTargetDateTo_Y") & "/" & Request("dateTargetDateTo_M") & "/" & Request("dateTargetDateTo_D")
	End If
	agintKeihiHyoujiKbn = CStr(Request("rdoKeihiHyoujiKbn"))		'経費表示区分
	agintJinkenhiHyoujiKbn = CStr(Request("rdoJinkenhiHyoujiKbn"))	'人件費表示区分
	agintSyuukei = CStr(Request("rdoSyuuKei"))						'週計
	agintKingakuKbn = CStr(Request("rdoKingakuKbn"))				'金額表示
	apintKoutuuhi = CStr(Request("rdoKoutuuhi"))					'交通費表示
	apintCountMoney = CStr(Request("rdoCountMoney"))				'ｶｳﾝﾄ金額
    apintFurikaeHyoji = CStr(Request("hidFurikae"))                 '社内間振替金額表示
	
	If (apstrReqSelTenpoCd = "0") Or apintTenpoKbn <> 1 Then
	'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrBaseDate = ""
	Else
		apstrBaseDate = Request("hidBaseDate")
	End If
	
	

	If apintDateMode = P_CON_KIKAN_SINGLE_MONTH Then
		agstrTargetNengetsu = cfYear(agstrNengetu) & "年" & cfMonth(agstrNengetu) & "月度"
	Else
		agstrTargetNengetsu = apstrReqDateY & "年" & apstrReqDateM & "月" & apstrReqDateD & "日（" &  WeekDayName(Weekday(agstrNengetu), True) & "）～" & _
					apstrReqDateToY & "年" & apstrReqDateToM & "月" & apstrReqDateToD & "日（" &  WeekDayName(Weekday(agstrNengetuTo), True) & "）"
	End If
		
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub
	
	If CStr(apstrSelectSysDate) <> "" Then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	End If
	
	apHeaderDispFlg = False							'明細ヘッダ非表示
	
	'W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
	If Not afInsertSelectTenpo() then
		Exit Sub
	End If
	
	'仕入伝票データ集約プロシージャの事前実行
	If Not(afExecutePreProcedure_ShiireShuuyaku()) Then
		Exit Sub
	End If

	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"


	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If

	'----------------------------------------------
	'　帳票ﾏｲﾅｽ表示区分の取得
	'----------------------------------------------
	If Not afGetMinusDisplayKbn() Then
		Exit Sub
	End If
		
	
	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	If CInt(apintWkCreate) = 1 Then

	
		'----------------------------------------------
		'　処理対象企業、店舗の設定
		'----------------------------------------------
		If Not afSetOutputKigyoTenpo() Then
			Exit Sub	
		End If	
		
		'総合計出力フラグ初期化
		xSougoukeiFLG = True	    

		'[M_勤怠基本].[勤怠使用区分]を取得する
		If apintFcKbn = 0 Then
			'本部
			xstrKigyoCd = CStr(aplngLogonKigyoCd)
		Else
			'ジー・ザー
			xstrKigyoCd = apstrReqSelKigyoCd
		End If
		If Not afGetKintaiUseKubun(xstrKigyoCd) Then
			Exit Sub
		End If
				
        If apintFurikaeHyoji = 0 Then
'          WF_日次損益_振替のデータ削除
            If Not afDeleteWKFrikaeData() Then
                Exit Sub
            End If
        End If  
      		
		'----------------------------------------------
		'　企業毎ループでワーク登録処理実行
		'----------------------------------------------
		'▽▽▽▽ 企業毎ループここから ▽▽▽▽
		For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

		    '週計区分初期化
		    agintSyuukeiKbn = 0

			'処理対象企業CD、店舗CDのセット
			agintKigyoCd = aparrKigyoLoopDataTbl(xIdx)
			agstrTenpoData = aparrTenpoCSVLoopDataTbl(xIdx)
			
		    If Right(Session("PROCID"),1) = 0 AND (apstrReqSelTenpoCd ="0") Then
		    '通常機能＿本部ログイン＿店舗「選択なし」が選ばれている場合
		        agintTenpoCnt = 1
		    End If

			'損益基本マスタから丸め区分を取得
			If Not afGetSonekiKihon Then Exit Sub

			'締日取得
			if not afGetShimebi then exit sub

			'複数企業の対象期間が異なる場合、企業計を出力しない
			If apblnFlgOutputSumKigyo Then
				If xTempFromDate = "" Then
					'初回、一時変数に保存
					xTempFromDate = agstrSyuukeiDateF
					xTempEndDate  = agstrSyuukeiDateT
				Else
					'2回目以降、期間チェック
					apblnFlgOutputSumKigyo = (xTempFromDate = agstrSyuukeiDateF) And (xTempEndDate = agstrSyuukeiDateT)
				End If
			End If
			
			'総合計出力フラグをセット
			Call asSetSougoukeiFLG(xTempKessanbi,xTempGastudoFLG,xTempSyuSyoYoubi,xSougoukeiFLG)
					
			' 開始日を取得
			apstrTempDate = Format(agstrSyuukeiDateF, "yyyy/mm/dd")
			
			'----------------------------------------------
			'　帳票表示設定を取得
			'----------------------------------------------
			If Not cfGetRptDispConf( Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
				'エラー
				Call asErrorHTML(SQL_NG)
				call csOutputLogTxt(err.number, "Main(crw.asp):" & err.Description, "Error",Session("PROCID"))
				exit sub
			End If
    

            'WF_日次損益_振替の作成
            If apintFurikaeHyoji = 0 Then
                If Not afCreateWkTbl_Furikae(1,agintKigyoCd,apstrTempDate,agstrSyuukeiDateT) Then
                '仕入科目の振替実績を作成
                   Exit Sub
                End If  
     
                If agintKeihiHyoujiKbn  = 1 Then
                '経費表示区分が実績の場合、経費科目の振替実績を作成
                   If Not afCreateWkTbl_Furikae(3,agintKigyoCd,apstrTempDate,agstrSyuukeiDateT) Then
                      Exit Sub
                   End If
                   If Not afCreateWkTbl_Furikae(4,agintKigyoCd,apstrTempDate,agstrSyuukeiDateT) Then
                      Exit Sub
                   End if
                End If
            End If

			' 対象範囲日数分のデータを1日分ずつ登録
			Do Until apstrTempDate > Format(agstrSyuukeiDateT, "yyyy/mm/dd")
				' 検索対象月度の決算日を取得
				call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(0),agstrDateT(0))
				' 検索対象前月度の決算日を取得
				call csGetGetudoDate(Format(DateAdd("m", -1, agstrNengetu), "yyyy/mm"),agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(1),agstrDateT(1))
				' 検索対象次月度の決算日を取得
				call csGetGetudoDate(Format(DateAdd("m", 1, agstrNengetu), "yyyy/mm"),agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF(2),agstrDateT(2))			
				If apstrTempDate < agstrDateF(0) Then
					' 処理対象日が前月度の場合の対象範囲日数を取得
					apstrDateDiff = CLng(DateDiff("d", agstrDateF(1), agstrDateT(1))) + 1
					agstrDateT(3) = agstrDateT(1)
				Else
					If apstrTempDate > agstrDateT(0) Then
						' 処理対象日が次月度の場合の対象範囲日数を取得
						apstrDateDiff = CLng(DateDiff("d", agstrDateF(2), agstrDateT(2))) + 1
						agstrDateT(3) = agstrDateT(2)
					Else
						' 処理対象日が決算日の範囲内の場合の対象範囲日数を取得
						apstrDateDiff = CLng(DateDiff("d", agstrDateF(0), agstrDateT(0))) + 1
						agstrDateT(3) = agstrDateT(0)
					End If
				End If


				If apstrTempDate > agstrNengetu And apstrTempDate < agstrNengetuTo  Then
					xIntCnt = xIntCnt + 1
				End If
				'明細罫線フラグをセット
				If (cfIIf(apintDateMode = P_CON_KIKAN_SINGLE_MONTH, apintLoop,xIntCnt) + 1) Mod 3 = 0 Or Format(DateAdd("d", 1, apstrTempDate), "yyyy/mm/dd") > Format(cfIIf(agstrNengetuTo="",agstrDateT(3),agstrNengetuTo), "yyyy/mm/dd") Then
					apblnMeisaiKeisenFlg = True
				Else
					apblnMeisaiKeisenFlg = False
				End If

				If afInsertData(apstrTempDate, apstrDateDiff) = False Then Exit Sub

				' 次の日付へインクリメント
				apstrTempDate = Format(DateAdd("d", 1, apstrTempDate), "yyyy/mm/dd")
				apintLoop = apintLoop + 1
			Loop

			' 週計区分を変更
			agintSyuukeiKbn = 1
			' 開始日を取得
			apstrTempDate = Format(agstrSyuukeiDateF, "yyyy/mm/dd")
			' 週計行分のデータを登録
			Do Until Format(apstrTempDate, "yyyy/mm/dd") > Format(agstrSyuukeiDateT, "yyyy/mm/dd")
				If afInsertSyuukeiData(apstrTempDate) = False Then Exit Sub
				' 次の「週」の開始日付へインクリメント
				apstrTempDate = Format(DateAdd("d", 7, apstrTempDate), "yyyy/mm/dd")
			Loop

			' データのない店舗のデータは削除
			If afDeleteSyuukeiData = False Then Exit Sub
			xIntCnt = 0

		Next
		'△△△△ 企業毎ループここまで △△△△
		
		If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Or xSougoukeiFLG Then
			'合計データ出力フラグが立っている場合のみ全店舗合計を出力
			If afInsertTotalData = False Then Exit Sub
		End If
	
	End If


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CInt(apintDispMode) = 1 Then
		'セレクトボックス用店舗データ取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If
		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = True
	End If	
	
	'明細取得SQL作成 & 実行
	If Not (afCreateSQL) Then Exit Sub
		
	If CInt(apintDispMode) = 1 Then
	'【1：明細表示】
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false,apstrSysDate)
		End If
		'明細作成
		Call asMakeMeisaiHTML
	Else
	'【2：帳票表示】
		If Not(afOpenReportHTML) Then Exit Sub
	End If

End Sub
%>
<%
Function afGetSonekiKihon()
'************************************************************************
'*  関数名　　: function afGetSonekiKihon() 
'*  版数　　　: 001
'*  機能概要　: 丸め区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了 False:異常終了
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
	Dim apstrSQL

	afGetSonekiKihon = False

	apstrSQL = " select 丸め区分 from M_損益基本 where 企業CD = " & agintKigyoCd

	Select Case cfGetSearchData(apstrSQL, agintMarumeKubun, false)
		Case SQL_NG
		    'エラー時、ログ出力
		    Call csOutputLogtxt(Err.Number, "afGetSonekiKihon(crw.asp):" & Err.Description & "：" & apstrSQL, "Error",Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			
			Exit Function
		Case SQL_DATA_NONE
			' 損益基本マスタにデータが未登録なのでデフォルト値(四捨五入)を採用
			agintMarumeKubun = 0
	End Select

	afGetSonekiKihon = True
End Function
%>

<%
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim xintShu_ShoYoubi
Dim xintShu_OwariYoubi
Dim xstrTempGatsudo
Dim xstrGatsudoF
Dim xstrGatsudoT
Dim xstrDateF
Dim xstrDateT
Dim xintSpan
Dim xstrDateFrom
Dim xstrDateTo
	afGetShimebi = false

	
	'勤怠基本マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月, 週初曜日 "
	apstrSql = apstrSql & "FROM M_企業 WITH(NOLOCK) WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,false)
	case SQL_NG
	'エラー
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, "afGetShimebi(crw.asp):" & Err.Description & "：" & apstrSql, "Error",Session("PROCID"))

		Call asErrorHTML(SQL_NG)
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		Call asErrorHTML(SQL_DATA_NONE)
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			Call asErrorHTML(SQL_DATA_NONE)
			exit function
		end if
	end select

	
	

	If apintDateMode = P_CON_KIKAN_RANGE Then
		'日範囲指定の場合
		xstrDateFrom = agstrNengetu
		xstrDateTo = agstrNengetuTo
		Call csGetGetudo(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),xstrTempGatsudo)
		Call csGetGetudoDate(xstrTempGatsudo,agstrShimebi(3,0),agstrShimebi(1,0),xstrGatsudoF,xstrGatsudoT)			
		'週初曜日の設定
		If agintSyuukei = 1 Then
			'週計区分が『月初』の場合→月度開始日の曜日を取得
			xintShu_ShoYoubi = WeekDay(xstrGatsudoF)
			xintShu_OwariYoubi = cfIIf(WeekDay(xstrGatsudoF) = 1, 7, WeekDay(xstrGatsudoF) - 1)
		Else
			xintShu_ShoYoubi = Cint(agstrShimebi(5,0))
			xintShu_OwariYoubi = cfIIf(Cint(agstrShimebi(5,0)) = 1, 7, Cint(agstrShimebi(5,0)) - 1)
		End If
	Else
		' 月度指定の場合
		Call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(1,0),xstrDateF,xstrDateT)			
		xstrDateFrom = xstrDateF
		xstrDateTo = xstrDateT
		'週初曜日の設定
		If agintSyuukei = 1 Then
			'週計区分が『月初』の場合→月度開始日の曜日を取得
			xintShu_ShoYoubi = WeekDay(xstrDateF)
			xintShu_OwariYoubi = WeekDay(xstrDateT)
		Else
			xintShu_ShoYoubi = Cint(agstrShimebi(5,0))
			xintShu_OwariYoubi = cfIIf(Cint(agstrShimebi(5,0)) = 1, 7, Cint(agstrShimebi(5,0)) - 1)
		End If
	End If
	
	'週初曜日から日付Fromの日数差を求める
	If xintShu_ShoYoubi>WeekDay(xstrDateFrom) Then
		xintSpan = WeekDay(xstrDateFrom) + 7 - xintShu_ShoYoubi
	Else
		xintSpan = WeekDay(xstrDateFrom) - xintShu_ShoYoubi
	End If
	agstrSyuukeiDateF = Format(DateAdd("d",-xintSpan,xstrDateFrom),"yyyy/mm/dd")
	
	If xintShu_OwariYoubi < WeekDay(xstrDateTo) Then
		xintSpan = xintShu_OwariYoubi + 7 - WeekDay(xstrDateTo)
	Else
		xintSpan = xintShu_OwariYoubi - WeekDay(xstrDateTo)
	End If

	agstrSyuukeiDateT = Format(DateAdd("d",xintSpan,xstrDateTo),"yyyy/mm/dd")
	

	afGetShimebi = true
End function
%>


<%
Sub asSetSougoukeiFLG(rKessanbi,rGastudoFLG,rSyuSyoYoubi,rSougoukeiFLG)
'************************************************************************
'*  関数名　　: asSetSougoukeiFLG()
'*  機能概要　: 総合計出力フラグセット
'*  引数　　　: (IN)  rKessanbi    : 決算日
'*        　　: (IN)  rGastudoFLG  : 月度フラグ
'*        　　: (IN)  rSyuSyoYoubi : 週初曜日
'*        　　: (OUT) rSougoukeiFLG: 総合計フラグ
'*  備考　　　: ※総合計出力条件
'*              　本部ログイン時
'*              　　店舗選択無しが選ばれていること
'*              　FCジー・FCザー・SVRログイン時
'*              　　集計基点区分："週初曜日"の場合、全企業の決算日、月度ﾌﾗｸﾞ、週初曜日が同じであること。
'*              　　集計基点区分："月初"の場合、全企業の決算日、月度ﾌﾗｸﾞが同じであること。
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xResultTbl()
    
    If Right(Session("PROCID"),1) = 0 AND apstrReqSelTenpoCd <> "0" Then
        rSougoukeiFLG = False
    End If
    
    '総合計フラグ = False の時はそのまま抜ける
    If rSougoukeiFLG Then
	    xSql =""
	    xSql = xSql & "SELECT "
	    xSql = xSql & "      月度ﾌﾗｸﾞ "
	    xSql = xSql & "    , 決算日 "
	    xSql = xSql & "    , 週初曜日  "
	    xSql = xSql & "FROM "
	    xSql = xSql & "    M_企業 WITH(NOLOCK)  "
	    xSql = xSql & "WHERE "
	    xSql = xSql & "    企業CD = " & agintKigyoCd
		Call csMonitorLog("crw.asp", "asSetSougoukeiFLG")
	    select case cfMkArraySearchData(xSql,xRcdCount,xResultTbl,false)
	    case SQL_NG
	    'エラー
	    	'エラー時、ログ出力
	    	Call csOutputLogtxt(Err.Number, "asSetSougoukeiFLG(crw.asp):" & Err.Description & "：" & xSql, "Error",Session("PROCID"))
	    	Call asErrorHTML(SQL_NG)
	    	exit sub
	    	
	    case SQL_DATA_NONE
	    '検索データ無し
	    	Call asErrorHTML(SQL_DATA_NONE)
	    	exit sub
	    	
	    case SQL_SUCCESS
		    If rKessanbi = "" Then
		    	'初回、一時変数に保存
		    	rKessanbi = xResultTbl(0,0)
		    	rGastudoFLG = xResultTbl(1,0)
		    	rSyuSyoYoubi = xResultTbl(2,0)
		    Else
		    	'2回目以降
	            If agintSyuukei = 0 Then
	            	' 検索条件の「週計」が「週初曜日」の場合
                    rSougoukeiFLG = (Cint(rKessanbi) = Cint(xResultTbl(0,0))) AND (Cint(rGastudoFLG) = Cint(xResultTbl(1,0))) AND (Cint(rSyuSyoYoubi) = Cint(xResultTbl(2,0)))
	            Else
	            	' 検索条件の「週計」が「月初」の場合
                    rSougoukeiFLG = (Cint(rKessanbi) = Cint(xResultTbl(0,0))) AND (Cint(rGastudoFLG) = Cint(xResultTbl(1,0)))
	            End If
		    End If
	    end select
	    
    End If

End Sub

%>
<%
Function afGetMinusDisplayKbn()
'************************************************************************
'*  関数名　　: Function afGetMinusDisplayKbn()
'*  版数　　　: 001
'*  機能概要　: 帳票ﾏｲﾅｽ表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetMinusDisplayKbn = False 

	xSql = ""
	xSql = xSql & " SELECT 帳票ﾏｲﾅｽ表示区分"
	xSql = xSql & " FROM M_損益基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afGetMinusDisplayKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apstrMinusDispKbn = "0"
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り
			apstrMinusDispKbn = Cstr(xData(0,0))
	End Select

	afGetMinusDisplayKbn = True

End Function
%>
<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False

	'該当店舗を取得してセットする
	apstrSql = cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrKitenbi, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	
	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(1)
		exit function
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	case SQL_SUCCESS
	
		for xIndex = 0 to aglngTotalData -1
		
			if (xIndex <> 0) then
				agstrAllTenpoData = agstrAllTenpoData & ","
			end if
			
			if (apintFcKbn = "0") then
				'通常ログイン時は店舗CDのみ
				agstrAllTenpoData = agstrAllTenpoData & agstrTblData(1,xIndex)
			else
				'ｼﾞｰ・ｻﾞｰ・SVRログイン時は企業CD(0フォーマット)＋店舗CD(0フォーマット)
				agstrAllTenpoData = agstrAllTenpoData & "'" &  Right("0000000" & agstrTblData(0,xIndex),8) + Right("000" & agstrTblData(1,xIndex),4) & "'"
			end if
		next
	
	end select	
	
	
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (aglngTotalData - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(agstrTblData(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(agstrTblData(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(agstrTblData(0, xIdx - 1))) <> Trim(CStr(agstrTblData(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(agstrTblData(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(agstrTblData(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(agstrTblData(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If (apstrReqSelTenpoCd = "0") Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
Function afGetKintaiUseKubun(ByVal vstrKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKintaiUseKubun()
'*  機能概要    : [M_勤怠基本].[勤怠使用区分]を取得する
'*  引数        : ByVal vstrKigyoCd : 企業CD(IN)
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 19.2.4  No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*              : Rev 19.3.20 勤怠基本マスタ未登録時のバグ対応 by 岩武
'************************************************************************
Dim xSql
Dim xResultCnt
Dim xResultTbl()
Dim xResultCode

	afGetKintaiUseKubun = False

	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "   勤怠使用区分"
	xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "   SELECT DISTINCT"
	xSql = xSql & "     企業CD"
	xSql = xSql & "   FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	xSql = xSql & "   ) 対象店舗"
	xSql = xSql & " ) 対象企業"
	xSql = xSql & " ON 対象企業.企業CD = M_勤怠基本.企業CD"
	If vstrKigyoCd <> "0" Then
		xSql = xSql & " WHERE M_勤怠基本.企業CD = " & vstrKigyoCd
	End If

	'SQL実行
	xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xResultCnt, xResultTbl, "afGetKintaiUseKubun(crw.asp)", SESSION("PROCID"), False)
	Select Case xResultCode
	Case SQL_SUCCESS
		If xResultCnt > 1 Then
			apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH
		Else
			apstrKintaiUseKubun = CStr(xResultTbl(0, 0))
		End If
	Case SQL_DATA_NONE
		'データ無し処理
		apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018
	Case SQL_NG
		'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetKintaiUseKubun(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	End Select

	afGetKintaiUseKubun = True

End Function
%>

<%
Function afInsertData(apstrDate, apstrDateDiff)
'************************************************************************
'*  関数名      : Function afInsertData()
'*  機能概要    : SQL作成
'*  引数        : apstrDate: 検索対象年月
'*              : apstrDateDiff: 対象範囲日数
'*  戻り値      : True:正常, False:異常
'*  備考        :
'*  更新履歴　  : Rev 13.4.25 新規作成 by 佐藤
'*          　  : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*          　  : Rev 19.2.4 No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'************************************************************************
Dim apintidx
Dim xCnt
Dim apintSyuukeiKbn
Dim apstrNengetu
Dim xDateF
Dim xDateT


	afInsertData = False
	xCnt=0

	
	If apintDateMode = P_CON_KIKAN_RANGE Then
		If apstrDate < agstrNengetu Or agstrNengetuTo < apstrDate Then
			' 検索対象日時が帳票出力の範囲外の場合は週計区分に2を設定
			apintSyuukeiKbn = 2

		Else
			' 検索対象日時が帳票出力の範囲内ならば週計区分に(0:日明細 1:週計)を設定
			apintSyuukeiKbn = agintSyuukeiKbn
			' 検索対象年月に当月度を設定
			
		End If		
		If apstrDate < agstrDateF(0) Then
			apstrNengetu = Format(agstrDateF(1), "yyyy/mm")
			xDateF = agstrDateF(1)
			xDateT = agstrDateT(1)			
		ElseIf apstrDate > agstrDateT(0) Then
			apstrNengetu = Format(agstrDateF(2), "yyyy/mm")
			xDateF = agstrDateF(2)
			xDateT = agstrDateT(2)
		Else
			apstrNengetu = Format(agstrDateF(0), "yyyy/mm")
			xDateF = agstrDateF(0)
			xDateT = agstrDateT(0)
		End If		
	Else
		If apstrDate < agstrDateF(0) Or agstrDateT(0) < apstrDate Then
			' 検索対象日時が帳票出力の範囲外の場合は週計区分に2を設定
			apintSyuukeiKbn = 2
			
			If apstrDate < agstrDateF(0) Then
				' 検索対象年月に前月度を設定
				apstrNengetu = Format(DateAdd("m", -1, agstrNengetu), "yyyy/mm")
				xDateF = agstrDateF(1)
				xDateT = agstrDateT(1)
			Else
				' 検索対象年月に次月度を設定
				apstrNengetu = Format(DateAdd("m", 1, agstrNengetu), "yyyy/mm")
				xDateF = agstrDateF(2)
				xDateT = agstrDateT(2)
			End If
		Else
			' 検索対象日時が帳票出力の範囲内ならば週計区分に(0:日明細 1:週計)を設定
			apintSyuukeiKbn = agintSyuukeiKbn
			' 検索対象年月に当月度を設定
			apstrNengetu = agstrNengetu
			xDateF = agstrDateF(0)
			xDateT = agstrDateT(0)
			
		End If
	End If
	'SQL作成
	agstrSQL = ""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( SESSIONID"
	agstrSQL = agstrSQL & "     , 作成日時"
	agstrSQL = agstrSQL & "     , サーバー名"
	agstrSQL = agstrSQL & "     , 企業CD"
	agstrSQL = agstrSQL & "     , 企業CDL"
	agstrSQL = agstrSQL & "     , 企業名称L"
	agstrSQL = agstrSQL & "     , 企業名称R"
	agstrSQL = agstrSQL & "     , 店舗CD"
	agstrSQL = agstrSQL & "     , 店舗名称"
	agstrSQL = agstrSQL & "     , 業態地区CD"
	agstrSQL = agstrSQL & "     , 業態地区名称"
	agstrSQL = agstrSQL & "     , 対象年月"
	agstrSQL = agstrSQL & "     , 年月日"
	agstrSQL = agstrSQL & "     , 天候"
	agstrSQL = agstrSQL & "     , 純売上"
	agstrSQL = agstrSQL & "     , 純売上累計"
	agstrSQL = agstrSQL & "     , 伝票合計金額"
	agstrSQL = agstrSQL & "     , 伝票合計金額累計"
	agstrSQL = agstrSQL & "     , 人件費"
	agstrSQL = agstrSQL & "     , 人件費累計"
	agstrSQL = agstrSQL & "     , 予算金額"
	agstrSQL = agstrSQL & "     , 予算金額累計"
	agstrSQL = agstrSQL & "     , 週計区分"
	agstrSQL = agstrSQL & "     , 分析金額区分 "
	agstrSQL = agstrSQL & "     , 経費実績表示フラグ "
	agstrSQL = agstrSQL & "     , 明細罫線ﾌﾗｸﾞ "
	agstrSQL = agstrSQL & "     ) "
	agstrSQL = agstrSQL & "SELECT '" & apstrSessionID & "'"
	agstrSQL = agstrSQL & "     , '" & apstrSysDate & "'"
	agstrSQL = agstrSQL & "     , '" & cfGetServerName() & "'"
	agstrSQL = agstrSQL & "     , WK_TBL.企業CD "
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	agstrSQL = agstrSQL & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	agstrSQL = agstrSQL & "     , WK_TBL.店舗CD "
	agstrSQL = agstrSQL & "     , " & xstrItemTenpoNM & " AS 店舗名称"
	agstrSQL = agstrSQL & "     , 0 AS 業態地区CD "
	agstrSQL = agstrSQL & "     , '' AS 業態地区名称 "
	agstrSQL = agstrSQL & "     , '" & agstrTargetNengetsu & "' AS 対象年月 "
	agstrSQL = agstrSQL & "     , WK_TBL.年月日 "
	agstrSQL = agstrSQL & "     , IsNull( W_売上.天候 , 0 ) AS 天候 "
	agstrSQL = agstrSQL & "     , CASE WK_TBL.分析金額 "
	agstrSQL = agstrSQL & "			WHEN 0 THEN IsNull(W_売上.総売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 1 THEN IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "			WHEN 2 THEN IsNull(W_売上.純売上, 0) + IsNull(W_売上.消費税, 0) "
	agstrSQL = agstrSQL & "     	WHEN 3 THEN IsNull(W_売上.純売上, 0) "
	agstrSQL = agstrSQL & "     	ELSE IsNull(W_売上.総売上, 0) "
	agstrSQL = agstrSQL & "       END 純売上"
	
	agstrSQL = agstrSQL & "     , 0 AS 純売上累計 "

	agstrSQL = agstrSQL & "     , CASE WHEN (WK_TBL.分析金額 = 0 OR WK_TBL.分析金額 = 2) THEN "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) + IsNull(W_仕入.伝票外税消費税金額, 0) + IsNull(W_振替.伝票合計金額,0)"
	agstrSQL = agstrSQL & "     	ELSE "
	agstrSQL = agstrSQL & "     		IsNull(W_仕入.伝票合計金額, 0) + IsNull(W_振替.伝票合計金額,0)"
	agstrSQL = agstrSQL & "       END 伝票合計金額 "

	agstrSQL = agstrSQL & "     , 0 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "     , IsNull(W_人件費.人件費 , 0 ) AS 人件費 "
	agstrSQL = agstrSQL & "     , 0 AS 人件費累計 "
	
	If agintKeihiHyoujiKbn = 1 Then
		agstrSQL = agstrSQL & "     , IsNull(W_経費.予算金額 , 0 )  + IsNull(W_経費固定.予算固定金額 , 0 ) AS 予算金額 "
	else
		agstrSQL = agstrSQL & "     , IsNull(W_経費.予算金額 , 0 ) AS 予算金額 "
	end if	
	
	agstrSQL = agstrSQL & "     , 0 AS 予算金額累計 "

	agstrSQL = agstrSQL & "     , " & apintSyuukeiKbn & " AS 週計区分"

	agstrSQL = agstrSQL & "     , WK_TBL.分析金額"
	agstrSQL = agstrSQL & "     , " & agintKeihiHyoujiKbn & " AS 経費実績表示フラグ "
	agstrSQL = agstrSQL & "		, " & CfIIf(apblnMeisaiKeisenFlg, 1, 0) & " AS 明細罫線ﾌﾗｸﾞ"
	agstrSQL = agstrSQL & "  FROM (SELECT M_店舗.企業CD "
	agstrSQL = agstrSQL & " 		    , M_店舗.店舗CD"
	agstrSQL = agstrSQL & "             , M_店舗.店舗名称"
	agstrSQL = agstrSQL & " 		    , '" & apstrDate & "' as 年月日"
	agstrSQL = agstrSQL & "             , IsNull(M_売上基本.分析金額, 1) 分析金額"
	agstrSQL = agstrSQL & " 	     FROM M_企業 WITH(NOLOCK)"
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               (SELECT *"
	agstrSQL = agstrSQL & "                  FROM M_店舗 WITH(NOLOCK)"
	agstrSQL = agstrSQL & "                 WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "                   AND 店舗区分 = 0 "
	agstrSQL = agstrSQL & "                   AND 店舗CD in (" & agstrTenpoData & ") "
	agstrSQL = agstrSQL & " 	          ) M_店舗"
	agstrSQL = agstrSQL & " 		   ON M_企業.企業CD = M_店舗.企業CD"
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               (SELECT 企業CD, 分析金額"
	agstrSQL = agstrSQL & "                  FROM M_売上基本 WITH(NOLOCK)"
	agstrSQL = agstrSQL & "                 WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & " 	          ) M_売上基本"
	agstrSQL = agstrSQL & " 		   ON M_企業.企業CD = M_売上基本.企業CD"
	agstrSQL = agstrSQL & "         WHERE M_企業.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
	agstrSQL = agstrSQL & "       ) WK_TBL"
	'                     帳票表示設定JOIN
	agstrSQL = agstrSQL & xstrJoinSql
	'                     売上データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       (SELECT A_日別売上F.企業CD"
	agstrSQL = agstrSQL & "             , A_日別売上F.店舗CD"
	agstrSQL = agstrSQL & "             , A_日別売上F.売上日"
	agstrSQL = agstrSQL & "             , A_日別売上F.天候"
	agstrSQL = agstrSQL & "             , A_日別売上F.総売上 "
	agstrSQL = agstrSQL & "             , A_日別売上F.純売上 "
	agstrSQL = agstrSQL & "             , A_日別売上F.消費税 "
	agstrSQL = agstrSQL & "          FROM A_日別売上F WITH(NOLOCK)"
	agstrSQL = agstrSQL & "         WHERE 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
	agstrSQL = agstrSQL & "           AND 売上日 = '" & apstrDate & "' "
	agstrSQL = agstrSQL & "       ) W_売上"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_売上.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_売上.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_売上.売上日"
	'                     仕入データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       (SELECT TMP_仕入伝票HF.企業CD"
	agstrSQL = agstrSQL & "             , TMP_仕入伝票HF.店舗CD"
	agstrSQL = agstrSQL & "             , TMP_仕入伝票HF.精算仕入日"
	agstrSQL = agstrSQL & " 		    , Sum(case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then	'本部金額
		agstrSQL = agstrSQL & "				TMP_仕入伝票HF.伝票合計金額) as 伝票合計金額 "
	Else							'店舗金額
		agstrSQL = agstrSQL & "				TMP_仕入伝票HF.店舗伝票合計金額) as 伝票合計金額 "
	End If
	agstrSQL = agstrSQL & " 		    , Sum(case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
	If agintKingakuKbn = 0	 Then	'本部金額
		agstrSQL = agstrSQL & "				TMP_仕入伝票HF.伝票外税消費税金額) as 伝票外税消費税金額 "
	Else							'店舗金額
		agstrSQL = agstrSQL & "				TMP_仕入伝票HF.店舗伝票外税消費税金額) as 伝票外税消費税金額 "
	End If
	agstrSQL = agstrSQL & "          FROM W_S_仕入伝票HF_集約参照_合算データ AS TMP_仕入伝票HF WITH(NOLOCK) "
	agstrSQL = agstrSQL & "         INNER JOIN"
	agstrSQL = agstrSQL & "               (select * from M_科目 WITH(NOLOCK) where 企業CD = " & agintKigyoCd & " and 経費区分 <> 1 "
	agstrSQL = agstrSQL & "               ) M_科目"
	agstrSQL = agstrSQL & "            ON TMP_仕入伝票HF.企業CD = M_科目.企業CD"
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.科目CD = M_科目.科目CD "
	agstrSQL = agstrSQL & "          LEFT JOIN"
	agstrSQL = agstrSQL & "               M_店舗 WITH(NOLOCK)"
	agstrSQL = agstrSQL & "            ON TMP_仕入伝票HF.企業CD = M_店舗.企業CD"
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.店舗CD = M_店舗.店舗CD "
	agstrSQL = agstrSQL & "         WHERE TMP_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.店舗CD IN (" & agstrTenpoData & ") "
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.精算仕入日 = '" & apstrDate & "' "
	agstrSQL = agstrSQL & "           AND TMP_仕入伝票HF.経費区分 <>1  "
	agstrSQL = agstrSQL & " 	    GROUP BY"
	agstrSQL = agstrSQL & " 	          TMP_仕入伝票HF.企業CD"
	agstrSQL = agstrSQL & " 	        , TMP_仕入伝票HF.店舗CD"
	agstrSQL = agstrSQL & " 	        , TMP_仕入伝票HF.精算仕入日 "
	agstrSQL = agstrSQL & "       ) W_仕入"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_仕入.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_仕入.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_仕入.精算仕入日"


    '[社内間振替金額]設定が[仕入に含む]選択となっている場合
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       (SELECT 企業CD"
	agstrSQL = agstrSQL & "             , 店舗CD"
    agstrSQL = agstrSQL & "             , 振替日"
    agstrSQL = agstrSQL & "             , 伝票合計金額"
	agstrSQL = agstrSQL & "       FROM WF_日次損益_振替"
	agstrSQL = agstrSQL & "      WHERE 作成日時 = '" & apstrSysDate & "'  "
	agstrSQL = agstrSQL & "        AND SESSIONID = '" & apstrSessionID & "'  "
	agstrSQL = agstrSQL & "        AND 企業CD = " & agintKigyoCd
	agstrSQL = agstrSQL & "        AND 店舗CD IN (" & agstrTenpoData & ") "
	agstrSQL = agstrSQL & "        AND 振替日 = '" & apstrDate & "' "
	agstrSQL = agstrSQL & "        AND 科目 = 1"
	agstrSQL = agstrSQL & "        ) W_振替 "
	agstrSQL = agstrSQL & "        ON WK_TBL.企業CD = W_振替.企業CD" 
    agstrSQL = agstrSQL & "       AND WK_TBL.店舗CD = W_振替.店舗CD"
	agstrSQL = agstrSQL & "       AND WK_TBL.年月日 = W_振替.振替日"


	'                     人件費データJOIN
	agstrSQL = agstrSQL & "  LEFT JOIN"
	agstrSQL = agstrSQL & "       ("
	If agintJinkenhiHyoujiKbn = 0 Then
		' 勤怠データから人件費を取得
		agstrSQL = agstrSQL & "SELECT TMP_人件費.企業CD"
		agstrSQL = agstrSQL & "     , TMP_人件費.店舗CD"
		agstrSQL = agstrSQL & "     , TMP_人件費.年月日"
		agstrSQL = agstrSQL & "     , SUM(TMP_人件費.人件費) AS 人件費"
		agstrSQL = agstrSQL & "  FROM ("
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
			'勤怠2018以前
			agstrSQL = agstrSQL & "SELECT B_日別実働時間F.企業CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
			agstrSQL = agstrSQL & "	    , B_日別実働時間F.年月日"
			agstrSQL = agstrSQL & "	    , (SUM(B_日別実働時間F.人件費)"
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.月給人件費),0)"
			If apintKoutuuhi = 0 Then
				'交通費含む
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.交通費),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.応援交通費),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援先.応援交通費),0)"
			End If
			If apintCountMoney = 0 Then
				'ｶｳﾝﾄ金額含む
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額1),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額2),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠ｻﾌﾞ.ｶｳﾝﾄ金額3),0)"
			End If
			agstrSQL = agstrSQL & "	      ) AS 人件費 "
			agstrSQL = agstrSQL & "  FROM B_日別実働時間F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "  INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			agstrSQL = agstrSQL & "  ON B_日別実働時間F.企業CD = M_勤怠基本.企業CD"
			agstrSQL = agstrSQL & "  AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
			agstrSQL = agstrSQL & "  LEFT JOIN"
			agstrSQL = agstrSQL & "       (SELECT B_勤怠F.企業CD"
			agstrSQL = agstrSQL & "             , B_勤怠F.年月日"
			agstrSQL = agstrSQL & "             , B_勤怠F.店舗CD"
			agstrSQL = agstrSQL & "             , B_勤怠F.部署CD"
			'                                   ↓実労働時間が0以外の月給人件費は既に日別実働時間に加味されているため
			'                                   ↓実労働時間が0の場合のみ月給人件費を取得する
			agstrSQL = agstrSQL & "             , SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
			agstrSQL = agstrSQL & "             , SUM(B_応援F.応援交通費) as 応援交通費"
			agstrSQL = agstrSQL & "          FROM B_勤怠F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "          LEFT JOIN"
			agstrSQL = agstrSQL & "               B_勤怠ｻﾌﾞF WITH(NOLOCK)"
			agstrSQL = agstrSQL & "            ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD"
			agstrSQL = agstrSQL & "           AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD"
			agstrSQL = agstrSQL & "           AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日"
			agstrSQL = agstrSQL & "          LEFT JOIN"
			agstrSQL = agstrSQL & "               B_応援F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "            ON B_勤怠F.企業CD = B_応援F.企業CD"
			agstrSQL = agstrSQL & "           AND B_勤怠F.社員CD = B_応援F.社員CD"
			agstrSQL = agstrSQL & "           AND B_勤怠F.年月日 = B_応援F.年月日"
			agstrSQL = agstrSQL & "           AND B_応援F.交通費支払元 = 0 "
			agstrSQL = agstrSQL & "         WHERE B_勤怠F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "           AND B_勤怠F.店舗CD IN (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & "           AND B_勤怠F.年月日 = '" & apstrDate & "'"		
			agstrSQL = agstrSQL & "         GROUP BY"
			agstrSQL = agstrSQL & "               B_勤怠F.企業CD"
			agstrSQL = agstrSQL & "             , B_勤怠F.年月日"
			agstrSQL = agstrSQL & "             , B_勤怠F.店舗CD"
			agstrSQL = agstrSQL & "             , B_勤怠F.部署CD"
			agstrSQL = agstrSQL & "       ) AS TBL_勤怠ｻﾌﾞ"
			agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = TBL_勤怠ｻﾌﾞ.企業CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = TBL_勤怠ｻﾌﾞ.店舗CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = TBL_勤怠ｻﾌﾞ.年月日"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = TBL_勤怠ｻﾌﾞ.部署CD"
			'Rev 13.8.8 edit 交通費支払元店舗が複数存在した場合に人件費が複数計上されてしまうバグ対応
			'--Start
			'agstrSQL = agstrSQL & "  LEFT JOIN B_応援F SUB_応援先"
			agstrSQL = agstrSQL & "  LEFT JOIN ("
			agstrSQL = agstrSQL & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD, SUM(応援交通費) AS 応援交通費"
			agstrSQL = agstrSQL & "         FROM B_応援F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "        WHERE 交通費支払元 = 1"
			agstrSQL = agstrSQL & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			agstrSQL = agstrSQL & "       ) SUB_応援先"
			'--End
			agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = SUB_応援先.企業CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = SUB_応援先.店舗CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = SUB_応援先.年月日"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = SUB_応援先.部署CD"
			'Reb 13.8.8 edit
			'agstrSQL = agstrSQL & "   AND SUB_応援先.交通費支払元 = 1 "
			agstrSQL = agstrSQL & " WHERE B_日別実働時間F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD IN (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = '" & apstrDate & "'"
			agstrSQL = agstrSQL & " GROUP BY"
			agstrSQL = agstrSQL & "       B_日別実働時間F.企業CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.年月日"
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
			agstrSQL = agstrSQL & " UNION ALL "
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
			'勤怠2018移行済み
			agstrSQL = agstrSQL & "SELECT B_日別実働時間F.企業CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
			agstrSQL = agstrSQL & "	    , B_日別実働時間F.年月日"
			agstrSQL = agstrSQL & "	    , (SUM(B_日別実働時間F.人件費)"
			agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.月給人件費),0)"
			If apintKoutuuhi = 0 Then
				'交通費含む
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.交通費),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.応援交通費),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援先.応援交通費),0)"
			End If
			If apintCountMoney = 0 Then
				'ｶｳﾝﾄ金額含む
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.ｶｳﾝﾄ金額1),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.ｶｳﾝﾄ金額2),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.ｶｳﾝﾄ金額3),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.ｶｳﾝﾄ金額4),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(TBL_勤怠実績.ｶｳﾝﾄ金額5),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額1),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額2),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額3),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額4),0)"
				agstrSQL = agstrSQL & " + ISNULL(SUM(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額5),0)"
			End If
			agstrSQL = agstrSQL & "	      ) AS 人件費 "
			agstrSQL = agstrSQL & "  FROM B_日別実働時間F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "  INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			agstrSQL = agstrSQL & "  ON B_日別実働時間F.企業CD = M_勤怠基本.企業CD"
			agstrSQL = agstrSQL & "  AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
			agstrSQL = agstrSQL & "  LEFT JOIN"
			agstrSQL = agstrSQL & "       (SELECT B_勤怠実績F.企業CD"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.年月日"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.店舗CD"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.部署CD"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.交通費) AS 交通費"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4"
			agstrSQL = agstrSQL & "             , SUM(B_勤怠実績F.ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5"
			agstrSQL = agstrSQL & "             , SUM(B_応援実績F.応援交通費) as 応援交通費"
			agstrSQL = agstrSQL & "             , SUM(CASE WHEN B_勤怠実績F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費"
			agstrSQL = agstrSQL & "          FROM B_勤怠実績F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "          LEFT JOIN"
			agstrSQL = agstrSQL & "               B_応援実績F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "            ON B_勤怠実績F.企業CD = B_応援実績F.企業CD"
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.社員CD = B_応援実績F.社員CD"
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.年月日 = B_応援実績F.年月日"
			agstrSQL = agstrSQL & "           AND B_応援実績F.交通費支払元 = 0 "
			agstrSQL = agstrSQL & "          LEFT JOIN"
			agstrSQL = agstrSQL & "               B_勤怠ｻﾌﾞF WITH(NOLOCK)"
			agstrSQL = agstrSQL & "            ON B_勤怠実績F.企業CD = B_勤怠ｻﾌﾞF.企業CD"
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.社員CD = B_勤怠ｻﾌﾞF.社員CD"
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.年月日 = B_勤怠ｻﾌﾞF.年月日"
			agstrSQL = agstrSQL & "         WHERE B_勤怠実績F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.店舗CD IN (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & "           AND B_勤怠実績F.年月日 = '" & apstrDate & "'"		
			agstrSQL = agstrSQL & "         GROUP BY"
			agstrSQL = agstrSQL & "               B_勤怠実績F.企業CD"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.年月日"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.店舗CD"
			agstrSQL = agstrSQL & "             , B_勤怠実績F.部署CD"
			agstrSQL = agstrSQL & "       ) AS TBL_勤怠実績"
			agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = TBL_勤怠実績.企業CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = TBL_勤怠実績.店舗CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = TBL_勤怠実績.年月日"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = TBL_勤怠実績.部署CD"
			agstrSQL = agstrSQL & "  LEFT JOIN ("
			agstrSQL = agstrSQL & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD, SUM(応援交通費) AS 応援交通費"
			agstrSQL = agstrSQL & "         FROM B_応援実績F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "        WHERE 交通費支払元 = 1"
			agstrSQL = agstrSQL & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			agstrSQL = agstrSQL & "       ) SUB_応援先"
			agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = SUB_応援先.企業CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = SUB_応援先.店舗CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = SUB_応援先.年月日"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = SUB_応援先.部署CD"
			agstrSQL = agstrSQL & "  LEFT JOIN ("
			agstrSQL = agstrSQL & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD"
			agstrSQL = agstrSQL & "            , SUM(ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1"
			agstrSQL = agstrSQL & "            , SUM(ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2"
			agstrSQL = agstrSQL & "            , SUM(ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3"
			agstrSQL = agstrSQL & "            , SUM(ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4"
			agstrSQL = agstrSQL & "            , SUM(ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5"
			agstrSQL = agstrSQL & "         FROM B_応援実績F WITH(NOLOCK)"
			agstrSQL = agstrSQL & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			agstrSQL = agstrSQL & "       ) SUB_応援ｶｳﾝﾄ金額"
			agstrSQL = agstrSQL & "    ON B_日別実働時間F.企業CD = SUB_応援ｶｳﾝﾄ金額.企業CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD = SUB_応援ｶｳﾝﾄ金額.店舗CD"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = SUB_応援ｶｳﾝﾄ金額.年月日"
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.部署CD = SUB_応援ｶｳﾝﾄ金額.部署CD"
			agstrSQL = agstrSQL & " WHERE B_日別実働時間F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.店舗CD IN (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & "   AND B_日別実働時間F.年月日 = '" & apstrDate & "'"
			agstrSQL = agstrSQL & " GROUP BY"
			agstrSQL = agstrSQL & "       B_日別実働時間F.企業CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.店舗CD"
			agstrSQL = agstrSQL & "     , B_日別実働時間F.年月日"
		End If
		agstrSQL = agstrSQL & " ) TMP_人件費"
		agstrSQL = agstrSQL & " GROUP BY"
		agstrSQL = agstrSQL & "       TMP_人件費.企業CD"
		agstrSQL = agstrSQL & "     , TMP_人件費.店舗CD"
		agstrSQL = agstrSQL & "     , TMP_人件費.年月日"
	Else
		If agintKeihiHyoujiKbn = 1 Then
			' 経費実績から人件費を取得
			agstrSQL = agstrSQL & "SELECT F_経費実績F.企業CD"
			agstrSQL = agstrSQL & "     , F_経費実績F.店舗CD"
			agstrSQL = agstrSQL & "     , F_経費実績F.年月日"
			agstrSQL = agstrSQL & "     , Sum(F_経費実績F.実績金額) AS 人件費"
			agstrSQL = agstrSQL & "  FROM F_経費実績F WITH(NOLOCK)"
			agstrSQL = agstrSQL & " INNER JOIN"
			agstrSQL = agstrSQL & "       (SELECT * FROM M_科目 WITH(NOLOCK) WHERE 企業CD = " & agintKigyoCd & " AND 経費区分 = 1 AND 人件費区分 = 1 "
			agstrSQL = agstrSQL & "       ) M_科目"
			agstrSQL = agstrSQL & "    ON F_経費実績F.企業CD = M_科目.企業CD"
			agstrSQL = agstrSQL & "   AND F_経費実績F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " WHERE F_経費実績F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & "   AND F_経費実績F.店舗CD IN (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & "   AND F_経費実績F.年月日 = '" & apstrDate & "' "
			agstrSQL = agstrSQL & " GROUP BY"
			agstrSQL = agstrSQL & "       F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "
		Else
			' 経費予算から人件費を取得
			agstrSQL = agstrSQL & " 	select	F_経費予算F.企業CD, F_経費予算F.店舗CD, '" & apstrDate & "' as 年月日 "
			If apstrDate = agstrDateT(0) Or apstrDate = agstrDateT(1) Or apstrDate = agstrDateT(2) Then
				' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して人件費として設定
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	(ceiling((sum(F_経費予算F.予算金額) / " & apstrDateDiff & ")) "
					Else
						' 丸め区分が切捨ての場合
						agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 人件費 "
			Else
				' 処理対象日が月末日以外の日付の場合
				agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' 丸め区分が四捨五入の場合
					agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' 丸め区分が切り上げの場合
						agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
					Else
						' 丸め区分が切り捨ての場合
						agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " 	end as 人件費 "
			End If
			agstrSQL = agstrSQL & " 	from	F_経費予算F WITH(NOLOCK)  inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_科目 WITH(NOLOCK) where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 1 "
			agstrSQL = agstrSQL & " 	) as M_科目 on "
			agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
			agstrSQL = agstrSQL & " 	where	F_経費予算F.企業CD = " & agintKigyoCd
			agstrSQL = agstrSQL & " 	and F_経費予算F.店舗CD in (" & agstrTenpoData & ") "
			agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & apstrNengetu & "' "
			agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
		End If
	End If
	agstrSQL = agstrSQL & "       ) W_人件費"
	agstrSQL = agstrSQL & "    ON WK_TBL.企業CD = W_人件費.企業CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.店舗CD = W_人件費.店舗CD"
	agstrSQL = agstrSQL & "   AND WK_TBL.年月日 = W_人件費.年月日"
	'                     経費データJOIN
	agstrSQL = agstrSQL & " left join "
	agstrSQL = agstrSQL & " ( "
	If agintKeihiHyoujiKbn = 1 Then
        ' 経費実績から経費を取得
        agstrSQL = agstrSQL & "     SELECT  WK_経費実績.企業CD, WK_経費実績.店舗CD, WK_経費実績.年月日, SUM(WK_経費実績.実績金額) 予算金額 "
        agstrSQL = agstrSQL & "     FROM "
        agstrSQL = agstrSQL & "         (SELECT TMP_仕入伝票HF.企業CD, TMP_仕入伝票HF.店舗CD, TMP_仕入伝票HF.精算仕入日 年月日 "
        agstrSQL = agstrSQL & "             , SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
        agstrSQL = agstrSQL & "                         case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
        If agintKingakuKbn = 0 Then                         '本部金額
            agstrSQL = agstrSQL & "                         (伝票合計金額 + 伝票外税消費税金額) "
        Else                                                '店舗金額
            agstrSQL = agstrSQL & "                         (店舗伝票合計金額 + 店舗伝票外税消費税金額) "
        End If
        agstrSQL = agstrSQL & "                     ELSE "
        agstrSQL = agstrSQL & "                         case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
        If agintKingakuKbn = 0 Then                         '本部金額
            agstrSQL = agstrSQL & "                         伝票合計金額 "
        Else                                                '店舗金額
            agstrSQL = agstrSQL & "                         店舗伝票合計金額 "
        End If
        agstrSQL = agstrSQL & "                 END) 実績金額 "
        agstrSQL = agstrSQL & "             FROM W_S_仕入伝票HF_集約参照_合算データ WITH(NOLOCK) AS TMP_仕入伝票HF "
        agstrSQL = agstrSQL & "             INNER JOIN "
        agstrSQL = agstrSQL & "                 (SELECT * FROM M_科目 WITH(NOLOCK) "
        agstrSQL = agstrSQL & "                     WHERE   企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                         AND 経費区分 = 1 "
        agstrSQL = agstrSQL & "                         AND 人件費区分 = 0 "
        agstrSQL = agstrSQL & "                         AND 予算区分 <> 1 "
        agstrSQL = agstrSQL & "                 ) M_科目 "
        agstrSQL = agstrSQL & "             ON  TMP_仕入伝票HF.企業CD = M_科目.企業CD "
        agstrSQL = agstrSQL & "             AND TMP_仕入伝票HF.科目CD = M_科目.科目CD "
        agstrSQL = agstrSQL & "             LEFT JOIN"
        agstrSQL = agstrSQL & "                 (SELECT 企業CD, 分析金額"
        agstrSQL = agstrSQL & "                  FROM M_売上基本 WITH(NOLOCK) "
        agstrSQL = agstrSQL & "                  WHERE 企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                 ) M_売上基本"
        agstrSQL = agstrSQL & "             ON TMP_仕入伝票HF.企業CD = M_売上基本.企業CD"
		agstrSQL = agstrSQL & "             WHERE TMP_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & "             AND   TMP_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & "             AND   TMP_仕入伝票HF.企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "             AND   店舗CD IN (" & agstrTenpoData & ") "
        agstrSQL = agstrSQL & "             AND   精算仕入日 = '" & apstrDate & "' "
		agstrSQL = agstrSQL & "             AND   経費区分 = 1 AND  人件費区分 = 0 "
        agstrSQL = agstrSQL & "             GROUP BY TMP_仕入伝票HF.企業CD, TMP_仕入伝票HF.店舗CD, TMP_仕入伝票HF.精算仕入日 "

        agstrSQL = agstrSQL & "          UNION ALL "
        agstrSQL = agstrSQL & "          SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日, SUM(F_経費実績F.実績金額) 実績金額 "
        agstrSQL = agstrSQL & "             FROM F_経費実績F WITH(NOLOCK) "
        agstrSQL = agstrSQL & "             INNER JOIN "
        agstrSQL = agstrSQL & "                 (SELECT * FROM M_科目 WITH(NOLOCK) "
        agstrSQL = agstrSQL & "                     WHERE   企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                         AND 経費区分 = 1 "
        agstrSQL = agstrSQL & "                         AND 人件費区分 = 0 "
        agstrSQL = agstrSQL & "                         AND 予算区分 <> 1 "
        agstrSQL = agstrSQL & "                 ) M_科目 "
        agstrSQL = agstrSQL & "             ON  F_経費実績F.企業CD = M_科目.企業CD "
        agstrSQL = agstrSQL & "             AND F_経費実績F.科目CD = M_科目.科目CD "
        agstrSQL = agstrSQL & "             WHERE   F_経費実績F.企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "             AND F_経費実績F.店舗CD IN (" & agstrTenpoData & ") "
        agstrSQL = agstrSQL & "             AND F_経費実績F.年月日 = '" & apstrDate & "' "
        agstrSQL = agstrSQL & "             GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "

        If apintFurikaeHyoji = 0 Then
            '[社内間振替金額]設定が[仕入に含む]選択となっている場合
            agstrSQL = agstrSQL & "  UNION ALL"
            agstrSQL = agstrSQL & "       (SELECT 企業CD"
            agstrSQL = agstrSQL & "             , 店舗CD"
            agstrSQL = agstrSQL & "             , 振替日 年月日"
            agstrSQL = agstrSQL & "             , 伝票合計金額 実績金額"
            agstrSQL = agstrSQL & "          FROM WF_日次損益_振替 WITH(NOLOCK)"
            agstrSQL = agstrSQL & "         WHERE 作成日時 = '" & apstrSysDate & "'  "
            agstrSQL = agstrSQL & "           AND SESSIONID = '" & apstrSessionID & "'  "
            agstrSQL = agstrSQL & "           AND 企業CD = " & agintKigyoCd
            agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
            agstrSQL = agstrSQL & "           AND 振替日 = '" & apstrDate & "' "
            agstrSQL = agstrSQL & "           AND 科目 = 3"
            agstrSQL = agstrSQL & "        ) "
        End If
         agstrSQL = agstrSQL & "     )WK_経費実績"   
         agstrSQL = agstrSQL & "        GROUP BY WK_経費実績.企業CD"		
         agstrSQL = agstrSQL & "               , WK_経費実績.店舗CD"
         agstrSQL = agstrSQL & "               , WK_経費実績.年月日"
	Else
		' 経費予算から経費を取得
		agstrSQL = agstrSQL & " 	select F_経費予算F.企業CD, F_経費予算F.店舗CD"
		If apstrDate = agstrDateT(0) Or apstrDate = agstrDateT(1) Or apstrDate = agstrDateT(2) Then
			' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して経費として設定
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_経費予算F.予算金額) - "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	(ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	(Round((sum(F_経費予算F.予算金額) / " & apstrDateDiff & "), 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 予算金額 "
		Else
			agstrSQL = agstrSQL & " 	, case when sum(F_経費予算F.予算金額) is null then 0 else "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	ceiling(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	Round(sum(F_経費予算F.予算金額) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	end as 予算金額 "
		End If
		agstrSQL = agstrSQL & " 	, '" & apstrDate & "' as 年月日 "
		agstrSQL = agstrSQL & " 	from F_経費予算F WITH(NOLOCK) inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_科目 WITH(NOLOCK) where 企業CD = " & agintKigyoCd & " and 経費区分 = 1 and 人件費区分 = 0 "
		agstrSQL = agstrSQL & " 	) as M_科目 on "
		agstrSQL = agstrSQL & " 		F_経費予算F.企業CD = M_科目.企業CD and F_経費予算F.科目CD = M_科目.科目CD "
		agstrSQL = agstrSQL & " 	where F_経費予算F.企業CD = " & agintKigyoCd
		agstrSQL = agstrSQL & " 	and F_経費予算F.店舗CD in (" & agstrTenpoData & ") "
		agstrSQL = agstrSQL & " 	and F_経費予算F.年月 = '" & apstrNengetu & "' "
		agstrSQL = agstrSQL & " 	group by F_経費予算F.企業CD, F_経費予算F.店舗CD "
	End If
	
	agstrSQL = agstrSQL & " ) as W_経費 on "
	agstrSQL = agstrSQL & " 	WK_TBL.企業CD = W_経費.企業CD and "
	agstrSQL = agstrSQL & " 	WK_TBL.店舗CD = W_経費.店舗CD and "
	agstrSQL = agstrSQL & " 	WK_TBL.年月日 = W_経費.年月日 "
	
    If agintKeihiHyoujiKbn = 1 Then
        agstrSQL = agstrSQL & " left join "
        agstrSQL = agstrSQL & " ( "

        ' 経費実績から経費を取得
        agstrSQL = agstrSQL & "     SELECT  WK_経費実績.企業CD, WK_経費実績.店舗CD  "
        
        '日割り処理
		If (apstrDate = agstrDateT(0)) Or (apstrDate = agstrDateT(1)) Or (apstrDate = agstrDateT(2)) Then
			' 処理対象日が月末日ならば平均化して誤差の生じている分を加算して経費として設定
			agstrSQL = agstrSQL & " 	, case when SUM(WK_経費実績.実績金額) is null then 0 else "
			agstrSQL = agstrSQL & " 	SUM(WK_経費実績.実績金額) - "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	(Round((SUM(WK_経費実績.実績金額) / " & apstrDateDiff & "), 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	(ceiling(SUM(WK_経費実績.実績金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	(Round((SUM(WK_経費実績.実績金額) / " & apstrDateDiff & "), 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	* " & apstrDateDiff - 1 & ") end as 予算固定金額 "
		Else
			agstrSQL = agstrSQL & " 	, case when SUM(WK_経費実績.実績金額) is null then 0 else "
			If CLng(agintMarumeKubun) = 0 Then
				' 丸め区分が四捨五入の場合
				agstrSQL = agstrSQL & " 	Round(SUM(WK_経費実績.実績金額) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' 丸め区分が切り上げの場合
					agstrSQL = agstrSQL & " 	ceiling(SUM(WK_経費実績.実績金額) / " & apstrDateDiff & ") "
				Else
					' 丸め区分が切り捨ての場合
					agstrSQL = agstrSQL & " 	Round(SUM(WK_経費実績.実績金額) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " 	end as 予算固定金額 "
		End If

        agstrSQL = agstrSQL & "     FROM "
        agstrSQL = agstrSQL & "         (SELECT TMP_仕入伝票HF.企業CD, TMP_仕入伝票HF.店舗CD "
        agstrSQL = agstrSQL & "             , SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
        agstrSQL = agstrSQL & "                         case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
        If agintKingakuKbn = 0 Then                         '本部金額
            agstrSQL = agstrSQL & "                         (伝票合計金額 + 伝票外税消費税金額) "
        Else                                                '店舗金額
            agstrSQL = agstrSQL & "                         (店舗伝票合計金額 + 店舗伝票外税消費税金額) "
        End If
        agstrSQL = agstrSQL & "                     ELSE "
        agstrSQL = agstrSQL & "                         case when TMP_仕入伝票HF.伝票区分 = 1 then -1 else 1 end * "
        If agintKingakuKbn = 0 Then                         '本部金額
            agstrSQL = agstrSQL & "                         伝票合計金額 "
        Else                                                '店舗金額
            agstrSQL = agstrSQL & "                         店舗伝票合計金額 "
        End If
        agstrSQL = agstrSQL & "                 END) 実績金額 "
        agstrSQL = agstrSQL & "             FROM W_S_仕入伝票HF_集約参照_合算データ WITH(NOLOCK) AS TMP_仕入伝票HF "
        agstrSQL = agstrSQL & "             INNER JOIN "
        agstrSQL = agstrSQL & "                 (SELECT * FROM M_科目 WITH(NOLOCK) "
        agstrSQL = agstrSQL & "                     WHERE   企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                         AND 経費区分 = 1 "
        agstrSQL = agstrSQL & "                         AND 人件費区分 = 0 "
        agstrSQL = agstrSQL & "                         AND 予算区分 = 1 "
        agstrSQL = agstrSQL & "                 ) M_科目 "
        agstrSQL = agstrSQL & "             ON  TMP_仕入伝票HF.企業CD = M_科目.企業CD "
        agstrSQL = agstrSQL & "             AND TMP_仕入伝票HF.科目CD = M_科目.科目CD "
        agstrSQL = agstrSQL & "             LEFT JOIN"
        agstrSQL = agstrSQL & "                 (SELECT 企業CD, 分析金額"
        agstrSQL = agstrSQL & "                  FROM M_売上基本 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "                  WHERE 企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                 ) M_売上基本"
        agstrSQL = agstrSQL & "             ON    TMP_仕入伝票HF.企業CD = M_売上基本.企業CD"
		agstrSQL = agstrSQL & "             WHERE TMP_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & "             AND   TMP_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & "             AND   TMP_仕入伝票HF.企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "             AND   店舗CD IN (" & agstrTenpoData & ") "
        agstrSQL = agstrSQL & "             AND   (精算仕入日 >= '" & xDateF & "' and  精算仕入日 <= '" & xDateT & "') "
        agstrSQL = agstrSQL & "             GROUP BY TMP_仕入伝票HF.企業CD, TMP_仕入伝票HF.店舗CD, TMP_仕入伝票HF.精算仕入日 "

        agstrSQL = agstrSQL & "          UNION ALL "
        agstrSQL = agstrSQL & "          SELECT F_経費実績F.企業CD, F_経費実績F.店舗CD, SUM(F_経費実績F.実績金額) 実績金額 "
        agstrSQL = agstrSQL & "             FROM F_経費実績F WITH(NOLOCK) "
        agstrSQL = agstrSQL & "             INNER JOIN "
        agstrSQL = agstrSQL & "                 (SELECT * FROM M_科目 WITH(NOLOCK) "
        agstrSQL = agstrSQL & "                     WHERE   企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "                         AND 経費区分 = 1 "
        agstrSQL = agstrSQL & "                         AND 人件費区分 = 0 "
        agstrSQL = agstrSQL & "                         AND 予算区分 = 1 "
        agstrSQL = agstrSQL & "                 ) M_科目 "
        agstrSQL = agstrSQL & "             ON  F_経費実績F.企業CD = M_科目.企業CD "
        agstrSQL = agstrSQL & "             AND F_経費実績F.科目CD = M_科目.科目CD "
        agstrSQL = agstrSQL & "             WHERE   F_経費実績F.企業CD = " & agintKigyoCd
        agstrSQL = agstrSQL & "             AND F_経費実績F.店舗CD IN (" & agstrTenpoData & ") "
        agstrSQL = agstrSQL & "                 AND (F_経費実績F.年月日 >= '" & xDateF & "' and  F_経費実績F.年月日 <= '" & xDateT & "') "
        agstrSQL = agstrSQL & "             GROUP BY F_経費実績F.企業CD, F_経費実績F.店舗CD, F_経費実績F.年月日 "

        If apintFurikaeHyoji = 0 Then
            '[社内間振替金額]設定が[仕入に含む]選択となっている場合
            agstrSQL = agstrSQL & "  UNION ALL"
            agstrSQL = agstrSQL & "       (SELECT 企業CD"
            agstrSQL = agstrSQL & "             , 店舗CD"
            agstrSQL = agstrSQL & "             , SUM(伝票合計金額) 実績金額"
            agstrSQL = agstrSQL & "          FROM WF_日次損益_振替 WITH(NOLOCK)"
            agstrSQL = agstrSQL & "         WHERE 作成日時 = '" & apstrSysDate & "'  "
            agstrSQL = agstrSQL & "           AND SESSIONID = '" & apstrSessionID & "'  "
            agstrSQL = agstrSQL & "           AND 企業CD = " & agintKigyoCd
            agstrSQL = agstrSQL & "           AND 店舗CD IN (" & agstrTenpoData & ") "
            agstrSQL = agstrSQL & "           AND (振替日 >= '" & xDateF & "'"
            agstrSQL = agstrSQL & "           AND 振替日 <= '" & xDateT & "')"
            agstrSQL = agstrSQL & "           AND 科目 = 4"
            agstrSQL = agstrSQL & "      GROUP BY WF_日次損益_振替.企業CD" 
            agstrSQL = agstrSQL & "              ,WF_日次損益_振替.店舗CD"
            agstrSQL = agstrSQL & "        ) "
        End If

        agstrSQL = agstrSQL & "         ) WK_経費実績 "
        agstrSQL = agstrSQL & "     GROUP BY WK_経費実績.企業CD, WK_経費実績.店舗CD "

        agstrSQL = agstrSQL & " ) as W_経費固定 on "
        agstrSQL = agstrSQL & "     WK_TBL.企業CD = W_経費固定.企業CD and "
        agstrSQL = agstrSQL & "     WK_TBL.店舗CD = W_経費固定.店舗CD "
    End If

	Call csMonitorLog("crw.asp", "afInsertData")
	'SQL実行
	objConn.execute agstrSQL,xCnt
	
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	end if
	If xCnt=0 Then
		'データ無し
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	
	'正常終了
	afInsertData = True
	
End Function

Function afInsertSyuukeiData(apstrDate)
'************************************************************************
'*  関数名　　: Function afInsertSyuukeiData()
'*  版数　　　: 001
'*  機能概要　: 週計部分の登録を実行
'*  引数　　　: apstrDate: 検索対象日時
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
	Dim xCnt
	afInsertSyuukeiData = False

	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( "
	agstrSQL = agstrSQL & "       SESSIONID "
    agstrSQL = agstrSQL & " 	, 作成日時 "
    agstrSQL = agstrSQL & " 	, サーバー名 "
    agstrSQL = agstrSQL & " 	, 企業CD "
    agstrSQL = agstrSQL & " 	, 企業CDL "
    agstrSQL = agstrSQL & " 	, 企業名称L "
    agstrSQL = agstrSQL & " 	, 企業名称R "
    agstrSQL = agstrSQL & " 	, 店舗CD "
    agstrSQL = agstrSQL & " 	, 店舗名称 "
    agstrSQL = agstrSQL & " 	, 業態地区CD "
    agstrSQL = agstrSQL & " 	, 業態地区名称 "
    agstrSQL = agstrSQL & " 	, 対象年月 "
    agstrSQL = agstrSQL & " 	, 年月日 "
    agstrSQL = agstrSQL & " 	, 天候 "
    agstrSQL = agstrSQL & " 	, 純売上 "
    agstrSQL = agstrSQL & " 	, 純売上累計 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額累計 "
    agstrSQL = agstrSQL & " 	, 人件費 "
    agstrSQL = agstrSQL & " 	, 人件費累計 "
    agstrSQL = agstrSQL & " 	, 予算金額 "
    agstrSQL = agstrSQL & " 	, 予算金額累計 "
    agstrSQL = agstrSQL & " 	, 週計区分 "
	agstrSQL = agstrSQL & "     , 分析金額区分 "
	agstrSQL = agstrSQL & "     , 経費実績表示フラグ "
	agstrSQL = agstrSQL & "     , 明細罫線ﾌﾗｸﾞ "
    agstrSQL = agstrSQL & " 	) "
	agstrSQL = agstrSQL & "SELECT "
	agstrSQL = agstrSQL & "      SVF_日次損益表.SESSIONID "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.作成日時 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.サーバー名 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称R "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.店舗CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.店舗名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区名称 "
	agstrSQL = agstrSQL & "    , '" & agstrTargetNengetsu & "' AS 対象年月 "
	agstrSQL = agstrSQL & "    , '" & apstrDate & "'    AS 年月日 "
	agstrSQL = agstrSQL & "    , 0                 AS 天候 "
	agstrSQL = agstrSQL & "    , SUM(純売上)       AS 純売上 "
	agstrSQL = agstrSQL & "    , 0                 AS 純売上累計 "
	agstrSQL = agstrSQL & "    , SUM(伝票合計金額) AS 伝票合計金額 "
	agstrSQL = agstrSQL & "    , 0                 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "    , SUM(人件費)       AS 人件費 "
	agstrSQL = agstrSQL & "    , 0                 AS 人件費累計 "
	agstrSQL = agstrSQL & "    , SUM(予算金額)     AS 予算金額 "
	agstrSQL = agstrSQL & "    , 0                 AS 予算金額累計 "
	agstrSQL = agstrSQL & "    , 1                 AS 週計区分  "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.分析金額区分 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.経費実績表示フラグ "
	agstrSQL = agstrSQL & "    , 1 AS 明細罫線ﾌﾗｸﾞ "
	agstrSQL = agstrSQL & "FROM "
	agstrSQL = agstrSQL & "    SVF_日次損益表 "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "    SESSIONID = '" & apstrSessionID & "'  "
	agstrSQL = agstrSQL & "    AND 作成日時 = '" & apstrSysDate & "'  "
	agstrSQL = agstrSQL & "    AND サーバー名 = '" & cfGetServerName() & "'  "
	agstrSQL = agstrSQL & "    AND 年月日 BETWEEN '" & apstrDate & "' AND '" & Format(DateAdd("d", 6, apstrDate), "yyyy/mm/dd") & "'  "
	agstrSQL = agstrSQL & "    AND 企業CD = '" & agintKigyoCd & "'  "
	agstrSQL = agstrSQL & "GROUP BY "
	agstrSQL = agstrSQL & "    SESSIONID "
	agstrSQL = agstrSQL & "    , 作成日時 "
	agstrSQL = agstrSQL & "    , サーバー名 "
	agstrSQL = agstrSQL & "    , 企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称R "
	agstrSQL = agstrSQL & "    , 店舗CD "
	agstrSQL = agstrSQL & "    , 店舗名称 "
	agstrSQL = agstrSQL & "    , 業態地区CD "
	agstrSQL = agstrSQL & "    , 業態地区名称 "
	agstrSQL = agstrSQL & "    , 分析金額区分 "
	agstrSQL = agstrSQL & "    , 経費実績表示フラグ "

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertSyuukeiData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If


	afInsertSyuukeiData = True
End Function

Function afCreateWkTbl_Furikae(kamoku,xKigyoCd,xDateF,xDateT)
'************************************************************************
'*  関数名　　: Function afCreateWkTbl_Furikae(kamoku,xKigyoCd,xDateF,xDateT)
'*  版数　　　: 001
'*  機能概要　: WF_日次損益_振替の作成
'*  引数　　　: in 科目指定 (0:売上(※未使用)　1:仕入　2:人件費(※未使用)　3:経費　4:経費日割)
'*            : xKigyoCD (企業CD)
'*            : xDateF (選択対象年月日From)
'*            : xDateT (選択対象年月日To)
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
    Dim xCnt
    Dim xData()
    Dim xKamokuHenkanSetteiCnt

	afCreateWkTbl_Furikae = False

	agstrSQL =""
    agstrSQL = agstrSQL & "  SELECT *"
    agstrSQL = agstrSQL & "    FROM M_科目変換設定"
    agstrSQL = agstrSQL & "   WHERE 企業CD = " & xKigyoCd

	Select Case cfMkArraySearchData(agstrSQL,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afCreateWkTbl_Furikae(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			xKamokuHenkanSetteiCnt = 0
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り
			xKamokuHenkanSetteiCnt = 1
	End Select

	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO WF_日次損益_振替 "
	agstrSQL = agstrSQL & "     ( "
	agstrSQL = agstrSQL & "        作成日時"
	agstrSQL = agstrSQL & "      , SESSIONID"
    agstrSQL = agstrSQL & " 	 , 企業CD"
    agstrSQL = agstrSQL & " 	 , 店舗CD"
    agstrSQL = agstrSQL & " 	 , 振替日"
    agstrSQL = agstrSQL & " 	 , 伝票合計金額"
    agstrSQL = agstrSQL & " 	 , 科目"
    agstrSQL = agstrSQL & " 	)"

    agstrSQL = agstrSQL & "SELECT '" & apstrSysDate & "' AS 作成日時"
    agstrSQL = agstrSQL & " 	 , '" & apstrSessionID & "' AS SESSIONID"
    agstrSQL = agstrSQL & " 	 , UNION_振替.企業CD"
    agstrSQL = agstrSQL & " 	 , UNION_振替.店舗CD"
    agstrSQL = agstrSQL & " 	 , UNION_振替.振替日"
    agstrSQL = agstrSQL & " 	 , SUM(UNION_振替.伝票合計金額) AS 伝票合計金額 "
    agstrSQL = agstrSQL & " 	 , " & kamoku & " 科目"
    agstrSQL = agstrSQL & "  FROM ( "

    '振替元の振替実績抽出
    agstrSQL = agstrSQL & "         SELECT 振替.企業CD"
    agstrSQL = agstrSQL & "   	         , 振替.振替元店舗CD 店舗CD"
    agstrSQL = agstrSQL & "  	         , 振替.振替日"
    agstrSQL = agstrSQL & " 	         , -1 * SUM(振替.振替金額) AS 伝票合計金額"
    agstrSQL = agstrSQL & "           FROM "
    agstrSQL = agstrSQL & "               ( "
    agstrSQL = agstrSQL & "                 SELECT G_振替F.企業CD "
    agstrSQL = agstrSQL & "                      , G_振替F.振替元店舗CD"
    agstrSQL = agstrSQL & "                      , G_振替F.振替日"
    agstrSQL = agstrSQL & "                      , G_振替F.振替金額 振替金額"
    agstrSQL = agstrSQL & "                   FROM G_振替F WITH(NOLOCK) "
    agstrSQL = agstrSQL & "              LEFT JOIN S_振替伝票HF WITH(NOLOCK)"
    agstrSQL = agstrSQL & "                     ON S_振替伝票HF.企業CD = G_振替F.企業CD"
    agstrSQL = agstrSQL & "                    AND S_振替伝票HF.振替伝票番号 = G_振替F.振替伝票番号"
    agstrSQL = agstrSQL & "             INNER JOIN M_科目 WITH(NOLOCK)" 
    agstrSQL = agstrSQL & "                     ON G_振替F.企業CD = M_科目.企業CD"
    agstrSQL = agstrSQL & "                    AND "

    'S_振替伝票HF.振替元科目CDがNULLの場合はG_振替F.科目CD
    agstrSQL = agstrSQL & "              CASE WHEN S_振替伝票HF.振替元科目CD is null then G_振替F.科目CD"

    'S_振替伝票HF.振替元科目CD = 0の場合
    agstrSQL = agstrSQL & "                   WHEN S_振替伝票HF.振替元科目CD = 0 Then"

    If xKamokuHenkanSetteiCnt = 0 Then
        'M_科目変換設定」にレコードが無い
        agstrSQL = agstrSQL & "             (SELECT M_大分類.科目CD "
        agstrSQL = agstrSQL & "                FROM M_企業食材 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "          INNER JOIN M_大分類 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "                  ON M_企業食材.企業CD = M_大分類.企業CD"
        agstrSQL = agstrSQL & "                 AND M_企業食材.大分類CD = M_大分類.大分類CD"
        agstrSQL = agstrSQL & "               WHERE M_企業食材.企業CD = G_振替F.企業CD"
        agstrSQL = agstrSQL & "                 AND M_企業食材.企業食材CD = G_振替F.企業食材CD"
        agstrSQL = agstrSQL & "              )"
    Else
        '「M_科目変換設定」にレコードが有る
        agstrSQL = agstrSQL & "             (SELECT"
        agstrSQL = agstrSQL & "                 ISNULL(TBL_科目変換設定_優先順1.変換後科目CD,"
        agstrSQL = agstrSQL & "                 ISNULL(TBL_科目変換設定_優先順2.変換後科目CD,"
        agstrSQL = agstrSQL & "                 ISNULL(TBL_科目変換設定_優先順3.変換後科目CD,"
        agstrSQL = agstrSQL & "                 ISNULL(TBL_科目変換設定_優先順4.変換後科目CD,M_大分類.科目CD)))"
        agstrSQL = agstrSQL & "             ) AS 科目CD"
        agstrSQL = agstrSQL & "          FROM M_企業食材 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "    INNER JOIN M_大分類 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "            ON M_企業食材.企業CD = M_大分類.企業CD"
        agstrSQL = agstrSQL & "           AND M_企業食材.大分類CD = M_大分類.大分類CD"
        '優先順位1
        agstrSQL = agstrSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順1 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "            ON TBL_科目変換設定_優先順1.企業CD = G_振替F.企業CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順1.店舗CD = G_振替F.振替元店舗CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順1.部門CD = G_振替F.振替元部門CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順1.大分類CD = M_企業食材.大分類CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順1.中分類CD = M_企業食材.中分類CD"
        '優先順位2
        agstrSQL = agstrSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順2 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "            ON TBL_科目変換設定_優先順2.企業CD = G_振替F.企業CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順2.店舗CD = G_振替F.振替元店舗CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順2.部門CD = G_振替F.振替元部門CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順2.大分類CD = M_企業食材.大分類CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順2.中分類CD = 0"
        '優先順位3
        agstrSQL = agstrSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順3 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "            ON TBL_科目変換設定_優先順3.企業CD = G_振替F.企業CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順3.店舗CD = 0"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順3.部門CD = G_振替F.振替元部門CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順3.大分類CD = M_企業食材.大分類CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順3.中分類CD = M_企業食材.中分類CD"
        '優先順位4
        agstrSQL = agstrSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順4 WITH(NOLOCK)"
        agstrSQL = agstrSQL & "            ON TBL_科目変換設定_優先順4.企業CD = G_振替F.企業CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順4.店舗CD = 0"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順4.部門CD = G_振替F.振替元部門CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順4.大分類CD = M_企業食材.大分類CD"
        agstrSQL = agstrSQL & "           AND TBL_科目変換設定_優先順4.中分類CD = 0"

        agstrSQL = agstrSQL & "         WHERE M_企業食材.企業CD = G_振替F.企業CD" 
        agstrSQL = agstrSQL & "           AND M_企業食材.企業食材CD = G_振替F.企業食材CD"
        agstrSQL = agstrSQL & "             )"
    End if
        agstrSQL = agstrSQL & "      ELSE S_振替伝票HF.振替元科目CD"
        agstrSQL = agstrSQL & "      END = M_科目.科目CD"

    If kamoku = 1 Then
    '科目指定 = 1(仕入)の場合
         agstrSQL = agstrSQL & " AND 経費区分 <> 1 "
    ElseIf kamoku = 3 Then
    '科目指定 = 3(経費)の場合
         agstrSQL = agstrSQL & " AND 経費区分 = 1"
         agstrSQL = agstrSQL & " AND 人件費区分 = 0"
         agstrSQL = agstrSQL & " AND 予算区分 <> 1"
    ElseIf kamoku = 4 Then
    '科目指定 = 4(経費日割)の場合
         agstrSQL = agstrSQL & " AND 経費区分 = 1"
         agstrSQL = agstrSQL & " AND 人件費区分 = 0"
         agstrSQL = agstrSQL & " AND 予算区分 = 1"
    End If

    agstrSQL = agstrSQL & "      WHERE G_振替F.企業CD = " & xKigyoCd
    agstrSQL = agstrSQL & "        AND G_振替F.振替元店舗CD IN (" & agstrTenpoData & ") "
    agstrSQL = agstrSQL & "        AND G_振替F.振替日 BETWEEN '" & xDateF & "' AND '" & xDateT & "' "
    agstrSQL = agstrSQL & "        )振替"
    agstrSQL = agstrSQL & "   GROUP BY"
    agstrSQL = agstrSQL & "            振替.企業CD"
    agstrSQL = agstrSQL & "          , 振替.振替元店舗CD"
    agstrSQL = agstrSQL & "          , 振替.振替日"
    '振替先の振替実績抽出
    agstrSQL = agstrSQL & " UNION ALL"
	agstrSQL = agstrSQL & "      SELECT G_振替F.企業CD"
	agstrSQL = agstrSQL & "           , G_振替F.振替先店舗CD 店舗CD"
	agstrSQL = agstrSQL & "           , G_振替F.振替日"
	agstrSQL = agstrSQL & "           , SUM(G_振替F.振替金額) as 伝票合計金額"
    agstrSQL = agstrSQL & "        FROM G_振替F WITH(NOLOCK) "
    agstrSQL = agstrSQL & "  INNER JOIN M_科目 WITH(NOLOCK) "
    agstrSQL = agstrSQL & "          ON g_振替F.企業CD = M_科目.企業CD"
    agstrSQL = agstrSQL & "         AND G_振替F.科目CD = M_科目.科目CD"

    If kamoku = 1 Then
    '科目指定 = 1(仕入)の場合
         agstrSQL = agstrSQL & "    AND 経費区分 <> 1 "
    ElseIf kamoku = 3 Then
    '科目指定 = 3(経費)の場合
         agstrSQL = agstrSQL & "    AND 経費区分 = 1"
         agstrSQL = agstrSQL & "    AND 人件費区分 = 0"
         agstrSQL = agstrSQL & "    AND 予算区分 <> 1"
    ElseIf kamoku = 4 Then
    '科目指定 = 4(経費日割)の場合
         agstrSQL = agstrSQL & "    AND 経費区分 = 1"
         agstrSQL = agstrSQL & "    AND 人件費区分 = 0"
         agstrSQL = agstrSQL & "    AND 予算区分 = 1"
    End If

    agstrSQL = agstrSQL & "       WHERE G_振替F.企業CD = " & xKigyoCd
    agstrSQL = agstrSQL & "         AND G_振替F.振替先店舗CD IN (" & agstrTenpoData & ") "
    agstrSQL = agstrSQL & "         AND G_振替F.振替日 BETWEEN '" & xDateF & "' AND '" & xDateT & "' "
    agstrSQL = agstrSQL & "    GROUP BY"
    agstrSQL = agstrSQL & "             G_振替F.企業CD"
    agstrSQL = agstrSQL & "           , G_振替F.振替先店舗CD"
    agstrSQL = agstrSQL & "           , G_振替F.振替日"
    agstrSQL = agstrSQL & "        )UNION_振替"
    agstrSQL = agstrSQL & "    GROUP BY"
    agstrSQL = agstrSQL & "        UNION_振替.企業CD"
    agstrSQL = agstrSQL & "      , UNION_振替.店舗CD"              
    agstrSQL = agstrSQL & "      , UNION_振替.振替日"

	objConn.Execute agstrSQL

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afCreateWkTbl_Furikae(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afCreateWkTbl_Furikae = True

End Function

Function afDeleteSyuukeiData()
'************************************************************************
'*  関数名　　: Function afDeleteSyuukeiData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ無し(純売上=0 And 伝票合計金額=0 And 人件費=0 And 予算金額=0)の場合に削除
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xCnt
Dim xSql

	afDeleteSyuukeiData = False


	xSql = xSql & " DELETE"
	xSql = xSql & "   FROM SVF_日次損益表"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND 企業CD = " & agintKigyoCd
	xSql = xSql & "    AND 店舗CD IN (SELECT SVF_日次損益表.店舗CD"
	xSql = xSql & "                     FROM SVF_日次損益表 "
	xSql = xSql & "                    INNER JOIN (SELECT 店舗CD"
	xSql = xSql & "                                     , SUM(純売上) AS 純売上"
	xSql = xSql & "                                     , SUM(伝票合計金額) AS 伝票合計金額"
	xSql = xSql & "                                     , SUM(人件費) AS 人件費"
	xSql = xSql & "                                     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "                                  FROM SVF_日次損益表 "
	xSql = xSql & "                                 WHERE SESSIONID =  '" & apstrSessionID & "'"
	xSql = xSql & "                                   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "                                   AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "                                   AND 年月日 BETWEEN '" & agstrSyuukeiDateF & "' AND '" & agstrSyuukeiDateT & "'"
	xSql = xSql & "                                   AND 週計区分 = 0"
	xSql = xSql & "                                   AND 企業CD = " & agintKigyoCd
	xSql = xSql & "                                 GROUP BY 店舗CD"
	xSql = xSql & "                               ) AS W_削除対象店舗"
	xSql = xSql & "                            ON SVF_日次損益表.店舗CD = W_削除対象店舗.店舗CD"
	xSql = xSql & "                    WHERE SVF_日次損益表.SESSIONID =  '" & apstrSessionID & "'"
	xSql = xSql & "                      AND SVF_日次損益表.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "                      AND SVF_日次損益表.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "                      AND W_削除対象店舗.純売上 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.伝票合計金額 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.人件費 = 0"
	xSql = xSql & "                      AND W_削除対象店舗.予算金額 = 0"
	xSql = xSql & "                  )"

	objConn.Execute xSql, xCnt
	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afDeleteSyuukeiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afDeleteSyuukeiData = True
End Function

Function afInsertTotalData()
'************************************************************************
'*  関数名　　: Function afInsertTotalData()
'*  版数　　　: 001
'*  機能概要　: 合計ページ分の登録を実行
'*  引数　　　: apstrDate: 検索対象日時
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
	Dim xCnt
	
	afInsertTotalData = False
	

	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO SVF_日次損益表 "
	agstrSQL = agstrSQL & "     ( "
	agstrSQL = agstrSQL & "       SESSIONID "
    agstrSQL = agstrSQL & " 	, 作成日時 "
    agstrSQL = agstrSQL & "     , サーバー名"
    agstrSQL = agstrSQL & " 	, 企業CD "
    agstrSQL = agstrSQL & " 	, 企業CDL "
    agstrSQL = agstrSQL & " 	, 企業名称L "
    agstrSQL = agstrSQL & " 	, 企業名称R "
    agstrSQL = agstrSQL & " 	, 店舗CD "
    agstrSQL = agstrSQL & " 	, 店舗名称 "
    agstrSQL = agstrSQL & " 	, 業態地区CD "
    agstrSQL = agstrSQL & " 	, 業態地区名称 "
    agstrSQL = agstrSQL & " 	, 対象年月 "
    agstrSQL = agstrSQL & " 	, 年月日 "
    agstrSQL = agstrSQL & " 	, 天候 "
    agstrSQL = agstrSQL & " 	, 純売上 "
    agstrSQL = agstrSQL & " 	, 純売上累計 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額 "
    agstrSQL = agstrSQL & " 	, 伝票合計金額累計 "
    agstrSQL = agstrSQL & " 	, 人件費 "
    agstrSQL = agstrSQL & " 	, 人件費累計 "
    agstrSQL = agstrSQL & " 	, 予算金額 "
    agstrSQL = agstrSQL & " 	, 予算金額累計 "
    agstrSQL = agstrSQL & " 	, 週計区分 "
    agstrSQL = agstrSQL & " 	, 分析金額区分 "
    agstrSQL = agstrSQL & " 	, 経費実績表示フラグ "
    agstrSQL = agstrSQL & " 	, 明細罫線ﾌﾗｸﾞ "
    agstrSQL = agstrSQL & " 	) "
	agstrSQL = agstrSQL & "SELECT "
	agstrSQL = agstrSQL & "      SVF_日次損益表.SESSIONID "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.作成日時 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.サーバー名 "
	agstrSQL = agstrSQL & "    , 99999999 AS 企業CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業CDL "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.企業名称L "
	agstrSQL = agstrSQL & "    , NULL AS 企業名称R "
	agstrSQL = agstrSQL & "    , 99999 AS 店舗CD "
	agstrSQL = agstrSQL & "    , '総合計' AS 店舗名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区CD "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.業態地区名称 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.対象年月 "
	agstrSQL = agstrSQL & "    , SVF_日次損益表.年月日 "
	agstrSQL = agstrSQL & "    , 0 AS 天候 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.純売上) AS 純売上 "
	agstrSQL = agstrSQL & "    , 0 AS 純売上累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.伝票合計金額) AS 伝票合計金額 "
	agstrSQL = agstrSQL & "    , 0 AS 伝票合計金額累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.人件費) AS 人件費 "
	agstrSQL = agstrSQL & "    , 0 AS 人件費累計 "
	agstrSQL = agstrSQL & "    , SUM(SVF_日次損益表.予算金額) AS 予算金額 "
	agstrSQL = agstrSQL & "    , 0 AS 予算金額累計 " 
	agstrSQL = agstrSQL & "    , 週計区分 " 
	agstrSQL = agstrSQL & "    , 9 AS 分析金額区分 "
	agstrSQL = agstrSQL & "    , 経費実績表示フラグ "
	agstrSQL = agstrSQL & "    , 明細罫線ﾌﾗｸﾞ "
	agstrSQL = agstrSQL & "FROM "
	agstrSQL = agstrSQL & "    SVF_日次損益表 "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "    SESSIONID = '" & apstrSessionID & "'  "
	agstrSQL = agstrSQL & "    AND 作成日時 = '" & apstrSysDate & "'  "
	agstrSQL = agstrSQL & "    AND サーバー名 = '" & cfGetServerName() & "'  "
	agstrSQL = agstrSQL & "GROUP BY "
	agstrSQL = agstrSQL & "    SESSIONID "
	agstrSQL = agstrSQL & "    , 作成日時 "
	agstrSQL = agstrSQL & "    , サーバー名 "
	agstrSQL = agstrSQL & "    , 企業CDL "
	agstrSQL = agstrSQL & "    , 企業名称L "
	agstrSQL = agstrSQL & "    , 業態地区CD "
	agstrSQL = agstrSQL & "    , 業態地区名称 "
	agstrSQL = agstrSQL & "    , 対象年月 "
	agstrSQL = agstrSQL & "    , 年月日 "
	agstrSQL = agstrSQL & "    , 週計区分 "
	agstrSQL = agstrSQL & "    , 経費実績表示フラグ "
	agstrSQL = agstrSQL & "    , 明細罫線ﾌﾗｸﾞ "

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertTotalData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	afInsertTotalData = True
End Function

Function afDeleteWKFrikaeData()
'************************************************************************
'*  関数名　　: Function afDeleteWKFrikaeData()
'*  版数　　　: 001
'*  機能概要　: WF_日次損益_振替のデータを削除
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************    
    Dim dSQL

    afDeleteWKFrikaeData = False

         
    dSQL = ""
    dSQL = dSQL &   "   DELETE FROM WF_日次損益_振替"
    dSQL = dSQL &   "         WHERE SESSIONID = '" & apstrSessionID & "' "
    dSQL = dSQL &   "           AND 作成日時 = '" & apstrSysDate & "' "    

    objConn.Execute dSQL

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afDeleteWKFrikaeData(crw.asp):" & err.Description & "【SQL】" & dSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afDeleteWKFrikaeData = True

End Function


Function afInsertSelectTenpo()
'************************************************************************
'*  関数名　　: Function afInsertSelectTenpo()
'*  版数　　　: 001
'*  機能概要　: W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 21.5.11 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	
	afInsertSelectTenpo = False

'エラー時も次のステップへ進む
On Error Resume Next
	
    '事前削除
    agstrSQL =""
    agstrSQL = agstrSQL & "DELETE "
    agstrSQL = agstrSQL & "FROM W_バッチ連携抽出条件_選択店舗 "
	agstrSQL = agstrSQL & " WHERE 作成日時 = '" & apstrSysDate & "'"
	agstrSQL = agstrSQL & "   AND AspitID  = '" & CStr(Session("AspitId")) & "'"

    objConn.Execute agstrSQL, xCnt

    If err <> 0 Then
	    'エラー時、ログ出力
	    Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("AspitId"))
	    Call asErrorHTML(SQL_NG)
	    Exit Function
    End If

    '登録実行
	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO W_バッチ連携抽出条件_選択店舗 "
	agstrSQL = agstrSQL & "     ( 作成日時"
	agstrSQL = agstrSQL & "     , AspitID"
	agstrSQL = agstrSQL & "     , 企業CD"
	agstrSQL = agstrSQL & "     , 店舗CD"
	agstrSQL = agstrSQL & "     ) "
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		agstrSQL = agstrSQL & " VALUES ("
		agstrSQL = agstrSQL & "  '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & ", '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & ", " & SESSION("wk_ComCD")
		agstrSQL = agstrSQL & ", " & SESSION("wk_BrcCD")
		agstrSQL = agstrSQL & " )"
	Else
		agstrSQL = agstrSQL & "SELECT '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & "     , '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & "     , 企業CD"
		agstrSQL = agstrSQL & "     , 店舗CD"
		agstrSQL = agstrSQL & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, "", apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		agstrSQL = agstrSQL & "       ) TMP_店舗"
	End If

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("AspitId"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	afInsertSelectTenpo = True
End Function

Function afExecutePreProcedure_ShiireShuuyaku()
'************************************************************************
'* 関数名     : Function afExecutePreProcedure_ShiireShuuyaku
'* 機能概要   : 事前プロシージャ実行（仕入伝票集約）
'* 引数       : 無し
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.13 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	
	afExecutePreProcedure_ShiireShuuyaku = False
	
On Error Resume Next
	
	'プロシージャを実行
	agstrSQL = ""
	agstrSQL = agstrSQL & "EXEC [dbo].[PS_仕入伝票_集約参照_合算データ作成] "
	agstrSQL = agstrSQL & " @CreateDateTime='" & apstrSysDate & "'"
	agstrSQL = agstrSQL & ",@AspitId='" & CStr(Session("AspitId")) & "'"
	If apintDateMode = P_CON_KIKAN_SINGLE_MONTH Then
	    agstrSQL = agstrSQL & ",@JyokenDateKbn=2"
	    agstrSQL = agstrSQL & ",@JyokenDate=''" '抽出開始日＝終了日
		agstrSQL = agstrSQL & ",@JyokenGetsudo='" & agstrNengetu & "'"
	Else
	    agstrSQL = agstrSQL & ",@JyokenDateKbn=1"
	    agstrSQL = agstrSQL & ",@JyokenDate='" & agstrNengetu & agstrNengetuTo & "'" '抽出開始日＝終了日
		agstrSQL = agstrSQL & ",@JyokenGetsudo=''"
		End If
	agstrSQL = agstrSQL & ",@TargetKbn=1"
	'クエリ実行
	asOutputDebugModeSqlLogTxt("afExecutePreProcedure_ShiireShuuyaku(crw.asp)")
	objConn.execute agstrSQL, xCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure_ShiireShuuyaku(crw.asp):" & err.Description & "【SQL】" & agstrSQL
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afExecutePreProcedure_ShiireShuuyaku = True
	
End Function

%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xCnt


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CInt(apintDispMode) = 1 Then
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "   SVF_日次損益表.企業CDL "
		apstrSql = apstrSql & " , SVF_日次損益表.企業名称L "
		apstrSql = apstrSql & " , SVF_日次損益表.店舗CD "
		apstrSql = apstrSql & " , SVF_日次損益表.店舗名称 "
		apstrSql = apstrSql & " , SVF_日次損益表.企業名称R "
		
		apstrSql = apstrSql & " , SVF_日次損益表.対象年月 "
		apstrSql = apstrSql & " , SVF_日次損益表.年月日 "
		apstrSql = apstrSql & " , SVF_日次損益表.天候 "
		
		apstrSql = apstrSql & " , SVF_日次損益表.純売上 "
		apstrSql = apstrSql & " , SVF_日次損益表.伝票合計金額 "
		apstrSql = apstrSql & " , SVF_日次損益表.人件費 "
		apstrSql = apstrSql & " , SVF_日次損益表.予算金額 "
		apstrSql = apstrSql & " , SVF_日次損益表.週計区分 "
		apstrSql = apstrSql & " , SVF_日次損益表.分析金額区分 "

		'曜日文字色スタイル用クラス名を取得
		apstrSql = apstrSql & " , CASE WHEN M_祝祭日.年月日 IS NOT NULL "
		apstrSql = apstrSql & "        THEN 'colorHoliday' "
		apstrSql = apstrSql & "        ELSE 'colorWeekDay' + CONVERT(varchar, DATEPART(weekday, SVF_日次損益表.年月日)) "
		apstrSql = apstrSql & "    END AS 曜日文字色スタイル "
	Else
		apstrSql = ""
		apstrSql = apstrSql & "SELECT * "
		apstrSql = apstrSql & " , " & apintDateMode & " AS 対象日付モード"

'       SVF表示文の分岐(交通費とカウント金額)
        If apintKoutuuhi = 0 AND apintCountMoney = 0 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含む]  カウント金額：[人件費に含む] ' AS 人件費表示情報 "
        ElseIf apintKoutuuhi = 0 AND apintCountMoney = 1 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含む]  カウント金額：[人件費に含まない] ' AS 人件費表示情報 "
        ElseIf apintKoutuuhi = 1 AND apintCountMoney = 0 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含まない]  カウント金額：[人件費に含む] ' AS 人件費表示情報 "
        Else 
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含まない]  カウント金額：[人件費に含まない] ' AS 人件費表示情報 "
        End If

'       SVF表示文の分岐(社内間振替金額)
        If apintFurikaeHyoji = 0 Then 
            apstrSql = apstrSql & "		, ' 社内間振替金額：[仕入金額に含む] ' AS 振替表示情報 "
        ElseIf apintFurikaeHyoji = 1 Then 
            apstrSql = apstrSql & "		, ' 社内間振替金額：[仕入金額に含まない] ' AS 振替表示情報 "
        Else 
            apstrSql = apstrSql & "		, ' ' AS 振替表示情報 "
        End If

	End If
	
	'********  改ページ処理'
	apstrSql = apstrSql & " , RIGHT('00000000' + CONVERT(Varchar,SVF_日次損益表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVF_日次損益表.店舗CD), 4) AS 改ページキー "
	
	'** FROM **
	apstrSql = apstrSql & "  FROM SVF_日次損益表 WITH(NOLOCK) "
	
	If CInt(apintDispMode) = 1 Then
		'明細表示時のみ、M_祝祭日マスタをJOIN
		apstrSql = apstrSql & "  LEFT JOIN M_祝祭日 "
		apstrSql = apstrSql & "    ON M_祝祭日.年月日 = SVF_日次損益表.年月日 "
	End If

	'** WHERE **
	apstrSql = apstrSql & " WHERE SVF_日次損益表.SESSIONID = '" & apstrSessionID & "' "
	apstrSql = apstrSql & "   AND SVF_日次損益表.作成日時 = '" & apstrSysDate & "' "
	apstrSql = apstrSql & "   AND SVF_日次損益表.サーバー名 = '" & cfGetServerName() & "' "
	apstrSql = apstrSql & "   AND SVF_日次損益表.週計区分 IN (0, 1)  "

	
	'------------------------------------------------------
	'明細HTML表示時は、店舗コードを条件に含める
	'------------------------------------------------------
	If (apintAddJyoken = "1") Then
		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,SVF_日次損益表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVF_日次損益表.店舗CD), 4)) = " & apstrSelectTenpoCd
	End If
	
	'** ORDER BY **
 	apstrSql = apstrSql & " ORDER BY CASE WHEN SVF_日次損益表.企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE SVF_日次損益表.企業CD END "
	apstrSql = apstrSql & "        , SVF_日次損益表.店舗CD "
	apstrSql = apstrSql & "        , SVF_日次損益表.週計区分 "
	apstrSql = apstrSql & "        , SVF_日次損益表.年月日 "
	
	If apintDispMode = 1 Then
	'明細の場合ﾃﾞｰﾀを取得
		Select Case cfMkArraySearchData(apstrSql, xCnt, apstrMeisaiData, False)
		Case SQL_DATA_NONE
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
			Exit Function
		End Select
	Else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, False)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(SQL_NG)
				Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrPgID)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				apintError = SQL_DATA_NONE
				Call asErrorHTML(SQL_DATA_NONE)
				Exit Function
		End Select
	End If

	afCreateSQL = True


End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	xobjSvf.pLayoutFileName = "tfr020.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apstrMinusDispKbn


	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption + 'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tfr020/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
	
	
End Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetTenpoData = False

	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If CInt(apintTenpoKbn) <> 1 Then
		'企業CD8桁0埋め + 店舗CD4桁0埋め
		apstrSelectTenpoCd = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)
		afGetTenpoData = True
		Exit Function
	End If

	'SQL作成
	xSql = "SELECT 店舗CD, 店舗名称,企業CD FROM SVF_日次損益表 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD, 店舗名称 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	apintTenpoCnt = xCnt -1

	If cstr(apstrSelectTenpoCd) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoData(2,0), 8) & Right("0000" & apstrSelTenpoData(0,0), 4)
	End If

	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	If (CInt(apintFcKbn) = 1 Or CInt(apintFcKbn) = 2) Then
		If Not(afGetKigyoNm(Left(apstrSelectTenpoCd, 8))) Then
			Exit Function
		End If
	End If

	afGetTenpoData = True

End Function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	'初期化
	afGetKigyoNm = False
	
	if (xKigyoCd = "99999999") then
		apstrDispKigyoNm = ""
		afGetKigyoNm = True
		exit function
	end if

	xSql = "SELECT 企業略称 FROM M_企業 WITH(NOLOCK) WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "

	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	apstrDispKigyoNm = xData(0,0)

	afGetKigyoNm = True

End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'*  更新履歴　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xDispPDFTbl  'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
Dim xDispPDFAll  'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF     'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo'PDF(店舗ログイン用)ﾎﾞﾀﾝ表示切替

Dim xKeihiKbnNm
Dim xJinkenhiKbnNm
Dim xShukeiKbnNm
Dim xKingakuKbnNm
Dim xKotsuhibnNm
Dim xCountKbnNm
Dim xFurikaeKbnNm


	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
	
	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn = "hidden"
	apblnNextBtn = "hidden"
	apblnBtnTable = "display:none;"	
	
	if (cint(apintTenpoKbn) = 1 or (cint(apintFcKbn) = 1) or (cint(apintFcKbn) = 2)) then 
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		for xIdx = 0 to apintTenpoCnt
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
			if cstr(xVal) = cstr(apstrSelectTenpoCd) then 
				xSelectIdx = xIdx
			end if
		next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		if 0 < xSelectIdx then
			apblnBackBtn = "visible"
		end if 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		if xSelectIdx < apintTenpoCnt then
			apblnNextBtn = "visible"
		end if
	end if
	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if apblnBackBtn = "visible" or apblnNextBtn = "visible" then
		apblnBtnTable = "display:block;"
	end if
	
		
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
	if cint(apintTenpoKbn) = 1 then
	    if apintTenpoCnt > 0 then
		    xDispPDFAll = "display:block;"
	    end if
	end if

	if (apintTenpoCnt >= 0) then
		xDispPDF = "display:block;"
	end if
	
	'店舗ﾛｸﾞｲﾝ時はデータ出力ボタンのみ
	if (apintTenpoKbn = 0) then
		xDispPDFTenpo = "display:block;"
		xDispPDFAll = "display:none;"
		xDispPDF = "display:none;"
	end if
	
	
	if xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" then
		xDispPDFTbl = "display:block;"
	end if
	


	'経費表示区分
	select case cint(agintKeihiHyoujiKbn)
	case 0
		xKeihiKbnNm = "予算"
	case 1
		xKeihiKbnNm = "実績"
	case else
		xKeihiKbnNm = ""
	end select
	
	'人件費表示区分
	select case cint(agintJinkenhiHyoujiKbn)
	case 0
		xJinkenhiKbnNm = "勤怠"
	case 1
		xJinkenhiKbnNm = "経費"
	case else
		xJinkenhiKbnNm = ""
	end select
	
	'週計区分
	select case cint(agintSyuukei)
	case 0
		xShukeiKbnNm = "週初曜日"
	case 1
		xShukeiKbnNm = "月初"
	case else
		xShukeiKbnNm = ""
	end select
	
	'金額表示区分
	select case cint(agintKingakuKbn)
	case 0
		xKingakuKbnNm = "本部仕入金額"
	case 1
		xKingakuKbnNm = "店舗仕入金額"
	case else
		xKingakuKbnNm = ""
	end select	
	
	'交通費表示
	select case cint(apintKoutuuhi)
	case 0
		xKotsuhibnNm = "人件費に含む"
	case 1
		xKotsuhibnNm = "表示しない"
	case else
		xKotsuhibnNm = ""
	end select	
	
	'ｶｳﾝﾄ金額
	select case cint(apintCountMoney)
	case 0
		xCountKbnNm = "人件費に含む"
	case 1
		xCountKbnNm = "表示しない"
	case else
		xCountKbnNm = ""
	end select
    
	'社内間振替金額
	select case cint(apintFurikaeHyoji)
	case 0
		xFurikaeKbnNm = "仕入に含む"
	case 1
		xFurikaeKbnNm = "表示しない"
	case else
		xFurikaeKbnNm = ""
	end select    
    			
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  
  
<div id="divMeisai_jouken" style="width:800px;">
<br>
<!-- 前へ / 次へ ボタン -->	
	<table style="<%=apblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0');" style="visibility:<%=apblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1');" style="visibility:<%=apblnNextBtn%>" />
			</td>
		</tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divKensakuFrame" >
	<table class="tbl_link">
	<colgroup>
	    <col width="110px">
	    <col width="300px">
	    <col width="115px">
	    <col width="275px">
	</colgroup>
		<tr>
		<% If apintDateMode = P_CON_KIKAN_SINGLE_MONTH Then %>
			<td>対象月</td>
		<% Else %>
			<td>対象日</td>
		<% End If %>
			<td colspan="3">：&nbsp;&nbsp;<%=apstrMeisaiData(P_CON_COL_NENGETSU,0)%>
			</td>		
		</tr>
		
		<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		if (cint(apintFcKbn) = 1 or cint(apintFcKbn) = 2) then %>
			<tr>
			
				<%  if (Left(apstrSelectTenpoCd, 8) = "99999999") then %>
					<td>企業名</td>
				<%  else %>
					<%  if cint(apintFcKbn) = 1 then %>
						<td>企業名(R)</td>
					<%  else %>
						<td>企業名(E)</td>
					<%  end if %>				
				<%  end if %>
			    
				<td>：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
				<td>店舗名</td>
				<td>：&nbsp;
					<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
					<%	for xIdx = 0 to apintTenpoCnt
							if cint(apintTenpoTani) = 4 Then
								xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8)
							Else
								xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
							end if
							if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
								<option value="<%=xVal%>" selected>
								  <%=apstrSelTenpoData(1, xIdx)%></option>
				     <%     else %>
						        <option value="<%=xVal%>">
						          <%=apstrSelTenpoData(1, xIdx)%></option>
				      <%    end if %>
				   <%   next %>
					</select>
				</td>
			</tr>
			
		<%  else %>
			<%
			if (cint(apintTenpoKbn) = 1  or (cint(apintFcKbn) = 1) or (cint(apintFcKbn) = 2)) then 
			%>
				<tr>
					<td>店舗名</td>
				    <td>：&nbsp;
						<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
						<%	for xIdx = 0 to apintTenpoCnt
								if cint(apintTenpoTani) = 4 Then
									xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8)
								Else
									xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
								end if
								if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
									<option value="<%=xVal%>" selected>
									  <%=apstrSelTenpoData(1, xIdx)%></option>
			             <%     else %>
							        <option value="<%=xVal%>">
							          <%=apstrSelTenpoData(1, xIdx)%></option>
			              <%    end if %>
			           <%   next %>
						</select>
				    </td>
				    <td></td><td></td>
				</tr>
					
			<%  else %>
				<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)%>">
			<%  end if %>		
		
		<%  end if %>	


		<tr>
			<td>経費表示区分</td>
			<td>：&nbsp;&nbsp;<%=xKeihiKbnNm%></td>
			<td>人件費表示区分</td>
			<td>：&nbsp;&nbsp;<%=xJinkenhiKbnNm%></td>
		</tr>
		<tr>
			<td>週計基点区分</td>
			<td>：&nbsp;&nbsp;<%=xShukeiKbnNm%></td>
			<td>金額表示区分</td>
			<td>：&nbsp;&nbsp;<%=xKingakuKbnNm%></td>
		</tr>
		<tr>
			<td>交通費表示</td>
			<td>：&nbsp;&nbsp;<%=xKotsuhibnNm%></td>
			<td>カウント金額</td>
			<td>：&nbsp;&nbsp;<%=xCountKbnNm%></td>
		</tr>
        <tr>
        <%if cint(apintFurikaeHyoji) = 0 or cint(apintFurikaeHyoji) = 1 then %>
             <td>社内間振替金額</td>
             <td>：&nbsp;&nbsp;<%=xFurikaeKbnNm%>
        <% end if %>
                </td>

        </tr>        
        		

		</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="<%=xDispPDFTbl%>">
		<tr>
			<!-- 全データ出力 -->
			<td style="<%=xDispPDFAll%>">
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
				onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			</td>
			<!-- 選択データ出力 -->
			<td style="<%=xDispPDF%>">
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
				onclick="asjOutPDFOnClick();" />
			</td>
			<!-- データ出力 -->
			<td style="<%=xDispPDFTenpo%>">
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="店舗PDF出力"
				onclick="asjOutPDFOnClick();" />
			</td>	      
		</tr>
	</table>
	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<%=apstrReqSelTenpoCd%>">
	
	<input type="hidden" name="hidselMeisaiTenpo">

<%
end sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xIdx
Dim xUriage			'売上
Dim xUriage_r		'売上（累計）
Dim xShiire			'仕入
Dim xShiire_r		'仕入（累計）
Dim xShiire_ritsu	'仕入（原価率）
Dim xJinkenhi		'人件費
Dim xJinkenhi_r		'人件費（累計）
Dim xJinkenhi_ritsu	'人件費（人件費率）
Dim xKeihi			'経費（予算＋日割り）
Dim xKeihi_r		'経費（累計）
Dim xKeihi_ritsu	'経費（経費率）
Dim xRieki			'営業利益
Dim xRieki_r		'営業利益（累計）
Dim xRieki_ritsu	'営業利益（利益率）
Dim xTenko			'天候
Dim xBGColor
Dim xRowIdx
Dim xUriageDisp
Dim xKeihiDisp
Dim xSumLabel		'合計ラベル (月度指定ならば月計)

	If apintDateMode = P_CON_KIKAN_SINGLE_MONTH Then
		xSumLabel = "月計"
	Else
		xSumLabel = "合計"
	End If
	
	select case Cint(apstrMeisaiData(P_CON_COL_BUNSEKI, 0))
	case 0
		xUriageDisp = "売上金額は「総売上(税込)」を表示しています"
	case 1
		xUriageDisp = "売上金額は「総売上(税抜)」を表示しています"	
	case 2
		xUriageDisp = "売上金額は「純売上(税込)」を表示しています"		
	case 3
		xUriageDisp = "売上金額は「純売上(税抜)」を表示しています"
	case 9
		xUriageDisp = ""
	case else
		xUriageDisp = "売上金額は「総売上(税抜)」を表示しています"	
	end select		
		
	if (agintKeihiHyoujiKbn = "1") then
		xKeihiDisp = "経費金額…科目マスタで「予算区分：固定」の科目は日割りした値が出力されます"
	
	end if
	
%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
	
<!-- 明細部 -->
	<br>
	
	<table width="1170px" class="tbl_radius tbl_shadow tbl_center">

	</table>
	
	
	<div id="divMeisaiTable">
		
		<table width="1170px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<!-- 日付 -->
			<col width="40px" />
			<col width="40px" />
			<col width="40px" />
			<!-- 売上 -->
			<col width="80px" />
			<col width="80px" />
			<!-- 仕入 -->
			<col width="80px" />
			<col width="80px" />
			<col width="60px" />
			<!-- 人件費 -->
			<col width="80px" />
			<col width="80px" />
			<col width="70px" />			
			<!-- 経費 -->
			<col width="80px" />
			<col width="80px" />
			<col width="60px" />	
			<!-- 営業利益 -->
			<col width="80px" />
			<col width="80px" />
			<col width="60px" />
		</colgroup>

		<!-- タイトル部 -->
		
		<tr>
			<td colspan="17" class="forMessage cell_right"><%=xUriageDisp%></td>
		</tr>	
		<tr>
			<td colspan="17" class="forMessage cell_right"><%=xKeihiDisp%></td>
		</tr>		
		
		<tr>
			<td colspan="3"></td>
			<td class="cell_header cell_center" colspan="2">売上</td>
			<td class="cell_header cell_center" colspan="3">仕入</td>
			<td class="cell_header cell_center" colspan="3">人件費</td>
			<td class="cell_header cell_center" colspan="3">経費</td>
			<td class="cell_header cell_center" colspan="3">営業利益</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" nowrap>日</td>
			<td class="cell_header cell_center" nowrap>曜</td>
			<td class="cell_header cell_center" nowrap>天</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<td class="cell_header cell_center" nowrap>原価率</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<td class="cell_header cell_center" nowrap>人件費率</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<td class="cell_header cell_center" nowrap>経費率</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>累計</td>
			<td class="cell_header cell_center" nowrap>利益率</td>
		</tr>
		
<% 
		
		
		xRieki = 0
				
		xUriage_r = 0
		xShiire_r = 0
		xJinkenhi_r = 0
		xKeihi_r = 0
		xRieki_r = 0
		
		xRowIdx = 0

		for xIdx = 0 to ubound(apstrMeisaiData, 2)
			
			' 週計区分が0：日明細
			if (apstrMeisaiData(P_CON_COL_SHUKEIKBN, xIdx) <> "0") then
				exit for
			end if
			
			xUriage = 0
			xShiire = 0
			xJinkenhi = 0
			xRieki = 0

			xShiire_ritsu = 0
			xJinkenhi_ritsu = 0
			xKeihi_ritsu = 0
			xRieki_ritsu = 0
			xKeihi = 0
			
			xUriage = ccur(apstrMeisaiData(P_CON_COL_URIAGE, xIdx))
			xShiire = ccur(apstrMeisaiData(P_CON_COL_SHIIRE, xIdx))
			xJinkenhi = ccur(apstrMeisaiData(P_CON_COL_JINKENHI, xIdx))
			xKeihi = ccur(apstrMeisaiData(P_CON_COL_KEIHI, xIdx))

			xUriage_r = xUriage_r + ccur(xUriage)
			xShiire_r = xShiire_r + ccur(xShiire)
			xJinkenhi_r = xJinkenhi_r + ccur(xJinkenhi)
			xKeihi_r = xKeihi_r + ccur(xKeihi)
			xRieki = ccur(xUriage) - ((ccur(xShiire)) + (ccur(xJinkenhi)) + (ccur(xKeihi)))
			
			xRieki_r = xRieki_r + xRieki

			
			if (ccur(xUriage) <> 0) then
				'仕入（原価率）
				xShiire_ritsu = cfRoundFormatNumber((ccur(xShiire) / ccur(xUriage) * 100),1)
				'人件費（人件費率）
				xJinkenhi_ritsu = cfRoundFormatNumber((ccur(xJinkenhi) / ccur(xUriage) * 100),1)
				'経費（経費率）
				xKeihi_ritsu = cfRoundFormatNumber((xKeihi / ccur(xUriage) * 100),1)
				'営業利益（利益率）
				xRieki_ritsu = cfRoundFormatNumber(xRieki / ccur(xUriage) * 100,1)
			else
				xShiire_ritsu = "0.0"
				xJinkenhi_ritsu = "0.0"
				xKeihi_ritsu = "0.0"
				xRieki_ritsu = "0.0"
			end if

			
			xTenko = ""
			'0：""　1："晴"　2："曇"　3："雨"　4："雪"　5："他"
			select case Cint(apstrMeisaiData(P_CON_COL_TENKO, xIdx))
			case 1
				xTenko = "晴"
			case 2
				xTenko = "曇"
			case 3
				xTenko = "雨"
			case 4
				xTenko = "雪"
			case 5
				xTenko = "他"
			end select
			
			xBGColor = "cell_field"	'茶色
		
			if xRowIdx mod 2 = 0 then
				'偶数行は背景色を変更
				xBGColor = "cell_field_odd" '白
			end if
			
			xRowIdx = xRowIdx + 1

 %>		
			<tr>

				<!-- 日付  -->
				<td class="<%=xBGColor%> cell_center <%= apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xIdx)%>"><%=right(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx),2)%></td>
				<!-- 曜日 -->
				<td class="<%=xBGColor%> cell_center <%= apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xIdx)%>"><%= WeekDayName(Weekday(apstrMeisaiData(P_CON_COL_NENGAPPI,xIdx)), True) %></td>
				<!-- 天候 -->
				<td class="<%=xBGColor%> cell_center"><%=xTenko%></td>
				<!-- 売上 -->
				<%Call afSetFormatKingaku(xUriage,xBGColor)%>
				<%Call afSetFormatKingaku(xUriage_r,xBGColor)%>
	
				<!-- 仕入 -->
				<%Call afSetFormatKingaku(xShiire,xBGColor)%>
				<%Call afSetFormatKingaku(xShiire_r,xBGColor)%>							
				<td class="<%=xBGColor%> cell_right"><%=xShiire_ritsu%></td>
				<!-- 人件費 -->
				<%Call afSetFormatKingaku(xJinkenhi,xBGColor)%>
				<%Call afSetFormatKingaku(xJinkenhi_r,xBGColor)%>
				<td class="<%=xBGColor%> cell_right"><%=xJinkenhi_ritsu%></td>
				
				<!-- 経費 -->
				<%Call afSetFormatKingaku(xKeihi,xBGColor)%>
				<%Call afSetFormatKingaku(xKeihi_r,xBGColor)%>
				<td class="<%=xBGColor%> cell_right"><%=xKeihi_ritsu%></td>
				<!-- 営業利益 -->
				<%Call afSetFormatKingaku(xRieki,xBGColor)%>
				<%Call afSetFormatKingaku(xRieki_r,xBGColor)%>
				<td class="<%=xBGColor%> cell_right"><%=xRieki_ritsu%></td>			

			</tr>
			
<%  next %> 
		<!-- 月計 -->
<%  
			xShiire_ritsu = 0
			xJinkenhi_ritsu = 0
			xKeihi_ritsu = 0
			xRieki_ritsu = 0
			
			if (ccur(xUriage_r) <> 0) then
				'仕入（原価率）
				xShiire_ritsu = cfRoundFormatNumber((ccur(xShiire_r) / ccur(xUriage_r) * 100),1)
				'人件費（人件費率）
				xJinkenhi_ritsu = cfRoundFormatNumber((ccur(xJinkenhi_r) / ccur(xUriage_r) * 100),1)
				'経費（経費率）
				xKeihi_ritsu = cfRoundFormatNumber((ccur(xKeihi_r) / ccur(xUriage_r) * 100),1)
				'営業利益（利益率）
				xRieki_ritsu = cfRoundFormatNumber((ccur(xRieki_r) / ccur(xUriage_r) * 100),1)
			else
				xShiire_ritsu = "0.0"
				xJinkenhi_ritsu = "0.0"
				xKeihi_ritsu = "0.0"
				xRieki_ritsu = "0.0"
			end if
			
			xBGColor = "cell_field cell_field_sum2"
%> 
		
			<tr>

				<!-- 月計(合計) -->
				<td colspan="3" class="cell_field cell_field_sum2 cell_center"><%= xSumLabel %></td>
				<!-- 売上 -->
				<%Call afSetFormatKingaku(xUriage_r,xBGColor)%>
				<td class="cell_field cell_field_sum2 cell_right"></td>
				<!-- 仕入 -->
				<%Call afSetFormatKingaku(xShiire_r,xBGColor)%>
				<td class="cell_field cell_field_sum2 cell_right"></td>
				<td class="cell_field cell_field_sum2 cell_right"><%=xShiire_ritsu%></td>
				<!-- 人件費 -->
				<%Call afSetFormatKingaku(xJinkenhi_r,xBGColor)%>
				<td class="cell_field cell_field_sum2 cell_right"></td>
				<td class="cell_field cell_field_sum2 cell_right"><%=xJinkenhi_ritsu%></td>
				<!-- 経費 -->
				<%Call afSetFormatKingaku(xKeihi_r,xBGColor)%>
				<td class="cell_field cell_field_sum2 cell_right"></td>
				<td class="cell_field cell_field_sum2 cell_right"><%=xKeihi_ritsu%></td>
				<!-- 営業利益 -->
				<%Call afSetFormatKingaku(xRieki_r,xBGColor)%>
				<td class="cell_field cell_field_sum2 cell_right"></td>
				<td class="cell_field cell_field_sum2 cell_right"><%=xRieki_ritsu%></td>			

			</tr>

			<tr height="30px">
				<td colspan="17" style="vertical-align:bottom;">週計</td>
			</tr>
<% 
		
		xRieki = 0
				
		xUriage_r = 0
		xShiire_r = 0
		xJinkenhi_r = 0
		xKeihi_r = 0
		xRieki_r = 0
		
		xRowIdx = 0

		for xIdx = 0 to ubound(apstrMeisaiData, 2)
			
			' 週計区分が0：日明細
			if (apstrMeisaiData(P_CON_COL_SHUKEIKBN, xIdx) = "1") then

				xUriage = 0
				xShiire = 0
				xJinkenhi = 0
				xRieki = 0


				xShiire_ritsu = 0
				xJinkenhi_ritsu = 0
				xKeihi_ritsu = 0
				xRieki_ritsu = 0
				xKeihi = 0
		
				xUriage = ccur(apstrMeisaiData(P_CON_COL_URIAGE, xIdx))
				xShiire = ccur(apstrMeisaiData(P_CON_COL_SHIIRE, xIdx))
				xJinkenhi = ccur(apstrMeisaiData(P_CON_COL_JINKENHI, xIdx))
				xKeihi = ccur(apstrMeisaiData(P_CON_COL_KEIHI, xIdx))
		
				xUriage_r = xUriage_r + ccur(xUriage)
				xShiire_r = xShiire_r + ccur(xShiire)
				xJinkenhi_r = xJinkenhi_r + ccur(xJinkenhi)
				xKeihi_r = xKeihi_r + xKeihi
				xRieki = ccur(xUriage) - ((ccur(xShiire)) + (ccur(xJinkenhi)) + (ccur(xKeihi)))
				xRieki_r = xRieki_r + xRieki

				if (ccur(xUriage) <> 0) then
					'仕入（原価率）
					xShiire_ritsu = cfRoundFormatNumber((ccur(xShiire) / ccur(xUriage) * 100),1)
					'人件費（人件費率）
					xJinkenhi_ritsu = cfRoundFormatNumber((ccur(xJinkenhi) / ccur(xUriage) * 100),1)
					'経費（経費率）
					xKeihi_ritsu = cfRoundFormatNumber((xKeihi / ccur(xUriage) * 100),1)
					'営業利益（利益率）
					xRieki_ritsu = cfRoundFormatNumber(xRieki / ccur(xUriage) * 100,1)

				else
					xShiire_ritsu = "0.0"
					xJinkenhi_ritsu = "0.0"
					xKeihi_ritsu = "0.0"
					xRieki_ritsu = "0.0"
				end if

				xBGColor = "cell_field"	'茶色
		
				if xRowIdx mod 2 = 0 then
					'偶数行は背景色を変更
					xBGColor = "cell_field_odd" '白
				end if
			
				xRowIdx = xRowIdx + 1
 %>

				<tr>

					<!-- 日付 -->
					<td colspan="3" class="<%=xBGColor%> cell_center"><%=mid(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx),6,2)%>月<%=right(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx),2)%>日～</td>
					<!-- 売上 -->
					<%Call afSetFormatKingaku(xUriage,xBGColor)%>
					<%Call afSetFormatKingaku(xUriage_r,xBGColor)%>
					<!-- 仕入 -->
					<%Call afSetFormatKingaku(xShiire,xBGColor)%>
					<%Call afSetFormatKingaku(xShiire_r,xBGColor)%>
					<td class="<%=xBGColor%> cell_right"><%=xShiire_ritsu%></td>
					<!-- 人件費 -->
					<%Call afSetFormatKingaku(xJinkenhi,xBGColor)%>
					<%Call afSetFormatKingaku(xJinkenhi_r,xBGColor)%>
					<td class="<%=xBGColor%> cell_right"><%=xJinkenhi_ritsu%></td>
					<!-- 経費 -->
					<%Call afSetFormatKingaku(xKeihi,xBGColor)%>
					<%Call afSetFormatKingaku(xKeihi_r,xBGColor)%>
					<td class="<%=xBGColor%> cell_right"><%=xKeihi_ritsu%></td>
					<!-- 営業利益 -->
					<%Call afSetFormatKingaku(xRieki,xBGColor)%>
					<%Call afSetFormatKingaku(xRieki_r,xBGColor)%>
					<td class="<%=xBGColor%> cell_right"><%=xRieki_ritsu%></td>			

				</tr>

			<%end if%>
			
<%  next %> 
		

		</table>
				
		
	</div>
</form>

<%
end sub
%>
<%
Sub afSetFormatKingaku(pKingaku, pBGColor)
'************************************************************************
'*  関数名　　: Function afSetFormatKingaku() 
'*  機能概要　: 帳票ﾏｲﾅｽ表示設定
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
%>
	
	<%if (pKingaku < 0) then %>
		<%if (apstrMinusDispKbn = "0") then %>
			<td class="<%=pBGColor%> cell_right"><%=FormatNumber(pKingaku,0,0,0,-1)%></td>
		<%else%>
			<td class="<%=pBGColor%> cell_right" style="color: red;">▲<%=FormatNumber(mid(pKingaku,2),0,0,0,-1)%></td>
		<%end if%>
			
	<%elseif (pKingaku = 0) then %>
		<td class="<%=pBGColor%> cell_right"><%=pKingaku%></td>
	<%else%>
		<td class="<%=pBGColor%> cell_right"><%=FormatNumber(pKingaku,0,0,0,-1)%></td>
	<%end if%>	
	
	
	

<%
End Sub
%>
<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002
	case 3
		'「勤怠基本マスタが登録されていません」
		xMsg = Replace(MSG_INF005,"{0}","勤怠基本")
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
  </form>

<%	

end sub
%>
