<!-- crw.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->		
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_ReferLimitDate.asp"-->
<!--#INCLUDE FILE="default_vbsfunction.asp"-->

<% Response.Buffer = TRUE

'************************************************************************
'*  ファイル名　　: crw.asp
'*  機能概要　　　: 予算実績表(店舗別)の検索結果・帳票・グラフ表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成 by 池松
'*  　　　　　　　: Rev 12.1.23 出力レイアウト追加 by 神田
'*			　　  : Rev 12.11.16 iOS6,Android4対応 by 高木
'*  　　　　　　　: Rev 13.1.15 直営FC別売上表示機能追加 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.1.5  計出力内容の追加  by 内田
'*                : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSysDate				'ｼｽﾃﾑ日付（作成日時）
Dim apstrSakuseiDate			'ｼｽﾃﾑ日付（操作ログ用）
Dim apstrSvrUserId              'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrSessionID              'セッションID
Dim apstrPGID                   'ﾌﾟﾛｸﾞﾗﾑID
Dim apintFcKbn                  'FC区分
Dim apintTenpoKbn               '店舗本部区分
Dim aplngKigyoCd				'所属企業コード
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分
Dim apintEditFlg				'表示方法

'--- ﾃﾞｰﾀ用配列 ---
Dim apstrKigyoData()			'処理対象の企業ﾃﾞｰﾀ
Dim apstrTblData()              '明細表示用ﾃﾞｰﾀ
Dim apstrMeisaiSelKigyoData()   '明細ｾﾚｸﾄﾎﾞｯｸｽ用企業ﾃﾞｰﾀ

'--- 検索条件 ---
Dim apintSort					'ｿｰﾄ順
Dim apintUriage                 '1:純売(税込) / 2:純売(税抜) / 3:総売(税込) / 4:総売(税抜)
Dim apintDayPerPage             'グラフ表示
Dim apintKikan                  '検索条件(単日/範囲)
Dim apintJyoken					'検索条件(年月日)
Dim apintZennen                 '前年実績 (1;同日 2;同曜日)
Dim apstrKitenbi				'基点日	
Dim apstrSelKigyo               '選択企業CD
Dim apstrSelTenpo               '選択店舗Index
Dim apintOutputPattern			'出力種類(1:パターン1 , 2:パターン2)
Dim apintKingakuKbn				'金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)
Dim apstrTaisyoKigyoCd          '処理対象企業CD(M_企業から取得された処理対象企業CD)
Dim apintWkCreate               'Wk作成ﾌﾗｸﾞ
Dim apDataExist                 'INSERTﾃﾞｰﾀ存在ﾌﾗｸﾞ
Dim apintAddJyoken				'検索条件に企業CDを含めるか否か
Dim apintKintaiKbn				'勤怠予定出力区分(0:シフト,1:勤怠予定)
Dim apintKeihi					'仕入実績に経費を含むかどうかのﾌﾗｸﾞ(0:含まない,1:含む)
Dim apintSumKigyo               '計出力内容：企業計[0:非表示 1:表示]
Dim apintTotal                  '計出力内容：総合計[0:非表示 1:表示]

'--- 明細表示用 ---
Dim apMeisaiKigyoCd				'明細検索条件(企業CD)
Dim apstrHeader					'対象日ﾍｯﾀﾞ
Dim apstrHeaderZ				'前年対象日ﾍｯﾀﾞ(ｸﾞﾗﾌ表示用)
Dim apstrHeaderZForMeisai       '前年対象日ﾍｯﾀﾞ(明細画面用)
Dim apstrHeaderData()			'ﾍｯﾀﾞ文言用配列

'--- 対象期間ヘッダ出力用 ---
Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apintSyuS					'週初日
Dim apintSyuY					'週初曜日
Dim apstrLinkNendo				'リンク時引数の年度
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrDateZF					'前年対象日FROM
Dim apstrDateZT					'前年対象日TO
Dim apstrYMD_From				'対象日(yyyy/mm/dd編集)FROM
Dim apstrYMD_To					'対象日(yyyy/mm/dd編集)To
Dim apstrYMD_ZenFrom			'前年対象日(yyyy/mm/dd編集)FROM
Dim apstrYMD_ZenTo				'前年対象日(yyyy/mm/dd編集)To

Dim apstrHibetuLinkURLFlg		'予算実績表日別ﾘﾝｸ表示制御ﾌﾗｸﾞ
Dim apstrTukibetuLinkURLFlg		'予算実績表月別ﾘﾝｸ表示制御ﾌﾗｸﾞ

Dim apstrDateTT					'対象期間範囲ﾁｪｯｸ用(FROM)
Dim apstrDateFF					'対象期間範囲ﾁｪｯｸ用(TO)
Dim apintErrFlg					'対象期間ﾁｪｯｸﾌﾗｸﾞ

Dim apstrReferWorkCreateDateTime            '参照日付用ワークテーブル作成日時（yyyy/MM/dd hh:mm:ss）

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_HYOJI_KENSAKU = 1		'検索結果表示：明細(画面上)
Const P_CON_HYOJI_PREVIEW = 2		'検索結果表示：プレビュー
Const P_CON_HYOJI_GRAPH   = 3		'検索結果表示：グラフ

'明細表示項目取得DBカラム
Const P_CON_COL_TENPO_CD    = 0		'店舗CD
Const P_CON_COL_TENPO_NM    = 1		'店舗名称
Const P_CON_COL_SYUKEI_FLG  = 2		'集計ﾌﾗｸﾞ
Const P_CON_COL_SORT_CD     = 3		'SortCd
Const P_CON_COL_SORT_NM     = 4		'SortNm
Const P_CON_COL_KYAKU_YO    = 5		'予算客数
Const P_CON_COL_KINGAKU_YO  = 6		'予算金額
Const P_CON_COL_KYAKUTAN_YO = 7		'予算客単価 
Const P_CON_COL_KYAKU_JI    = 8		'実績客数
Const P_CON_COL_KINGAKU_JI  = 9		'実績金額
Const P_CON_COL_KYAKUTAN_JI = 10    '実績客単価
Const P_CON_COL_KYAKU_ZN    = 11	'前年客数
Const P_CON_COL_KINGAKU_ZN  = 12	'前年金額
Const P_CON_COL_KYAKUTAN_ZN = 13    '前年客単価
Const P_CON_COL_KIGYO_CD    = 14    '企業CD
Const P_COM_COL_HEITEN_FLG  = 15    '閉店店舗判定ﾌﾗｸﾞ
Const P_CON_COL_KIGYOTENPOCD= 16    '企業CD8桁+店舗CD5桁
Const P_CON_COL_KIGYO_NM_RYAKU = 17 '企業略称
	'↓ここからパターン2(店舗別日次予実表)のみ使用する定数
Const P_CON_COL_URIAGE_HI_YO      = 18	'売上予算比
Const P_CON_COL_URIAGE_HI_ZN      = 19	'売上前年比
Const P_CON_COL_WORKTIME_SHAIN_YO = 20	'予算社員労働時間
Const P_CON_COL_WORKTIME_PA_YO    = 21	'予算PA労働時間
Const P_CON_COL_WORKTIME_ALL_YO   = 22	'予算労働時間日計
Const P_CON_COL_WORKTIME_SHAIN_ZI = 23	'実績社員労働時間
Const P_CON_COL_WORKTIME_PA_ZI    = 24	'実績PA労働時間
Const P_CON_COL_WORKTIME_ALL_ZI   = 25	'実績労働時間日計
Const P_CON_COL_WORKTIME_SAI      = 26	'時間差異
Const P_CON_COL_URIAGE_DAKA_YO    = 27	'予算人時売上高日計
Const P_CON_COL_URIAGE_DAKA_ZI    = 28	'実績人時売上高日計
Const P_CON_COL_URIAGE_DAKA_SAI   = 29	'人時差異
Const P_CON_COL_SHIIRE_KIN        = 30	'仕入金額
Const P_CON_COL_SHIIRE_RITU       = 31	'仕入率

'SortCD、地区業態CDの定義
Const P_CON_0_CHOKUEI = "0"                     '直営店
Const P_CON_999999998_NONE      = "999999998"   '企業設定なし(ﾊﾟﾀｰﾝ1)

Const P_CON_999999996_KIGYO_SUM = "999999996"   '企業計
Const P_CON_999999997_NONE      = "999999997"   '企業設定なし(ﾊﾟﾀｰﾝ2)
Const P_CON_999999998_FC_SUM    = "999999998"   'FC店計
Const P_CON_999999999_TOTAL     = "999999999"   '総合計

'店舗CDの定義
Const P_CON_99999_SUM = "99999"   '合計レコード


'リンク先の定義
Const P_CON_PAGE_TITLE_TAR180 = "予算実績表(日別)"
Const P_CON_PAGE_TITLE_TAR210 = "予算実績表(月別)"

'TODO：【障害②】プログラム識別キーを定義
'プログラム識別キーの定義
Const P_CON_PG_KEY = "TAR230"
    
Dim apstrLinkTar18x
Dim apstrLinkTar21x

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'*            : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
Dim xIdx

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'■変数値取得■
	apstrSessionID = Session.SessionID				'SESSIONID		
	apstrSakuseiDate = cfSetDatetime()				'システム日付(監視履歴ﾃｰﾌﾞﾙ作成用)

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	aplngKigyoCd		= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))	   '店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))	   '企業区分
	apstrPGID           = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	apintFcKbn			= CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSvrUserId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apintTenpoKbn       = 1									   '店舗区分【1:本部/0:店舗】
	If apstrKigyoKbn = "4" Then
		'Wk_ComType = "4" 時は店舗
		apintTenpoKbn   = 0
	End If
	
	'リンク遷移先の設定
	apstrLinkTar18x = "../tar18" & apintFcKbn & "/default.asp"
	apstrLinkTar21x = "../tar21" & apintFcKbn & "/default.asp"

	'----------------------------------------------
	'　引継ぎ項目値の取得
	'----------------------------------------------
	
	apintEditFlg		= CInt(Trim(CStr(Request("editFlg"))))		 '表示方法	
	apintSort			= CInt(Trim(CStr(Request("rdoSort"))))	     'ｿｰﾄ順
	apintDayPerPage     = CInt(Trim(CStr(Request("selDayPerPage")))) '1頁表示日数(グラフのみ利用)
	apintJyoken         = CInt(Trim(CStr(Request("rdoJyoken"))))	 '検索条件【1:年/2:月/3:日】
	apintKikan          = CInt(Trim(CStr(Request("rdoKikan"))))		 '検索条件【1:単日 / 2:範囲】
	apintZennen         = CInt(Trim(CStr(Request("rdoZennen"))))	 '検索条件【1:同日/ 2:同曜日】
	apintUriage         = CInt(Trim(CStr(Request("rdoUriage"))))     '表示条件
	apintOutputPattern  = CInt(Trim(CStr(Request("rdoOutputPattern"))))	'出力種類(1:パターン1 , 2:パターン2)
	apintKingakuKbn     = CInt(Trim(CStr(Request("hidKingakuKbn"))))	'金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)
	apstrSelKigyo	    = Request("selKigyoList")					 '引継選択企業CD
	If apintFcKbn = 3 Then
		'SVRの場合、企業CDは0で抽出する
		apstrSelKigyo = "0"
	End If
	apstrSelTenpo       = Request("selTenpoList")                    '引継選択店舗CD
	apintWkCreate		= Request("wkCreateFlg")					 'Wk作成ﾌﾗｸﾞ【1:Wk作成する/0：Wk作成しない】
	apMeisaiKigyoCd		= Request("searchKigyoCd")					 '明細検索条件(企業CD)
	apintAddJyoken      = Request("addJyokenKigyo")					 '1:検索条件に企業CDを含める / 0:含めない
	apintSumKigyo       = Request("chkSumKigyo")					 '計出力内容：企業計[0:非表示 1:表示]
	apintTotal          = Request("chkTotal")					     '計出力内容：総合計[0:非表示 1:表示]
	apstrReferWorkCreateDateTime    = Request("hidReferWorkCreateDate")					 'システム日付（yyyy/MM/dd hh:mm:ss）
	
	'基点日
	If apstrSelTenpo = "0" or apintTenpoKbn = 0 Then
		'店舗未選択時は、基点日を条件に追加しない
		apstrKitenbi = ""
	Else
		'店舗未選択時は、基点日を条件に追加
		apstrKitenbi = Request("kitenbi")
	End If
			
	apstrSysDate        = request("wkCreateDate")					 '初回起動時はsysdateを設定
	 'ｼｽﾃﾑ日付	
	If apstrSysDate = "" Then
		apstrSysDate = cfSetDatetime()
	End If
	
	'ﾃﾞｰﾀ存在ﾌﾗｸﾞ初期化
	If Cint(apintWkCreate) = 1 Then
		apDataExist = False
	Else
		'wk未作成時は、Requestパラメータより判定
		If request("wkDataExist") = "1" Then
			apDataExist = True
		Else
			apDataExist = False
		End If
	End If
	
	'対象期間ﾁｪｯｸﾌﾗｸﾞ初期化
	apintErrFlg = 0
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSakuseiDate)
	End If	
    
	'----------------------------------------------
	'　参照期間外チェック処理実行
	'----------------------------------------------
    If Trim(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ログインの場合
        If apstrPGID = "TAR230" Then
            '企業ユーザー用の共通関数で参照期間を取得
            'TODO：【障害②】定数のプログラム識別キーを引数に設定
            If Not afGetLimitDateForKigyoUser(P_CON_PG_KEY) Then
                '参照日取得
                Select Case  apintErrorCd
                Case SQL_NG
                    Call asErrorHTML(SQL_NG)
                Case G_CON_RESULT_CODE_NG
                    Call asErrorHTML(G_CON_RESULT_CODE_NG)
                End Select
                Exit Sub
            End If    
        Else
            'FCジー/ザー・SVR用の共通関数で参照期間を取得
            'TODO：【障害②】引数を定数のプログラム識別キーに変更
            If Not afGetLimitDate(P_CON_PG_KEY, apstrSelKigyo, apstrReferWorkCreateDateTime) Then
                '参照日取得
                Select Case  apintErrorCd
                Case SQL_NG
                    Call asErrorHTML(SQL_NG)
                Case G_CON_RESULT_CODE_NG
                    Call asErrorHTML(G_CON_RESULT_CODE_NG)
                End Select
                Exit Sub
            End If
        End If
    
        '参照期間外チェック
        If apstrLimitDate<>"" Then
            '参照日付が空の場合は処理しない
            Select Case apintJyoken
            Case 1    '年度
                If aplngLimitNendo > Request("selFromYear") Then
                   '参照期間外の判定
                    Call asErrorHTML(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI)
                    Exit Sub
                End If
            Case 2    '月度
                If apstrLimitGatsudo > Request("selFromYear") & "/" & right("00" & Request("selFromMonth"),2) Then
                   '参照期間外の判定
                    Call asErrorHTML(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI)
                    Exit Sub
                End If
            Case 3    '日度
                If DateDiff("d", apstrLimitDate, Request("selFromYear") & "/" & right("00" & Request("selFromMonth"),2) & "/" & right("00" & Request("selFromDay"),2)) < 0 Then
                    '参照期間外の判定
                    Call asErrorHTML(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI)
                    Exit Sub
                End If
            End Select
        End If
    End If

	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	
	'処理対象の企業を取得する
	If afSetOutputKigyoTenpo = False Then
		Exit Sub
	End If
	
	Redim Preserve apstrHeaderData(2, Ubound(apstrKigyoData, 2))
	
	'取得した企業分ﾙｰﾌﾟで処理を行う
	For xIdx = 0 To Ubound(apstrKigyoData, 2)
		'企業情報設定(決算月・決算日・週初日・週初曜日・月度ﾌﾗｸﾞ・年度ﾌﾗｸﾞ)
		apstrKessanM   = apstrKigyoData(0,xIdx)
		apstrKessanD   = apstrKigyoData(1,xIdx)
		apintSyuS	   = apstrKigyoData(2,xIdx)
		apintSyuY	   = apstrKigyoData(3,xIdx)
		apintNendoFlg  = apstrKigyoData(4,xIdx)
		apintGetudoFlg = apstrKigyoData(5,xIdx)
		apstrTaisyoKigyoCd = apstrKigyoData(6,xIdx)
		apintKintaiKbn = apstrKigyoData(7,xIdx)
		apintKeihi     = 0	'仕入実績に経費を含むかどうかのﾌﾗｸﾞ(0:含まない,1:含む)

		'日付ﾃﾞｰﾀｹﾞｯﾄ
		If  (afGetHiduke=False) Then
			Exit Sub
		End If
		
		'(SVRの場合のみ) 対象期間が異なる場合、処理終了
		If apintErrFlg <> 0 Then
			Call asErrorHTML(3)
			Exit Sub
		End If
			
		'ﾍｯﾀﾞ用文言保存
		apstrHeaderData(0,xIdx) = apstrTaisyoKigyoCd
		apstrHeaderData(1,xIdx) = apstrHeader
		apstrHeaderData(2,xIdx) = apstrHeaderZForMeisai
			
		'初回検索、グラフ、プレビュー時はﾜｰｸを作成する
		If Cint(apintWkCreate) = 1 Then
			If apintOutputPattern = 1 Or apintEditFlg = P_CON_HYOJI_GRAPH Then
				'パターン1を選択 or グラフ出力時
				If (afInsertWkData() = False) Then
					Exit Sub
				End If
			Else
				'パターン2を選択時
				If (afInsertNichiji() = False) Then
					Exit Sub
				End If
			End If
		End If
	Next
		
	'WkﾃﾞｰﾀのINSERTが1件もない場合、エラー
	If apDataExist = False Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Sub
	End If

	'初回検索、グラフ、プレビュー時でﾜｰｸを作成した場合かつパターン2を選択時
	If Cint(apintWkCreate) = 1 and apintOutputPattern = 2 and apintTotal = 1 and apintFcKbn = 3 Then
		'総合計レコードの作成
		If (afInsertNichijiTotal() = False) Then
			Exit Sub
		End If
    End If

	'「グラフ」押下時
	If apintEditFlg = P_CON_HYOJI_GRAPH then
		'グラフ用のﾜｰｸを作成する(ｸﾞﾗﾌ選択時は必ずWkを作成する)
		If (afInsertWkData_Graph=False) Then
			Exit Sub
		End If
	End If

	'----------------------------------------------
	'使用ユーザ判断チェック（2011/09/03 add by doi）
	'----------------------------------------------
	If Not cfCheckUseFunction_t("TAR18", False) Then
		apstrHibetuLinkURLFlg = "1"
	End if
	If Not cfCheckUseFunction_t("TAR21", False) Then
		apstrTukibetuLinkURLFlg = "1"
	End if
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	'検索結果表示
	Select Case apintEditFlg
	Case P_CON_HYOJI_KENSAKU	
		'「検索」押下時
		If apintOutputPattern = 1 Then
			'パターン1
			Call asEditHTML_Pattern1()
		Else
			'パターン2
			Call asEditHTML_Pattern2()
		End If
		
	Case P_CON_HYOJI_PREVIEW	
		'「プレビュー」押下時
		If apintOutputPattern = 1 Then
			'パターン1
			If (afReportHTML_Pattern1() = False) Then
				Call asErrorHTML(SQL_NG)
				Exit Sub
			End If
		Else
			'パターン2
			If (afReportHTML_Pattern2() = False) Then
				Call asErrorHTML(SQL_NG)
				Exit Sub
			End If
		End If

	Case P_CON_HYOJI_GRAPH	
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Exit Sub
		End If
	End Select

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False,apstrSakuseiDate)
	End If
End Sub
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  機能概要　: 出力対象企業の設定
'*  引数　　　: 無し
'*  戻り値　　: 成功時: true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
	Dim xSql
	Dim xKigyoCd
	Dim xCnt
		
	afSetOutputKigyoTenpo = False
	
	'抽出企業CD設定
	If CInt(apintWkCreate) = 1 Then
		'wk作成時は、引数で渡される選択企業CD
		xKigyoCd = apstrSelKigyo
	Else
		xKigyoCd = apMeisaiKigyoCd
	End If
	
	'決算月・決算日・週初日・週初曜日・月度ﾌﾗｸﾞ・年度ﾌﾗｸﾞを抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.週初日"
	xSql = xSql & "     , M_企業.週初曜日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.企業CD "
	xSql = xSql & "     , IsNull(M_企業修正.勤怠予定出力区分,0) AS 勤怠予定出力区分 "
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  INNER JOIN M_店舗 "
	xSql = xSql & "     ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞り込みSQL
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業修正 "
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & " GROUP BY M_企業.決算月, M_企業.決算日, M_企業.週初日, M_企業.週初曜日 "
	xSql = xSql & "        , M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ, M_企業.企業CD "
	xSql = xSql & "        , IsNull(M_企業修正.勤怠予定出力区分,0) "
	xSql = xSql & " ORDER BY M_企業.企業CD"
	Select Case cfMkArraySearchData(xSql,xCnt,apstrKigyoData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	afSetOutputKigyoTenpo = True
	
End Function
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 対象日付・前年日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
	Dim xTemp
	Dim xSyuSDate
	Dim xKessanDate
	Dim xSyuCdF
	Dim xYoubicdF
	Dim xYoubiNM
	Dim xYoubiNMZ
	Dim xinterval
	Dim xZenNendo		'前年度[yyyy]
	Dim xZenStartDate	'前年度の開始日[yyyy/mm/dd]
	Dim xZenEndDate		'前年度の終了日[yyyy/mm/dd]
	
	'引継項目	
	Dim xYearF		'引継項目(FROM)年
	Dim xMonthF		'引継項目(FROM)月
	Dim xDateF		'引継項目(FROM)日
	Dim xYearT		'引継項目(TO)年
	Dim xMonthT		'引継項目(TO)月
	Dim xDateT		'引継項目(TO)日
	Dim xDateFF		'対象期間(FROM) 開始日
	Dim xDateTF		'対象期間(FROM) 終了日
	Dim xDateFT		'対象期間(TO) 開始日
	Dim xDateTT		'対象期間(TO) 終了日
	
	afGetHiduke = False
	
	'引継ぎ項目より値をセット(対象期間)
	xYearF  = Request("selFromYear")
	xMonthF = right("00" & Request("selFromMonth"),2)
	xDateF  = right("00" & Request("selFromDay"),2)
	xYearT  = Request("selToYear")
	xMonthT = right("00" & Request("selToMonth"),2)
	xDateT  = right("00" & Request("selToDay"),2)
	
	Select Case apintJyoken
	Case 1  '年度対象期間取得
		'①明細対象期間FROM
		apstrDateF = xYearF  '対象期間FROM
		Call csChangeNendo(apstrDateF,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFF,xDateTF)
		
		'②明細対象期間TO -> "範囲"の場合のみ
		If CInt(apintKikan) = 2 then
			apstrDateT = xYearT  '対象期間TO
			Call csChangeNendo(apstrDateT,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xDateFT,xDateTT)
		Else
			'対象期間(単日)
			apstrDateT = apstrDateF
			xDateFT = xDateFF
			xDateTT = xDateTF
		End If
		
		'前年度対象期間セット
		apstrDateZF = CInt(CLng(apstrDateF) - 1)
		apstrDateZT = CInt(CLng(apstrDateT) - 1)

		'yyyy/mm/dd年月日の作成
		apstrYMD_From = CStr(Left(xDateFF,4)) & "/" & CStr(Mid(xDateFF,6,2)) & "/" & CStr(Right(xDateFF,2))
		apstrYMD_To   = CStr(Left(xDateTT,4)) & "/" & CStr(Mid(xDateTT,6,2)) & "/" & CStr(Right(xDateTT,2))
		Call csChangeNendo(apstrDateZF, apstrKessanM, apstrKessanD, apintNendoFlg, apintGetudoFlg, xDateFF, xDateTF)
		Call csChangeNendo(apstrDateZT, apstrKessanM, apstrKessanD, apintNendoFlg, apintGetudoFlg, xDateFT, xDateTT)
		apstrYMD_ZenFrom = CStr(Left(xDateFF,4)) & "/" & CStr(Mid(xDateFF,6,2)) & "/" & CStr(Right(xDateFF,2))
		apstrYMD_ZenTo   = CStr(Left(xDateTT,4)) & "/" & CStr(Mid(xDateTT,6,2)) & "/" & CStr(Right(xDateTT,2))

		'ﾍｯﾀﾞ作成
		If apstrDateF = apstrDateT Then
			apstrHeader = CStr(xYearF) & "年度"
			apstrHeaderZForMeisai = CStr(CLng(xYearF)-1) & "年度"
		Else
			apstrHeader = CStr(xYearF) & "年度" & "  ～  " & CStr(xYearT) & "年度"
			apstrHeaderZForMeisai = CStr(CLng(xYearF)-1) & "年度" & "  ～  " & _
								    CStr(CLng(xYearT)-1) & "年度"
		End If
		
		apstrHeader = apstrHeader & "　"
		apstrHeader = apstrHeader & CStr(Left(apstrYMD_From,4))  & "年"
		apstrHeader = apstrHeader & CStr(Mid(apstrYMD_From,6,2)) & "月"
		apstrHeader = apstrHeader & CStr(Right(apstrYMD_From,2)) & "日"
		apstrHeader = apstrHeader & "  ～  "
		apstrHeader = apstrHeader & CStr(Left(apstrYMD_To,4))  & "年"
		apstrHeader = apstrHeader & CStr(Mid(apstrYMD_To,6,2)) & "月"
		apstrHeader = apstrHeader & CStr(Right(apstrYMD_To,2)) & "日"

		apstrHeaderZForMeisai = apstrHeaderZForMeisai & "　"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Left(apstrYMD_ZenFrom,4))  & "年"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Mid(apstrYMD_ZenFrom,6,2)) & "月"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Right(apstrYMD_ZenFrom,2)) & "日"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & "  ～  "
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Left(apstrYMD_ZenTo,4))  & "年"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Mid(apstrYMD_ZenTo,6,2)) & "月"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Right(apstrYMD_ZenTo,2)) & "日"
		
	Case 2  '月度対象期間取得
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF
		Call csGetGetudoDate(apstrDateF,apstrKessanD,apintGetudoFlg,xDateFF,xDateTF)
		
		'②明細対象期間TO -> "範囲"の場合のみ
		If CInt(apintKikan) = 2 Then
			apstrDateT = xYearT & "/" & xMonthT
			Call csGetGetudoDate(apstrDateT,apstrKessanD,apintGetudoFlg,xDateFT,xDateTT)
		Else
			'対象期間(単日)
			apstrDateT = apstrDateF
			xDateFT = xDateFF
			xDateTT = xDateTF
		End If
		
		'前年度対象期間セット
		apstrDateZF = format(dateadd("yyyy",-1,apstrDateF),"yyyy/mm")
		apstrDateZT = format(dateadd("yyyy",-1,apstrDateT),"yyyy/mm")

		'yyyy/mm/dd年月日の作成
		apstrYMD_From = CStr(Left(xDateFF,4)) & "/" & CStr(Mid(xDateFF,6,2)) & "/" & CStr(Right(xDateFF,2))
		apstrYMD_To   = CStr(Left(xDateTT,4)) & "/" & CStr(Mid(xDateTT,6,2)) & "/" & CStr(Right(xDateTT,2))		
		Call csGetGetudoDate(apstrDateZF, apstrKessanD, apintGetudoFlg, xDateFF, xDateTF)
		Call csGetGetudoDate(apstrDateZT, apstrKessanD, apintGetudoFlg, xDateFT, xDateTT)
		apstrYMD_ZenFrom = CStr(Left(xDateFF,4)) & "/" & CStr(Mid(xDateFF,6,2)) & "/" & CStr(Right(xDateFF,2))
		apstrYMD_ZenTo   = CStr(Left(xDateTT,4)) & "/" & CStr(Mid(xDateTT,6,2)) & "/" & CStr(Right(xDateTT,2))

		'ﾍｯﾀﾞ作成
		If apstrDateF = apstrDateT then
			apstrHeader = CStr(xYearF) & "年" & CStr(xMonthF) & "月度"
			apstrHeaderZForMeisai = CStr(CLng(xYearF)-1) & "年" & cstr(xMonthF) & "月度"
		Else
			apstrHeader = CStr(xYearF) & "年" & CStr(xMonthF) & "月度"
			apstrHeader = apstrHeader & "  ～  "
			apstrHeader = apstrHeader & CStr(xYearT) & "年" & CStr(xMonthT) & "月度"

			apstrHeaderZForMeisai = CStr(CLng(xYearF)-1) & "年" & CStr(xMonthF) & "月度"
			apstrHeaderZForMeisai = apstrHeaderZForMeisai & "  ～  "
			apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(CLng(xYearT)-1) & "年" & CStr(xMonthT) & "月度"
		End If

		apstrHeader = apstrHeader & "　"
		apstrHeader = apstrHeader & CStr(Left(apstrYMD_From,4))  & "年"
		apstrHeader = apstrHeader & CStr(Mid(apstrYMD_From,6,2)) & "月"
		apstrHeader = apstrHeader & CStr(Right(apstrYMD_From,2)) & "日"
		apstrHeader = apstrHeader & " ～ "
		apstrHeader = apstrHeader & CStr(Left(apstrYMD_To,4))  & "年"
		apstrHeader = apstrHeader & CStr(Mid(apstrYMD_To,6,2)) & "月"
		apstrHeader = apstrHeader & CStr(Right(apstrYMD_To,2)) & "日"
		
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & "　"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Left(apstrYMD_ZenFrom,4))  & "年"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Mid(apstrYMD_ZenFrom,6,2)) & "月"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Right(apstrYMD_ZenFrom,2)) & "日"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & "  ～  "
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Left(apstrYMD_ZenTo,4))  & "年"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Mid(apstrYMD_ZenTo,6,2)) & "月"
		apstrHeaderZForMeisai = apstrHeaderZForMeisai & CStr(Right(apstrYMD_ZenTo,2)) & "日"

		'ﾘﾝｸ用に年度を設定
		apstrLinkNendo = apstrDateF
		
	Case 3  '日度対象期間取得
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF & "/" & xDateF
		'②明細対象期間TO -> "範囲"の場合のみ
		If CInt(apintKikan) = 2 Then
			apstrDateT = xYearT & "/" & xMonthT & "/" & xDateT
		Else
			'対象期間(単日)
			apstrDateT = apstrDateF
		End If
		
		'同曜日
		If apintZennen = 2 Then
			'決算月日取得 mm/dd
			xKessanDate = CStr(Right("00" & apstrKessanM, 2)) & "/" & CStr(Right("00" & apstrKessanD, 2))
			'対象日Fromの当年週CDを取得　(※注)cfGetWeekCd()の戻り値 = 対象日の年度 + 週CD となっている
			xSyuCdF   = cfGetWeekCd(apstrDateF, apintSyuY, apintSyuS, xKessanDate, apintNendoFlg, apintGetudoFlg)
			'対象日Fromの曜日区分取得
			xYoubicdF = weekday(apstrDateF)

			'前年度を取得
			xZenNendo = CStr(CLng(Left(xSyuCdF, 4)-1))
			'前年度開始日を取得
			Call csChangeNendo(xZenNendo, apstrKessanM, apstrKessanD, apintNendoFlg, apintGetudoFlg, xZenStartDate, xZenEndDate)
			'週初曜日・前年度開始日・対象日From週CD から前年同曜日Fromを取得
			xSyuSDate = afGetChangeSyucd(apintSyuY, xZenStartDate, Right(xSyuCdF,2))	
			'当年指定曜日と週初曜日の間隔を取得
			xinterval = CInt(xYoubicdF) - CInt(apintSyuY)
			If xinterval <> 0 Then
				If xinterval > 0 Then
					xinterval = xinterval
				Else
					xinterval = CInt(xinterval) + 7
				End If
			End If
			'前年対象日付FROM
			apstrDateZF = Format(Dateadd("d", xinterval, CDate(xSyuSDate)), "yyyy/mm/dd")
			'対象From～Toの間隔取得
			xinterval = DateDiff("d",apstrDateF,apstrDateT)
			'前年Fromに上記間隔プラスして前年To取得
			apstrDateZT = DateADD("d",xinterval,apstrDateZF)
					
			'近似日で算出
			If datediff("d",apstrDateF,dateadd("yyyy",1,apstrDateZF)) >= 4 or _
			   datediff("d",apstrDateF,dateadd("yyyy",1,apstrDateZF)) <= -4 Then 
				If apstrDateF > apstrDateZF Then
					apstrDateZF = Format(Dateadd("d", 7, apstrDateZF), "yyyy/mm/dd")
					apstrDateZT = Format(Dateadd("d", 7, apstrDateZT), "yyyy/mm/dd")
				Else
					apstrDateZF = Format(Dateadd("d", -7, apstrDateZF), "yyyy/mm/dd")
					apstrDateZT = Format(Dateadd("d", -7, apstrDateZT), "yyyy/mm/dd")
				End If
			End If
			'対象期間相違チェック用変数設定
			xDateFF = apstrDateZF
			xDateTT = apstrDateZT
		Else
		'同日
			'対象From～Toの間隔取得
			xinterval = DateDiff("d",apstrDateF,apstrDateT)
			'前年From(1年前の同日)		
			apstrDateZF = dateadd("yyyy",-1,apstrDateF)
			'前年Fromに上記間隔プラスして前年To取得
			apstrDateZT = dateadd("d",xinterval,apstrDateZF)
		End If
		
		'ヘッダー
		If apstrDateF = apstrDateT Then
			'実績対象日
			xYoubiNM = format(apstrDateF,"aaa")
			apstrHeader = CStr(left(apstrDateF,4)) & "年" & _
					      CStr(mid(apstrDateF,6,2)) & "月" & _
					      CStr(right(apstrDateF,2)) & "日" & "(" & CStr(xYoubiNM) &")" 
			
			'前年実績対象日
			apstrHeaderZForMeisai = CStr(left(apstrDateZF,4)) & "年" & _
									CStr(mid(apstrDateZF,6,2)) & "月" & _
									CStr(right(apstrDateZF,2)) & "日" & "(" & CStr(format(apstrDateZF,"aaa")) &")" 
		Else
			'実績対象日
			apstrHeader = CStr(left(apstrDateF,4)) & "年" & _
						  CStr(mid(apstrDateF,6,2)) & "月" & _ 
						  CStr(right(apstrDateF,2)) & "日" & "(" & CStr(format(apstrDateF,"aaa")) &")" & _
						    "  ～  " & _
						  CStr(left(apstrDateT,4)) & "年" & _
						  CStr(mid(apstrDateT,6,2)) & "月" & _
						  CStr(right(apstrDateT,2)) & "日" & "(" & CStr(format(apstrDateT,"aaa")) &")"
			'前年実績対象日
			apstrHeaderZForMeisai = CStr(left(apstrDateZF,4)) & "年" & _
									CStr(mid(apstrDateZF,6,2)) & "月" & _ 
									CStr(right(apstrDateZF,2)) & "日" & "(" & CStr(format(apstrDateZF,"aaa")) &")" & _
									  "  ～  " & _
									CStr(left(apstrDateZT,4)) & "年" & _
									CStr(mid(apstrDateZT,6,2)) & "月" & _
									CStr(right(apstrDateZT,2)) & "日" & "(" & CStr(format(apstrDateZT,"aaa")) &")"
		End If
		'前年対象範囲ヘッダー
		apstrHeaderZ = right(apstrDateZF,5) & "  ～  " & right(apstrDateZT,5)

		'yyyy/mm/dd年月日の作成
		apstrYMD_From = apstrDateF
		apstrYMD_To   = apstrDateT
		apstrYMD_ZenFrom = apstrDateZF
		apstrYMD_ZenTo   = apstrDateZT

		'リンク用
		Call csGetGetudo(aspteDateF,apstrKessanD,apintGetudoFlg,apstrLinkNendo)   '月度取得

	End Select
	
	'SVRの場合、対象期間相違チェック(対象期間が異なる場合、ｴﾗｰﾒｯｾｰｼﾞ表示)
	If apintFcKbn = 3 Then
		If xDateFF <> apstrDateFF and apstrDateFF <> "" Then
		'対象期間が異なる場合は合計表示無し
			apintErrFlg = 3
		End If
	
		If xDateTT <> apstrDateTT and apstrDateTT <> "" Then
		'対象期間が異なる場合は合計表示無し
			apintErrFlg = 3
		End If
		
		'比較用に対象期間開始～終了日をグローバル変数にｾｯﾄ
		apstrDateFF = xDateFF
		apstrDateTT = xDateTT
	End If

	afGetHiduke = True

End Function

Function afGetChangeSyucd(xFirstWeekday,xFirstday,xSyucd)
'************************************************************************
'*  関数名　　: function afGetChangeSyucd() 
'*  機能概要　: 週CDから対象週の初日を取得
'*  引数　　　: xFirstWeekday:週初曜日(9),xFirstday:週初日(yyyy/mm/dd)
'*  引数　　　: xSyucd:週CD(99)
'*  戻り値　　: 対象週の初日(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
Dim xCnt
Dim xinterval
Dim xDate
Dim xIdx

	'初期化
	xIdx = 0
	xDate = xFirstday
	
	xIdx = cint(cint(xSyucd)-1) * 7
	xDate = dateadd("d",xIdx,datevalue(xFirstday))
	
	xCnt = weekday(cdate(format(xDate,"yyyy/mm/dd")))
	
	xinterval = cint(xCnt) - cint(xFirstWeekday)
	
	if xinterval >= 0 then
		xCnt = xinterval
	else
		xCnt = cint(xinterval) + 7
	end if
	
	xDate = dateadd("d",-cint(xCnt),cdate(xDate))	
	
	afGetChangeSyucd = format(xDate,"yyyy/mm/dd")
	
End Function
%>

<%
Function afInsertWkData()
'************************************************************************
'*  関数名　　: Function afInsertWkData() 
'*  機能概要　: WKデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xSql
Dim xInsSql
Dim xCnt
Dim xTblNm
Dim xstrJoinSql			'帳票設定用SQL
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R	'企業名称R
Dim xstrItemTenpoNM		'店舗名称
Dim xColNm              '金額取得対象カラム名(純売上/総売上)
Dim xGetKingakuSQL      '金額取得用SQL
	
	'戻り値初期化
	afInsertWkData = False

	On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar230")
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'----------------------------------------------
	'　INSERT対象ﾃﾞｰﾀ取得SQL作成
	'----------------------------------------------
		
	'表示切替日の取得ﾃｰﾌﾞﾙを設定
	Select Case CInt(apintFcKbn)
	Case 0 '本部・店舗
		xTblNm = "MT_店舗選択表示"
	Case 1 'ｼﾞｰ
		xTblNm = "MT_店舗選択表示_See"
	Case 2 'ｻﾞｰ
		xTblNm = "MT_店舗選択表示_Sor"
	Case 3 'SVR
		xTblNm = "MT_店舗選択表示_Svr"
	End Select
	
	'金額取得先を設定
	'売上金額(取得ｶﾗﾑ名設定)
	If apintUriage = 1 or apintUriage = 2 Then
		xColNm = "純売上"
	Else
		xColNm = "総売上"
	End If
	
	'金額取得値の設定
	xGetKingakuSQL = ""
	If apintUriage = 1 Then
		'純売(税込)
		xGetKingakuSQL = "SUM(" & xColNm & " + 消費税)"
	ElseIf apintUriage = 3 Then
		'総売上(税込)
		xGetKingakuSQL = "SUM(" & xColNm & " + 消費税 + 値割引税)"
	Else
		'純売/総売(税抜)
		xGetKingakuSQL = "SUM(" & xColNm & ")"
	End If

	xInsSql = ""
	xInsSql = xInsSql & "SELECT "
	xInsSql = xInsSql &	"	    '" & apstrSessionID & "'"
	xInsSql = xInsSql & "     , '" & apstrSysDate & "'" 
	xInsSql = xInsSql & "     , M_店舗.企業CD"
	xInsSql = xInsSql & "     , M_企業.企業略称"
	xInsSql = xInsSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xInsSql = xInsSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xInsSql = xInsSql & "     , M_店舗.店舗CD"
	xInsSql = xInsSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xInsSql = xInsSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xInsSql = xInsSql & "     , 1 AS 集計ﾌﾗｸﾞ "
	'ソート順：SELECT
	If apintSort = 1 Then
		xInsSql = xInsSql & "     , M_店舗.地区CD"
		xInsSql = xInsSql & "     , M_地区.地区名称"
	ElseIf apintSort = 2 Then
		xInsSql = xInsSql & "     , M_店舗.業態CD"
		xInsSql = xInsSql & "     , M_業態.業態名称"
	Else
		xInsSql = xInsSql & "     , CASE WHEN M_店舗.真FC区分 = 0 "
		xInsSql = xInsSql & "            THEN 0 "
		xInsSql = xInsSql & "            ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xInsSql = xInsSql & "                      THEN M_店舗.FCｵｰﾅｰ企業CD "
		xInsSql = xInsSql & "                      ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xInsSql = xInsSql & "                                THEN 0 "
		xInsSql = xInsSql & "                                ELSE 999999998 "
		xInsSql = xInsSql & "                           END "
		xInsSql = xInsSql & "                 END "
		xInsSql = xInsSql & "       END AS FCｺｰﾄﾞ "
		xInsSql = xInsSql & "     , CASE WHEN M_店舗.真FC区分 = 0 "
		xInsSql = xInsSql & "            THEN '直営店' "
		xInsSql = xInsSql & "            ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xInsSql = xInsSql & "                      THEN WM_FCｵｰﾅｰ企業.企業略称 "
		xInsSql = xInsSql & "                      ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xInsSql = xInsSql & "                                THEN '直営店' "
		xInsSql = xInsSql & "                                ELSE '企業設定なし' "
		xInsSql = xInsSql & "                           END "
		xInsSql = xInsSql & "                 END "
		xInsSql = xInsSql & "       END FC名称 "
	End If
	xInsSql = xInsSql & "     , CASE WHEN 予算.客数 IS NULL THEN 0 ELSE 予算.客数 END AS 予算客数"
	xInsSql = xInsSql & "     , CASE WHEN 予算.金額 IS NULL THEN 0 ELSE 予算.金額 END AS 予算金額"
	xInsSql = xInsSql & "     , CASE WHEN 予算.客単価 IS NULL THEN 0 ELSE 予算.客単価 END AS 予算客単価"
	xInsSql = xInsSql & "     , CASE WHEN 予算.日数 IS NULL THEN 0 ELSE 予算.日数 END AS 予算日数"
	xInsSql = xInsSql & "     , CASE WHEN 実績.客数 IS NULL THEN 0 ELSE 実績.客数 END AS 実績客数"
	xInsSql = xInsSql & "     , CASE WHEN 実績.金額 IS NULL THEN 0 ELSE 実績.金額 END AS 実績金額"
	xInsSql = xInsSql & "     , CASE WHEN 実績.客単価 IS NULL THEN 0 ELSE 実績.客単価 END AS 実績客単価"
	xInsSql = xInsSql & "     , CASE WHEN 実績.日数 IS NULL THEN 0 ELSE 実績.日数 END AS 実績日数"
	xInsSql = xInsSql & "     , CASE WHEN 前年.客数 IS NULL THEN 0 ELSE 前年.客数 END AS 前年客数"
	xInsSql = xInsSql & "     , CASE WHEN 前年.金額 IS NULL THEN 0 ELSE 前年.金額 END AS 前年金額"
	xInsSql = xInsSql & "     , CASE WHEN 前年.客単価 IS NULL THEN 0 ELSE 前年.客単価 END AS 前年客単価"
	xInsSql = xInsSql & "     , CASE WHEN 前年.日数 IS NULL THEN 0 ELSE 前年.日数 END AS 前年日数"
	xInsSql = xInsSql & "     , '" & apstrHeader & "' "
	xInsSql = xInsSql & "     , '" & apstrHeaderZ & "' "
	xInsSql = xInsSql & "  FROM M_店舗"
	xInsSql = xInsSql & "  INNER JOIN M_企業"
	xInsSql = xInsSql & "  ON M_店舗.企業CD = M_企業.企業CD"

	'店舗絞込用SQL
	xInsSql = xInsSql & "  INNER JOIN ("
	xInsSql = xInsSql & "   SELECT 表示切替日,表示企業CD,表示店舗CD FROM " & xTblNm & " WK_店舗 "
	xInsSql = xInsSql & "				 INNER JOIN ("
	xInsSql = xInsSql &				 cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKitenbi, apstrTaisyoKigyoCd, apstrSelTenpo)
	xInsSql = xInsSql & "				) WK_選択店舗 "
	xInsSql = xInsSql & "				 ON "
	xInsSql = xInsSql & "				 WK_店舗.表示企業CD = WK_選択店舗.企業CD AND WK_店舗.表示店舗CD = WK_選択店舗.店舗CD "
	xInsSql = xInsSql & "                AND WK_店舗.表示店舗CD = WK_選択店舗.店舗CD "
	xInsSql = xInsSql & "   WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	If apintFcKbn = 3 Then
		'SVRの場合、ﾕｰｻﾞﾛｸﾞｲﾝIDも条件に
		xInsSql = xInsSql & "     AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "'"
	End If
	xInsSql = xInsSql & "  ) WK_閉店店舗 "
	xInsSql = xInsSql & "  ON "
	xInsSql = xInsSql & "  M_店舗.企業CD = WK_閉店店舗.表示企業CD AND M_店舗.店舗CD = WK_閉店店舗.表示店舗CD "
		
	xInsSql = xInsSql & "  LEFT JOIN (SELECT 企業CD"
	xInsSql = xInsSql & "					 , 店舗CD"
	xInsSql = xInsSql & "					 , COUNT(企業CD) AS 日数"
	xInsSql = xInsSql & "					 , SUM(客数) AS 客数"
	xInsSql = xInsSql & "					 , SUM(金額) AS 金額"
	xInsSql = xInsSql & "					 , CASE WHEN SUM(金額) = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						round(SUM(金額)/SUM(客数),0) END"
	xInsSql = xInsSql & "					   END AS 客単価"
	'検索条件：予算
	If apintJyoken = 1 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上予算F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年度 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上年度 <= '" & apstrDateT & "'"
	ElseIf apintJyoken = 2 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上予算F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年月 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上年月 <= '" & apstrDateT & "'"
	Else
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_日別売上予算F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上日 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上日 <= '" & apstrDateT & "'"
	End If
	xInsSql = xInsSql & "				GROUP BY 企業CD,店舗CD) AS 予算 ON"
	xInsSql = xInsSql & "  M_店舗.企業CD = 予算.企業CD AND"
	xInsSql = xInsSql & "  M_店舗.店舗CD = 予算.店舗CD"
	xInsSql = xInsSql & "  LEFT JOIN (SELECT 企業CD"
	xInsSql = xInsSql & "					 , 店舗CD"
	xInsSql = xInsSql & "					 , COUNT(企業CD) AS 日数"
	xInsSql = xInsSql & "					 , SUM(客数) AS 客数"
	xInsSql = xInsSql & "					 , " & xGetKingakuSQL & " AS 金額"
	xInsSql = xInsSql & "					 , CASE WHEN " & xGetKingakuSQL & " = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						round(" & xGetKingakuSQL & "/SUM(客数),0) END"
	xInsSql = xInsSql & "					   END AS 客単価"
	'検索条件：実績
	If apintJyoken = 1 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年度 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上年度 <= '" & apstrDateT & "'"
	ElseIf apintJyoken = 2 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年月 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上年月 <= '" & apstrDateT & "'"
	Else
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上日 >= '" & apstrDateF & "' AND"
		xInsSql = xInsSql & "					売上日 <= '" & apstrDateT & "'"
	End If
	xInsSql = xInsSql & "				GROUP BY 企業CD,店舗CD) AS 実績 ON"
	xInsSql = xInsSql & "  M_店舗.企業CD = 実績.企業CD AND"
	xInsSql = xInsSql & "  M_店舗.店舗CD = 実績.店舗CD"
	xInsSql = xInsSql & "  LEFT JOIN (SELECT 企業CD"
	xInsSql = xInsSql & "					 , 店舗CD"
	xInsSql = xInsSql & "					 , COUNT(企業CD) AS 日数"
	xInsSql = xInsSql & "					 , SUM(客数) AS 客数"
	xInsSql = xInsSql & "					 , " & xGetKingakuSQL & " AS 金額"
	xInsSql = xInsSql & "					 , CASE WHEN " & xGetKingakuSQL & " = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						CASE WHEN SUM(客数) = 0 THEN 0 ELSE"
	xInsSql = xInsSql & "						round(" & xGetKingakuSQL & "/SUM(客数),0) END"
	xInsSql = xInsSql & "					   END AS 客単価"
	'検索条件：前年
	If apintJyoken = 1 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateZF,apstrDateZT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年度 >= '" & apstrDateZF & "' AND"
		xInsSql = xInsSql & "					売上年度 <= '" & apstrDateZt & "'"
	ElseIf apintJyoken = 2 Then
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_月別売上F",apstrDateZF,apstrDateZT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上年月 >= '" & apstrDateZF & "' AND"
		xInsSql = xInsSql & "					売上年月 <= '" & apstrDateZt & "'"
	Else
		'過去実績対応
		xInsSql = xInsSql & " FROM "
		xInsSql = xInsSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateZF,apstrDateZT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrTaisyoKigyoCd,apstrSelTenpo,"",False)
		xInsSql = xInsSql & "				WHERE"
		xInsSql = xInsSql & "					売上日 >= '" & apstrDateZF & "' AND"
		xInsSql = xInsSql & "					売上日 <= '" & apstrDateZt & "'"
	End If
	xInsSql = xInsSql & "				GROUP BY 企業CD,店舗CD) AS 前年 ON"
	xInsSql = xInsSql & "  M_店舗.企業CD = 前年.企業CD AND"
	xInsSql = xInsSql & "  M_店舗.店舗CD = 前年.店舗CD"
	'ソート順：FROM
	If apintSort = 1 Then
		xInsSql = xInsSql & "  LEFT JOIN M_地区 "
		xInsSql = xInsSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xInsSql = xInsSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf apintSort = 2 Then
		xInsSql = xInsSql & "  LEFT JOIN M_業態 "
		xInsSql = xInsSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xInsSql = xInsSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	Else
		xInsSql = xInsSql & "  LEFT JOIN M_企業 WM_FCｵｰﾅｰ企業 "
		xInsSql = xInsSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = WM_FCｵｰﾅｰ企業.企業CD "
	End If
		
	'帳票設定SQLをJOIN
	xInsSql = xInsSql &    xstrJoinSql
		
	'WHERE句(閉店していない店舗+閉店店舗で実績があるものを取得)
	xInsSql = xInsSql & " WHERE CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(varchar(10),current_timestamp,111) "
	xInsSql = xInsSql & "            THEN 1 ELSE 0 "
	xInsSql = xInsSql & "       END = 0 "
	xInsSql = xInsSql & "    OR "
	xInsSql = xInsSql & "       (CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(varchar(10),current_timestamp,111) "
	xInsSql = xInsSql & "             THEN 1 ELSE 0 "
	xInsSql = xInsSql & "        END = 1 "
	xInsSql = xInsSql & "        AND "
	xInsSql = xInsSql & "        (実績.客数 <> 0 OR 実績.金額 <> 0 OR 前年.客数 <> 0 OR 前年.金額 <> 0) "
	xInsSql = xInsSql & "       ) "

	'ORDER句
	xInsSql = xInsSql & "	 ORDER BY"
	If apintSort = 1 Then
		xInsSql = xInsSql & "  地区CD "
	ElseIf apintSort = 2 Then
		xInsSql = xInsSql & "  業態CD "
	Else
		xInsSql = xInsSql & "  CASE WHEN M_店舗.真FC区分 = 0 "
		xInsSql = xInsSql & "       THEN 0 "
		xInsSql = xInsSql & "       ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xInsSql = xInsSql & "                 THEN M_店舗.FCｵｰﾅｰ企業CD "
		xInsSql = xInsSql & "                 ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xInsSql = xInsSql & "                           THEN 0 "
		xInsSql = xInsSql & "                           ELSE 999999998 "
		xInsSql = xInsSql & "                      END "
		xInsSql = xInsSql & "            END "
		xInsSql = xInsSql & "  END "
	End If
	xInsSql = xInsSql & "    , 店舗CD"

	'----------------------------------------------
	'　明細データを登録
	'----------------------------------------------
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_店舗別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時" 
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業略称"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 集計ﾌﾗｸﾞ"
	xSql = xSql & "     , SortCD"
	xSql = xSql & "     , SortNM"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 予算客単価"
	xSql = xSql & "     , 予算日数"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 実績客単価"
	xSql = xSql & "     , 実績日数"
	xSql = xSql & "     , 前年客数"
	xSql = xSql & "     , 前年金額"
	xSql = xSql & "     , 前年客単価"
	xSql = xSql & "     , 前年日数"
	xSql = xSql & "     , 対象日"
	xSql = xSql & "     , 前年実績対象日"
	xSql = xSql & "     ) "
	xSql = xSql & xInsSql
				
	'SQL実行
	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
				
	If xCnt <> 0 Then
		'INSERT対象が1件以上ある場合、ﾃﾞｰﾀ存在ﾌﾗｸﾞを更新
		apDataExist = True
	End If

	'正常終了
	afInsertWkData = True
	
End Function
%>

<%
Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　: Function afInsertWkData_Graph() 
'*  機能概要　: WKデータ作成(グラフ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xstrTitle
	Dim xstrTitleDate
	
	afInsertWkData_Graph = False

On Error Resume Next
	
	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（店舗別）"
	
	xstrTitleDate = ""
	Select Case CStr(apintJyoken)
	Case "1"	'年度指定
		If apstrDateF = apstrDateT Then
			xstrTitleDate = apstrDateT & "年度　"
		Else
			xstrTitleDate = apstrDateF & "年度～" & apstrDateT & "年度　"
		End If
	Case "2"	'月度指定
		If apstrDateF = apstrDateT then
			xstrTitleDate = left(apstrDateT, 4) & "年" & right(apstrDateT, 2) & "月度　"
		Else
			xstrTitleDate = left(apstrDateF, 4) & "年" & right(apstrDateF, 2) & "月度～" & _
						    left(apstrDateT, 4) & "年" & right(apstrDateT, 2) & "月度　"
		End If
	Case "3"	'日指定
		If apstrDateF = apstrDateT Then
			xstrTitleDate = left(apstrDateT, 4) & "年" & mid(apstrDateT, 6, 2) & "月" & right(apstrDateT, 2) & "日度"
		Else
			xstrTitleDate = left(apstrDateF, 4) & "年" & mid(apstrDateF, 6, 2) & "月" & right(apstrDateF, 2) & "日度～" & _
							left(apstrDateT, 4) & "年" & mid(apstrDateT, 6, 2) & "月" & right(apstrDateT, 2) & "日度"
		End If
	End Select
	
	xstrTitle = xstrTitle & xstrTitleDate
	
	Select Case apintSort
		Case 1
			xstrTitle = xstrTitle & "（地区別）"
		Case 2
			xstrTitle = xstrTitle & "（業態別）"
		Case 3
			xstrTitle = xstrTitle & "（直営／ＦＣ別）"
	End Select
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_G店舗別予算実績表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , タイトル"
	xSql = xSql & "     , 改頁区分"
	xSql = xSql & "     , SortCD"
	xSql = xSql & "     , 予算客数"
	xSql = xSql & "     , 予算金額"
	xSql = xSql & "     , 実績客数"
	xSql = xSql & "     , 実績金額"
	xSql = xSql & "     , 前年実績客数"
	xSql = xSql & "     , 前年実績金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , '" & xstrTitle & "'"
	xSql = xSql & "     , (ROW_NUMBER() OVER (ORDER BY"
	xSql = xSql & "		  SortCD ASC"
	xSql = xSql & "		, 店舗CD ASC"
	xSql = xSql & "       ) - 1) / " & CStr(apintDayPerPage)
	xSql = xSql & "		, SortCD"
	xSql = xSql & "     , SUM(予算客数) AS 予算客数"
	xSql = xSql & "     , SUM(予算金額) AS 予算金額"
	xSql = xSql & "     , SUM(実績客数) AS 実績客数"
	xSql = xSql & "     , SUM(実績金額) AS 実績金額"
	xSql = xSql & "     , SUM(前年客数) AS 前年客数"
	xSql = xSql & "     , SUM(前年金額) AS 前年金額"
	xSql = xSql & "  FROM SVA_店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , SortCD"
	'SQL実行
	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'エラー
	    Call csOutputLogTxt(err.number, "afInsertWkData_Graph(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'INSERT件数0件の場合ｴﾗｰ
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	afInsertWkData_Graph = True
End Function
%>

<%
Function afInsertNichiji()
'************************************************************************
'*  関数名　　　: Function afInsertNichiji()
'*  機能概要　　: パターン2(日時予実表)のﾜｰｸ登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.1.23 新規作成 by 神田
'*			　　: Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xSql 	'SQL文
Dim xCnt	'実行件数
Dim xIdx

'帳票表示設定用
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoCD_R
Dim xItemKigyoDisp_R
Dim xItemTenpoNM

'SQL取得用変数
Dim xTblNm	'店舗ﾃｰﾌﾞﾙ
Dim xColNm	'純売上or総売上
Dim xGetKingakuSQL	'金額取得SQL

On Error Resume Next

	afInsertNichiji = False


	'------------------------------------------------------------------------
	'SQL作成用変数の設定
	'------------------------------------------------------------------------
	'表示切替日の取得ﾃｰﾌﾞﾙを設定
	Select Case CInt(apintFcKbn)
	Case 0 '本部・店舗
		xTblNm = "MT_店舗選択表示"
	Case 1 'ｼﾞｰ
		xTblNm = "MT_店舗選択表示_See"
	Case 2 'ｻﾞｰ
		xTblNm = "MT_店舗選択表示_Sor"
	Case 3 'SVR
		xTblNm = "MT_店舗選択表示_Svr"
	End Select
	
	'金額取得先を設定
	'売上金額(取得ｶﾗﾑ名設定)
	If apintUriage = 1 or apintUriage = 2 Then
		xColNm = "純売上"
	Else
		xColNm = "総売上"
	End If
	'金額取得値の設定
	xGetKingakuSQL = ""
	If apintUriage = 1 Then
		'純売(税込)
		xGetKingakuSQL = "SUM(" & xColNm & " + 消費税)"
	ElseIf apintUriage = 3 Then
		'総売上(税込)
		xGetKingakuSQL = "SUM(" & xColNm & " + 消費税 + 値割引税)"
	Else
		'純売/総売(税抜)
		xGetKingakuSQL = "SUM(" & xColNm & ")"
	End If


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	'----------------------------------------------
	'　※取得するﾃｰﾌﾞﾙ名は以下の関数を使用する(A_○○かBK_○○か)
	'----------------------------------------------
	'※cfGetJissekiDataSubQuery()
	'	引数1  : テーブル名
	'	引数2  : 取得開始日(YYYY/MM/DD or YYYY/MM or YYYY)
	'	引数3  : 取得終了日(YYYY/MM/DD or YYYY/MM or YYYY)
	'	引数4  : FCﾓｰﾄﾞ(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR本部)
	'	引数5  : ﾛｸﾞｵﾝ企業CD
	'	引数6  : ﾛｸﾞｵﾝﾕｰｻﾞID
	'	引数7  : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
	'	引数8  : 選択企業CD
	'	引数9  : 選択店舗indexのCSV
	'	引数10 : SQLのWHERE文(企業店舗以外で絞込みを行いたい場合ここに記載)
	'	引数11 : DBアクセスフラグ
	'※引数8の選択企業CDは、選択企業CDをセットする

	xSql = "INSERT INTO SVA_店舗別日次予実表( "
	xSql = xSql & "  SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,企業略称 "
	xSql = xSql & " ,企業CDL "
	xSql = xSql & " ,企業名称L "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名称 "
	xSql = xSql & " ,企業名称R "
	xSql = xSql & " ,地区業態CD "
	xSql = xSql & " ,地区業態名称 "
	xSql = xSql & " ,週計ﾌﾗｸﾞ "
	xSql = xSql & " ,月計ﾌﾗｸﾞ "
	xSql = xSql & " ,売上日 "
	xSql = xSql & " ,表示日付 "
	xSql = xSql & " ,週CD "
	xSql = xSql & " ,週番号 "
	xSql = xSql & " ,曜日 "
	xSql = xSql & " ,天候 "
	xSql = xSql & " ,予算金額 "
	xSql = xSql & " ,実績金額 "
	xSql = xSql & " ,前年売上日 "
	xSql = xSql & " ,前年実績金額 "
	xSql = xSql & " ,売上予算比 "
	xSql = xSql & " ,売上前年比 "
	xSql = xSql & " ,予算社員労働時間 "
	xSql = xSql & " ,予算PA労働時間 "
	xSql = xSql & " ,予算労働時間日計 "
	xSql = xSql & " ,実績社員労働時間 "
	xSql = xSql & " ,実績PA労働時間 "
	xSql = xSql & " ,実績労働時間日計 "
	xSql = xSql & " ,時間差異"
	xSql = xSql & " ,予算人時売上高日計"
	xSql = xSql & " ,実績人時売上高日計"
	xSql = xSql & " ,人時差異 "
	xSql = xSql & " ,仕入金額 "
	xSql = xSql & " ,仕入率 "
	xSql = xSql & " ,予算客数 "
	xSql = xSql & " ,予算客単価 "
	xSql = xSql & " ,実績客数 "
	xSql = xSql & " ,実績客単価 "
	xSql = xSql & " ,前年実績客数 "
	xSql = xSql & " ,前年実績客単価 "
	xSql = xSql & " ,対象日 "
	xSql = xSql & " ,開始日 "
	xSql = xSql & " ,終了日 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT "
	xSql = xSql & "  '" & apstrSessionID  & "' AS SESSIONID "
	xSql = xSql & " ,'" & apstrSysDate & "' AS 作成日時 "
	xSql = xSql & " ,M_店舗.企業CD "
	xSql = xSql & " ,M_企業.企業略称 "
	xSql = xSql & " ,"  & xItemKigyoCD_L   & " AS 企業CDL "
	xSql = xSql & " ,"  & xItemKigyoNM_L   & " AS 企業名称L "
	xSql = xSql & " ,M_店舗.店舗CD "
	xSql = xSql & " ,"  & xItemTenpoNM     & " AS 店舗名称 "
	xSql = xSql & " ,"  & xItemKigyoDisp_R & " AS 企業名称R "
	'ソート順：SELECT
	If apintSort = 1 Then
		xSql = xSql & " ,M_店舗.地区CD "
		xSql = xSql & " ,M_地区.地区名称 "
	ElseIf apintSort = 2 Then
		xSql = xSql & " ,M_店舗.業態CD "
		xSql = xSql & " ,M_業態.業態名称 "
	Else
		xSql = xSql & " , CASE WHEN M_店舗.真FC区分 = 0 "
		xSql = xSql & "        THEN 0 "
		xSql = xSql & "        ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xSql = xSql & "                  THEN M_店舗.FCｵｰﾅｰ企業CD "
		xSql = xSql & "                  ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xSql = xSql & "                            THEN 0 "
		xSql = xSql & "                            ELSE 999999997 "
		xSql = xSql & "                       END "
		xSql = xSql & "             END "
		xSql = xSql & "   END AS FCｺｰﾄﾞ "
		xSql = xSql & " , CASE WHEN M_店舗.真FC区分 = 0 "
		xSql = xSql & "        THEN '直営店' "
		xSql = xSql & "        ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xSql = xSql & "                  THEN WM_FCｵｰﾅｰ企業.企業略称 "
		xSql = xSql & "                  ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xSql = xSql & "                            THEN '直営店' "
		xSql = xSql & "                            ELSE '企業設定なし' "
		xSql = xSql & "                       END "
		xSql = xSql & "             END "
		xSql = xSql & "   END FC名称 "
	End If
	xSql = xSql & " ,0 AS 週計ﾌﾗｸﾞ "
	xSql = xSql & " ,0 AS 月計ﾌﾗｸﾞ "
	xSql = xSql & " ,'' AS 売上日 "
	xSql = xSql & " ,'' AS 表示日付 "
	xSql = xSql & " ,0 AS 週CD "
	xSql = xSql & " ,0 AS 週番号 "
	xSql = xSql & " ,0 AS 曜日 "
	xSql = xSql & " ,0 AS 天候 "
	xSql = xSql & " ,ISNULL(予算F.金額,0) AS 予算金額 "
	xSql = xSql & " ,ISNULL(実績F.金額,0) AS 実績金額 "
	xSql = xSql & " ,'' AS 前年売上日 "
	xSql = xSql & " ,ISNULL(前年実績F.金額,0) AS 前年実績金額 "
	xSql = xSql & " ,CASE WHEN ISNULL(予算F.金額,0) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ISNULL(実績F.金額,0)/ISNULL(予算F.金額,0)*100 "
	xSql = xSql & "  END AS 売上予算比 "
	xSql = xSql & " ,CASE WHEN ISNULL(前年実績F.金額,0) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ISNULL(実績F.金額,0)/ISNULL(前年実績F.金額,0)*100 "
	xSql = xSql & "  END AS 売上前年比 "
	xSql = xSql & " ,ISNULL(予算労働時間F.社員労働時間,0) AS 予算社員労働時間 "
	xSql = xSql & " ,ISNULL(予算労働時間F.PA労働時間,0) AS 予算PA労働時間 "
	xSql = xSql & " ,ISNULL(予算労働時間F.日計,0) AS 予算労働時間日計 "
	xSql = xSql & " ,ISNULL(実績労働時間F.社員労働時間,0) AS 実績社員労働時間 "
	xSql = xSql & " ,ISNULL(実績労働時間F.PA労働時間,0) AS 実績PA労働時間 "
	xSql = xSql & " ,ISNULL(実績労働時間F.日計,0) AS 実績労働時間日計 "
	xSql = xSql & " ,ISNULL(実績労働時間F.日計,0) - ISNULL(予算労働時間F.日計,0) AS 時間差異"
	xSql = xSql & " ,CASE WHEN ISNULL(予算労働時間F.日計,0) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND(ISNULL(予算F.金額,0)/ISNULL(予算労働時間F.日計,0),0) "
	xSql = xSql & "  END AS 予算人時売上高日計 "
	xSql = xSql & " ,CASE WHEN ISNULL(実績労働時間F.日計,0) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND(ISNULL(実績F.金額,0)/ISNULL(実績労働時間F.日計,0),0) "
	xSql = xSql & "  END AS 実績人時売上高日計 "
	xSql = xSql & " ,(CASE WHEN ISNULL(実績労働時間F.日計,0) = 0 "
	xSql = xSql & "        THEN 0 "
	xSql = xSql & "        ELSE ROUND(ISNULL(実績F.金額,0)/ISNULL(実績労働時間F.日計,0),0) "
	xSql = xSql & "   END "
	xSql = xSql & "   - "
	xSql = xSql & "   CASE WHEN ISNULL(予算労働時間F.日計,0) = 0 "
	xSql = xSql & "        THEN 0 "
	xSql = xSql & "        ELSE ROUND(ISNULL(予算F.金額,0)/ISNULL(予算労働時間F.日計,0),0) "
	xSql = xSql & "   END ) AS 人時差異 "
	xSql = xSql & " ,ISNULL(仕入F.店舗伝票合計金額,0) AS 仕入金額 "
	xSql = xSql & " ,CASE WHEN ISNULL(実績F.金額,0) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ISNULL(仕入F.店舗伝票合計金額,0)/ISNULL(実績F.金額,0)*100 "
	xSql = xSql & "  END AS 仕入率 "
	xSql = xSql & " ,ISNULL(予算F.客数,0) AS 予算客数 "
	xSql = xSql & " ,ISNULL(予算F.客単価,0) AS 予算客単価 "
	xSql = xSql & " ,ISNULL(実績F.客数,0) AS 実績客数 "
	xSql = xSql & " ,ISNULL(実績F.客単価,0) AS 実績客単価 "
	xSql = xSql & " ,ISNULL(前年実績F.客数,0) AS 前年実績客数 "
	xSql = xSql & " ,ISNULL(前年実績F.客単価,0) AS 前年実績客単価 "
	xSql = xSql & " ,'" & apstrHeader & "' AS 対象日 "
	xSql = xSql & " ,'" & apstrDateF & "' AS 開始日 "
	xSql = xSql & " ,'" & apstrDateT & "' AS 終了日 "
	xSql = xSql & "   FROM M_店舗 "
	xSql = xSql & "   INNER JOIN M_企業"
	xSql = xSql & "     ON M_店舗.企業CD = M_企業.企業CD"
	'--JOIN (閉店店舗)-------------------------------------
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql & "        SELECT 表示切替日 "
	xSql = xSql & "             , 表示企業CD "
	xSql = xSql & "             , 表示店舗CD "
	xSql = xSql & "          FROM " & xTblNm & " WK_店舗 "
	xSql = xSql & "         INNER JOIN ( " 
	xSql = xSql &                        cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKitenbi, apstrTaisyoKigyoCd, apstrSelTenpo)
	xSql = xSql &                    " ) WK_選択店舗 "
	xSql = xSql & "            ON WK_店舗.表示企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "           AND WK_店舗.表示店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "         WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	If apintFcKbn = 3 Then
		'SVRの場合、ﾕｰｻﾞﾛｸﾞｲﾝIDも条件に
		xSql = xSql & "     AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "'"
	End If
	xSql = xSql & "             ) WK_閉店店舗 "
	xSql = xSql & "     ON M_店舗.企業CD = WK_閉店店舗.表示企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = WK_閉店店舗.表示店舗CD "
	'--JOIN (予算F)----------------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , SUM(金額) AS 金額 "
	xSql = xSql & "             , SUM(客数) AS 客数 "
	xSql = xSql & "             , CASE WHEN SUM(客数) = 0 "
	xSql = xSql & "                    THEN 0 "
	xSql = xSql & "                    ELSE ROUND( SUM(金額)/SUM(客数), 0 ) "
	xSql = xSql & "               END AS 客単価 "
	xSql = xSql & "          FROM "
	Select Case CStr(apintJyoken)
	Case "1"
		'年度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上予算F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年度 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上年度 <= '" & apstrDateT & "'"
	Case "2"
		'月度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上予算F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年月 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上年月 <= '" & apstrDateT & "'"
	Case Else
		'年月日
		xSql = xSql &             cfGetJissekiDataSubQuery("A_日別売上予算F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上日 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上日 <= '" & apstrDateT & "'"
	End Select
	xSql = xSql & "         GROUP BY 企業CD "
	xSql = xSql & "                , 店舗CD "
	xSql = xSql & "             ) AS 予算F "
	xSql = xSql & "     ON M_店舗.企業CD = 予算F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 予算F.店舗CD "
	'--JOIN (実績F)----------------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , " & xGetKingakuSQL & " AS 金額 "
	xSql = xSql & "             , SUM(客数) AS 客数 "
	xSql = xSql & "             , CASE WHEN SUM(客数) = 0 "
	xSql = xSql & "                    THEN 0 "
	xSql = xSql & "                    ELSE ROUND( " & xGetKingakuSQL & "/SUM(客数), 0 ) "
	xSql = xSql & "               END AS 客単価 "
	xSql = xSql & "          FROM "
	Select Case CStr(apintJyoken)
	Case "1"
		'年度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年度 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上年度 <= '" & apstrDateT & "'"
	Case "2"
		'月度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年月 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上年月 <= '" & apstrDateT & "'"
	Case Else
		'年月日
		xSql = xSql &             cfGetJissekiDataSubQuery("A_日別売上F", apstrDateF, apstrDateT, _
		                                                    apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                    9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上日 >= '" & apstrDateF & "'"
		xSql = xSql & "       AND 売上日 <= '" & apstrDateT & "'"
	End Select
	xSql = xSql & "         GROUP BY 企業CD "
	xSql = xSql & "                , 店舗CD "
	xSql = xSql & "             ) AS 実績F "
	xSql = xSql & "     ON M_店舗.企業CD = 実績F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 実績F.店舗CD "
	'--JOIN (前年実績F)------------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , " & xGetKingakuSQL & " AS 金額 "
	xSql = xSql & "             , SUM(客数) AS 客数 "
	xSql = xSql & "             , CASE WHEN SUM(客数) = 0 "
	xSql = xSql & "                    THEN 0 "
	xSql = xSql & "                    ELSE ROUND( " & xGetKingakuSQL & "/SUM(客数), 0 ) "
	xSql = xSql & "               END AS 客単価 "
	xSql = xSql & "          FROM "
	Select Case CStr(apintJyoken)
	Case "1"
		'年度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上F", apstrDateZF, apstrDateZT, _
		                                                   apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                   9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年度 >= '" & apstrDateZF & "'"
		xSql = xSql & "       AND 売上年度 <= '" & apstrDateZt & "'"
	Case "2"
		'月度
		xSql = xSql &             cfGetJissekiDataSubQuery("A_月別売上F", apstrDateZF, apstrDateZT, _
		                                                   apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                   9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上年月 >= '" & apstrDateZF & "'"
		xSql = xSql & "       AND 売上年月 <= '" & apstrDateZt & "'"
	Case Else
		'年月日
		xSql = xSql &             cfGetJissekiDataSubQuery("A_日別売上F", apstrDateZF, apstrDateZT, _
		                                                   apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                   9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "     WHERE 売上日 >= '" & apstrDateZF & "'"
		xSql = xSql & "       AND 売上日 <= '" & apstrDateZt & "'"
	End Select
	xSql = xSql & "         GROUP BY 企業CD "
	xSql = xSql & "                , 店舗CD "
	xSql = xSql & "             ) AS 前年実績F "
	xSql = xSql & "     ON M_店舗.企業CD = 前年実績F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 前年実績F.店舗CD "
	'--JOIN (予算労働時間F)--------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	If CStr(apintKintaiKbn) = "1" Then
		'E_人員配置Fから取得
		xSql = xSql & "        SELECT 企業CD "
		xSql = xSql & "             , 店舗CD "
		xSql = xSql & "             , SUM(ISNULL(社員労働時間,0)) AS 社員労働時間 "
		xSql = xSql & "             , SUM(ISNULL(PA労働時間,0)) AS PA労働時間 "
		xSql = xSql & "             , SUM(ISNULL(社員労働時間,0)) + SUM(ISNULL(PA労働時間,0)) AS 日計 "
		xSql = xSql & "          FROM ( "
		xSql = xSql & "               SELECT E_人員配置F.企業CD "
		xSql = xSql & "                    , E_人員配置F.店舗CD "
		xSql = xSql & "                    , CASE WHEN M_社員.社員区分 = 0 THEN 0 ELSE 1 END AS 社員区分 "
		xSql = xSql & "                    , CASE WHEN CASE WHEN M_社員.社員区分 = 0 THEN 0 ELSE 1 END = 0 "
		xSql = xSql & "                           THEN SUM(ISNULL(E_人員配置F.労働時間,0)) "
		xSql = xSql & "                           ELSE 0 "
		xSql = xSql & "                      END AS 社員労働時間 "
		xSql = xSql & "                    , CASE WHEN CASE WHEN M_社員.社員区分 = 0 THEN 0 ELSE 1 END <> 0 "
		xSql = xSql & "                           THEN SUM(ISNULL(E_人員配置F.労働時間,0)) "
		xSql = xSql & "                           ELSE 0 "
		xSql = xSql & "                      END AS PA労働時間 "
		xSql = xSql & "                 FROM "
		xSql = xSql &                        cfGetJissekiDataSubQuery("E_人員配置F", apstrYMD_From, apstrYMD_To, _
		                                                              apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                              9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "                INNER JOIN M_社員 "
		xSql = xSql & "                   ON E_人員配置F.企業CD = M_社員.企業CD "
'		xSql = xSql & "                  AND E_人員配置F.店舗CD = M_社員.店舗CD "
		xSql = xSql & "                  AND E_人員配置F.社員CD = M_社員.社員CD "
		xSql = xSql & "                WHERE 年月日 >= '" & apstrYMD_From & "'"
		xSql = xSql & "                  AND 年月日 <= '" & apstrYMD_To & "'"
		xSql = xSql & "                GROUP BY E_人員配置F.企業CD "
		xSql = xSql & "                       , E_人員配置F.店舗CD "
		xSql = xSql & "                       , CASE WHEN M_社員.社員区分 = 0 THEN 0 ELSE 1 END "
		xSql = xSql & "               ) WK_人員配置 "
		xSql = xSql & "         GROUP BY 企業CD "
		xSql = xSql & "                , 店舗CD "
	Else
		'B_勤怠予定ﾃﾞｰﾀから取得
		xSql = xSql & "        SELECT 企業CD "
		xSql = xSql & "             , 店舗CD "
		xSql = xSql & "             , SUM(ISNULL(社員H,0)) AS 社員労働時間 "
		xSql = xSql & "             , SUM(ISNULL(PAH,0)) AS PA労働時間 "
		xSql = xSql & "             , SUM(ISNULL(社員H,0)) + SUM(ISNULL(PAH,0)) AS 日計 "
		xSql = xSql & "          FROM "
		xSql = xSql &                 cfGetJissekiDataSubQuery("B_勤怠予定ﾃﾞｰﾀ", apstrYMD_From, apstrYMD_To, _
		                                                       apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
		                                                       9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
		xSql = xSql & "         WHERE 年月日 >= '" & apstrYMD_From & "'"
		xSql = xSql & "           AND 年月日 <= '" & apstrYMD_To & "'"
		xSql = xSql & "         GROUP BY 企業CD "
		xSql = xSql & "                , 店舗CD "	
	End If
	xSql = xSql & "             ) AS 予算労働時間F "
	xSql = xSql & "     ON M_店舗.企業CD = 予算労働時間F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 予算労働時間F.店舗CD "
	'--JOIN (実績労働時間F)------------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , SUM(ISNULL(社員実労H,0)) AS 社員労働時間 "
	xSql = xSql & "             , SUM(ISNULL(PA実労H,0)) AS PA労働時間 "
	xSql = xSql & "             , SUM(ISNULL(社員実労H,0)) + SUM(ISNULL(PA実労H,0)) AS 日計 "
	xSql = xSql & "          FROM "
	xSql = xSql &                 cfGetJissekiDataSubQuery("B_日別実働時間F", apstrYMD_From, apstrYMD_To, _
	                                                       apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
	                                                       9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
	xSql = xSql & "         WHERE 年月日 >= '" & apstrYMD_From & "'"
	xSql = xSql & "           AND 年月日 <= '" & apstrYMD_To & "'"
	xSql = xSql & "         GROUP BY 企業CD "
	xSql = xSql & "                , 店舗CD "
	xSql = xSql & "             ) AS 実績労働時間F "
	xSql = xSql & "     ON M_店舗.企業CD = 実績労働時間F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 実績労働時間F.店舗CD "
	'--JOIN (仕入F)----------------------------------------
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "        SELECT S_仕入伝票HF.企業CD "
	xSql = xSql & "             , S_仕入伝票HF.店舗CD "
	If Cstr(apintKingakuKbn) = "0" Then
	'本部金額表示
		If Cstr(apintUriage) = "1" Or Cstr(apintUriage) = "3" Then
			'純売上(税込)・総売上(税込)を選択した場合【税込金額】
			xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*(S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額)"
			xSql = xSql & "                                               ELSE (S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額)"
			xSql = xSql & "           END) AS 店舗伝票合計金額"
		Else
			'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
			xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*S_仕入伝票HF.伝票合計金額"
			xSql = xSql & "                                               ELSE S_仕入伝票HF.伝票合計金額"
			xSql = xSql & "           END) AS 店舗伝票合計金額"
		End If
	Else
	'店舗金額表示
		If Cstr(apintUriage) = "1" Or Cstr(apintUriage) = "3" Then
			'純売上(税込)・総売上(税込)を選択した場合【税込金額】
			xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*(S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額)"
			xSql = xSql & "                                               ELSE (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額)"
			xSql = xSql & "           END) AS 店舗伝票合計金額"
		Else
			'純売上(税抜)・総売上(税抜)を選択した場合【税抜金額】
			xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*S_仕入伝票HF.店舗伝票合計金額"
			xSql = xSql & "                                               ELSE S_仕入伝票HF.店舗伝票合計金額"
			xSql = xSql & "           END) AS 店舗伝票合計金額"
		End If
	End If
	xSql = xSql & "          FROM "
	xSql = xSql &                 cfGetJissekiDataSubQuery("S_仕入伝票HF", apstrYMD_From, apstrYMD_To, _
	                                                       apintFcKbn, aplngKigyoCd, apstrSvrUserId, _
	                                                       9, apstrTaisyoKigyoCd, apstrSelTenpo, "", False)
	xSql = xSql & "         INNER JOIN M_科目 "
	xSql = xSql & "            ON S_仕入伝票HF.企業CD = M_科目.企業CD "
	xSql = xSql & "           AND S_仕入伝票HF.科目CD = M_科目.科目CD "
	xSql = xSql & "         WHERE S_仕入伝票HF.精算仕入日 >= '" & apstrYMD_From & "'"
	xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <= '" & apstrYMD_To & "'"
	If Cint(apintKeihi) = 0 Then
	xSql = xSql & "           AND M_科目.経費区分 <> 1 "
	End If
	xSql = xSql & "         GROUP BY S_仕入伝票HF.企業CD "
	xSql = xSql & "                , S_仕入伝票HF.店舗CD "
	xSql = xSql & "             ) AS 仕入F "
	xSql = xSql & "     ON M_店舗.企業CD = 仕入F.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = 仕入F.店舗CD "
	'--JOIN (M_地区 or M_業態)-----------------------------
	If apintSort = 1 Then
		xSql = xSql & "   LEFT JOIN M_地区 "
		xSql = xSql & "     ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "    AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf apintSort = 2 Then
		xSql = xSql & "   LEFT JOIN M_業態 "
		xSql = xSql & "     ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "    AND M_店舗.業態CD = M_業態.業態CD"
	Else
		xSql = xSql & "   LEFT JOIN M_企業 WM_FCｵｰﾅｰ企業 "
		xSql = xSql & "     ON M_店舗.FCｵｰﾅｰ企業CD = WM_FCｵｰﾅｰ企業.企業CD "
	End If
	'--JOIN (帳票設定)-------------------------------------
	xSql = xSql & xJoinSql
	'--WHERE句(閉店していない店舗+閉店店舗で実績があるものを取得)--------------
	xSql = xSql & "  WHERE (CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(VARCHAR(10),current_timestamp,111) "
	xSql = xSql & "              THEN 1 ELSE 0 END = 0 "
	xSql = xSql & "        OR "
	xSql = xSql & "        (    CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(VARCHAR(10),current_timestamp,111) "
	xSql = xSql & "                  THEN 1 ELSE 0 END = 1 "
	xSql = xSql & "         AND (実績F.客数 <> 0 OR 実績F.金額 <> 0 OR 前年実績F.客数 <> 0 OR 前年実績F.金額 <> 0))) "
	'ORDER句
	xSql = xSql & "	 ORDER BY"
	If apintSort = 1 Then
		xSql = xSql & " 地区CD "
	ElseIf apintSort = 2 Then
		xSql = xSql & " 業態CD "
	Else
		xSql = xSql & " CASE WHEN M_店舗.真FC区分 = 0 "
		xSql = xSql & "      THEN 0 "
		xSql = xSql & "      ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 "
		xSql = xSql & "                THEN M_店舗.FCｵｰﾅｰ企業CD "
		xSql = xSql & "                ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 "
		xSql = xSql & "                          THEN 0 "
		xSql = xSql & "                          ELSE 999999997 "
		xSql = xSql & "                     END "
		xSql = xSql & "           END "
		xSql = xSql & "   END "
	End If
	xSql = xSql & "   , 店舗CD "

	'SQL実行
	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	If xCnt <> 0 Then
		'INSERT対象が1件以上ある場合、ﾃﾞｰﾀ存在ﾌﾗｸﾞを更新
		apDataExist = True
	End If


	'★★地区業態計・総合計を登録★★
	Dim xTourokuIdx
	xTourokuIdx = 1
	If apintSort = 3 Then
		'FC合計を登録するためインデックス追加
		xTourokuIdx = 2
	End If
    If apintFcKbn = 3 and apintSumKigyo = 0 Then
		'SVRログイン時に企業計を表示しない場合はレコードを作成しない
		xTourokuIdx = 0
    End If
	For xIdx = 0 To xTourokuIdx
		xSql = "INSERT INTO SVA_店舗別日次予実表( "
		xSql = xSql & "  SESSIONID "
		xSql = xSql & " ,作成日時 "
		xSql = xSql & " ,企業CD "
		xSql = xSql & " ,企業略称 "
		xSql = xSql & " ,企業CDL "
		xSql = xSql & " ,企業名称L "
		xSql = xSql & " ,店舗CD "
		xSql = xSql & " ,店舗名称 "
		xSql = xSql & " ,企業名称R "
		xSql = xSql & " ,地区業態CD "
		xSql = xSql & " ,地区業態名称 "
		xSql = xSql & " ,週計ﾌﾗｸﾞ "
		xSql = xSql & " ,月計ﾌﾗｸﾞ "
		xSql = xSql & " ,売上日 "
		xSql = xSql & " ,表示日付 "
		xSql = xSql & " ,週CD "
		xSql = xSql & " ,週番号 "
		xSql = xSql & " ,曜日 "
		xSql = xSql & " ,天候 "
		xSql = xSql & " ,予算金額 "
		xSql = xSql & " ,実績金額 "
		xSql = xSql & " ,前年売上日 "
		xSql = xSql & " ,前年実績金額 "
		xSql = xSql & " ,売上予算比 "
		xSql = xSql & " ,売上前年比 "
		xSql = xSql & " ,予算社員労働時間 "
		xSql = xSql & " ,予算PA労働時間 "
		xSql = xSql & " ,予算労働時間日計 "
		xSql = xSql & " ,実績社員労働時間 "
		xSql = xSql & " ,実績PA労働時間 "
		xSql = xSql & " ,実績労働時間日計 "
		xSql = xSql & " ,時間差異"
		xSql = xSql & " ,予算人時売上高日計"
		xSql = xSql & " ,実績人時売上高日計"
		xSql = xSql & " ,人時差異 "
		xSql = xSql & " ,仕入金額 "
		xSql = xSql & " ,仕入率 "
		xSql = xSql & " ,予算客数 "
		xSql = xSql & " ,予算客単価 "
		xSql = xSql & " ,実績客数 "
		xSql = xSql & " ,実績客単価 "
		xSql = xSql & " ,前年実績客数 "
		xSql = xSql & " ,前年実績客単価 "
		xSql = xSql & " ,対象日 "
		xSql = xSql & " ,開始日 "
		xSql = xSql & " ,終了日 "
		xSql = xSql & " ) "
		xSql = xSql & " SELECT "
		xSql = xSql & "  SESSIONID "
		xSql = xSql & " ,作成日時 "
		xSql = xSql & " ,企業CD "
		xSql = xSql & " ,企業略称 "
		xSql = xSql & " ,企業CDL "
		xSql = xSql & " ,企業名称L "
		xSql = xSql & " ,99999 AS 店舗CD "
		xSql = xSql & " ,'' AS 店舗名称 "
		xSql = xSql & " ,企業名称R "
		If xIdx = 0 Then
			'地区業態計
			xSql = xSql & " ,地区業態CD "
			xSql = xSql & " ,地区業態名称 "
		ElseIf xIdx = 1 Then
		    If apintFcKbn = 3 Then
			    '企業計
			    xSql = xSql & " ,999999996 AS 地区業態CD "
			    xSql = xSql & " ,企業略称 AS 地区業態名称 "
		    Else
			    '総合計
			    xSql = xSql & " ,999999999 AS 地区業態CD "
			    xSql = xSql & " ,'' AS 地区業態名称 "
			End If
		Else
		    'FC合計
		    xSql = xSql & " ,999999998 AS 地区業態CD "
		    xSql = xSql & " ,'ＦＣ店' AS 地区業態名称 "
		End If
		xSql = xSql & " ,0 AS 週計ﾌﾗｸﾞ "
		xSql = xSql & " ,0 AS 月計ﾌﾗｸﾞ "
		xSql = xSql & " ,'' AS 売上日 "
		xSql = xSql & " ,'' AS 表示日付 "
		xSql = xSql & " ,0 AS 週CD "
		xSql = xSql & " ,0 AS 週番号 "
		xSql = xSql & " ,0 AS 曜日 "
		xSql = xSql & " ,0 AS 天候 "
		xSql = xSql & " ,SUM(ISNULL(予算金額,0)) AS 予算金額 "
		xSql = xSql & " ,SUM(ISNULL(実績金額,0)) AS 実績金額 "
		xSql = xSql & " ,'' AS 前年売上日 "
		xSql = xSql & " ,SUM(ISNULL(前年実績金額,0)) AS 前年実績金額 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算金額,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE SUM(ISNULL(実績金額,0))/SUM(ISNULL(予算金額,0))*100 "
		xSql = xSql & "  END AS 売上予算比 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(前年実績金額,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE SUM(ISNULL(実績金額,0))/SUM(ISNULL(前年実績金額,0))*100 "
		xSql = xSql & "  END AS 売上前年比 "
		xSql = xSql & " ,SUM(ISNULL(予算社員労働時間,0)) AS 予算社員労働時間 "
		xSql = xSql & " ,SUM(ISNULL(予算PA労働時間,0)) AS 予算PA労働時間 "
		xSql = xSql & " ,SUM(ISNULL(予算労働時間日計,0)) AS 予算労働時間日計 "
		xSql = xSql & " ,SUM(ISNULL(実績社員労働時間,0)) AS 実績社員労働時間 "
		xSql = xSql & " ,SUM(ISNULL(実績PA労働時間,0)) AS 実績PA労働時間 "
		xSql = xSql & " ,SUM(ISNULL(実績労働時間日計,0)) AS 実績労働時間日計 "
		xSql = xSql & " ,SUM(ISNULL(実績労働時間日計,0)) - SUM(ISNULL(予算労働時間日計,0)) AS 時間差異"
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算労働時間日計,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE ROUND(SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算労働時間日計,0)),0) "
		xSql = xSql & "  END AS 予算人時売上高日計 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績労働時間日計,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE ROUND(SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績労働時間日計,0)),0) "
		xSql = xSql & "  END AS 実績人時売上高日計 "
		xSql = xSql & " ,(CASE WHEN SUM(ISNULL(実績労働時間日計,0)) = 0 "
		xSql = xSql & "        THEN 0 "
		xSql = xSql & "        ELSE ROUND(SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績労働時間日計,0)),0) "
		xSql = xSql & "   END "
		xSql = xSql & "   - "
		xSql = xSql & "   CASE WHEN SUM(ISNULL(予算労働時間日計,0)) = 0 "
		xSql = xSql & "        THEN 0 "
		xSql = xSql & "        ELSE ROUND(SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算労働時間日計,0)),0) "
		xSql = xSql & "   END ) AS 人時差異 "
		xSql = xSql & " ,SUM(ISNULL(仕入金額,0)) AS 仕入金額 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績金額,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE SUM(ISNULL(仕入金額,0))/SUM(ISNULL(実績金額,0))*100 "
		xSql = xSql & "  END AS 仕入率 "
		xSql = xSql & " ,SUM(ISNULL(予算客数,0)) AS 予算客数 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算客数,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE ROUND( SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算客数,0)), 0 ) "
		xSql = xSql & "  END AS 予算客単価 "
		xSql = xSql & " ,SUM(ISNULL(実績客数,0)) AS 実績客数 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績客数,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE ROUND( SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績客数,0)), 0 ) "
		xSql = xSql & "  END AS 実績客単価 "
		xSql = xSql & " ,SUM(ISNULL(前年実績客数,0)) AS 前年実績客数 "
		xSql = xSql & " ,CASE WHEN SUM(ISNULL(前年実績客数,0)) = 0 "
		xSql = xSql & "       THEN 0 "
		xSql = xSql & "       ELSE ROUND( SUM(ISNULL(前年実績金額,0))/SUM(ISNULL(前年実績客数,0)), 0 ) "
		xSql = xSql & "  END AS 前年実績客単価 "
		xSql = xSql & " ,対象日 "
		xSql = xSql & " ,開始日 "
		xSql = xSql & " ,終了日 "
		xSql = xSql & "   FROM SVA_店舗別日次予実表 "
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID  & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "    AND 企業CD = " & apstrTaisyoKigyoCd
		If xIdx = 1 Then
			'総合計(SVRログイン時は企業計)
			xSql = xSql & " AND 店舗CD = 99999 "
		ElseIf xIdx = 2 Then
			'FC合計
			xSql = xSql & " AND 店舗CD <> 99999 "
			xSql = xSql & " AND 地区業態CD <> 0 "
		End If
		xSql = xSql & "  GROUP BY SESSIONID "
		xSql = xSql & "         , 作成日時 "
		xSql = xSql & "         , 企業CD "
		xSql = xSql & "         , 企業略称 "
		xSql = xSql & "         , 企業CDL "
		xSql = xSql & "         , 企業名称L "
		xSql = xSql & "         , 企業名称R "
		If xIdx = 0 Then
			'地区業態計
			xSql = xSql & "         , 地区業態CD "
			xSql = xSql & "         , 地区業態名称 "
		End If
		xSql = xSql & "         , 対象日 "
		xSql = xSql & "         , 開始日 "
		xSql = xSql & "         , 終了日 "
		'SQL実行
		objConn.EXECUTE xSql, xCnt
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertNichiji(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
	Next

	afInsertNichiji = True
	
End Function
%>

<%
Function afInsertNichijiTotal()
'************************************************************************
'*  関数名　　　: Function afInsertNichijiTotal()
'*  機能概要　　: パターン2(日時予実表)のﾜｰｸ登録処理(総合計)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 15.1.5  新規作成  by 内田
'************************************************************************
Dim xSql 	'SQL文
Dim xCnt	'実行件数

    afInsertNichijiTotal = False

	xSql = "INSERT INTO SVA_店舗別日次予実表( "
	xSql = xSql & "  SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,企業略称 "
	xSql = xSql & " ,企業CDL "
	xSql = xSql & " ,企業名称L "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名称 "
	xSql = xSql & " ,企業名称R "
	xSql = xSql & " ,地区業態CD "
	xSql = xSql & " ,地区業態名称 "
	xSql = xSql & " ,週計ﾌﾗｸﾞ "
	xSql = xSql & " ,月計ﾌﾗｸﾞ "
	xSql = xSql & " ,売上日 "
	xSql = xSql & " ,表示日付 "
	xSql = xSql & " ,週CD "
	xSql = xSql & " ,週番号 "
	xSql = xSql & " ,曜日 "
	xSql = xSql & " ,天候 "
	xSql = xSql & " ,予算金額 "
	xSql = xSql & " ,実績金額 "
	xSql = xSql & " ,前年売上日 "
	xSql = xSql & " ,前年実績金額 "
	xSql = xSql & " ,売上予算比 "
	xSql = xSql & " ,売上前年比 "
	xSql = xSql & " ,予算社員労働時間 "
	xSql = xSql & " ,予算PA労働時間 "
	xSql = xSql & " ,予算労働時間日計 "
	xSql = xSql & " ,実績社員労働時間 "
	xSql = xSql & " ,実績PA労働時間 "
	xSql = xSql & " ,実績労働時間日計 "
	xSql = xSql & " ,時間差異"
	xSql = xSql & " ,予算人時売上高日計"
	xSql = xSql & " ,実績人時売上高日計"
	xSql = xSql & " ,人時差異 "
	xSql = xSql & " ,仕入金額 "
	xSql = xSql & " ,仕入率 "
	xSql = xSql & " ,予算客数 "
	xSql = xSql & " ,予算客単価 "
	xSql = xSql & " ,実績客数 "
	xSql = xSql & " ,実績客単価 "
	xSql = xSql & " ,前年実績客数 "
	xSql = xSql & " ,前年実績客単価 "
	xSql = xSql & " ,対象日 "
	xSql = xSql & " ,開始日 "
	xSql = xSql & " ,終了日 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT "
	xSql = xSql & "  SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,999999999 AS 企業CD "
	xSql = xSql & " ,'' AS 企業略称 "
	xSql = xSql & " ,企業CDL "
	xSql = xSql & " ,企業名称L "
	xSql = xSql & " ,99999 AS 店舗CD "
	xSql = xSql & " ,'' AS 店舗名称 "
	xSql = xSql & " ,企業名称R "
    xSql = xSql & " ,999999999 AS 地区業態CD "
    xSql = xSql & " ,'' AS 地区業態名称 "
	xSql = xSql & " ,0 AS 週計ﾌﾗｸﾞ "
	xSql = xSql & " ,0 AS 月計ﾌﾗｸﾞ "
	xSql = xSql & " ,'' AS 売上日 "
	xSql = xSql & " ,'' AS 表示日付 "
	xSql = xSql & " ,0 AS 週CD "
	xSql = xSql & " ,0 AS 週番号 "
	xSql = xSql & " ,0 AS 曜日 "
	xSql = xSql & " ,0 AS 天候 "
	xSql = xSql & " ,SUM(ISNULL(予算金額,0)) AS 予算金額 "
	xSql = xSql & " ,SUM(ISNULL(実績金額,0)) AS 実績金額 "
	xSql = xSql & " ,'' AS 前年売上日 "
	xSql = xSql & " ,SUM(ISNULL(前年実績金額,0)) AS 前年実績金額 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算金額,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE SUM(ISNULL(実績金額,0))/SUM(ISNULL(予算金額,0))*100 "
	xSql = xSql & "  END AS 売上予算比 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(前年実績金額,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE SUM(ISNULL(実績金額,0))/SUM(ISNULL(前年実績金額,0))*100 "
	xSql = xSql & "  END AS 売上前年比 "
	xSql = xSql & " ,SUM(ISNULL(予算社員労働時間,0)) AS 予算社員労働時間 "
	xSql = xSql & " ,SUM(ISNULL(予算PA労働時間,0)) AS 予算PA労働時間 "
	xSql = xSql & " ,SUM(ISNULL(予算労働時間日計,0)) AS 予算労働時間日計 "
	xSql = xSql & " ,SUM(ISNULL(実績社員労働時間,0)) AS 実績社員労働時間 "
	xSql = xSql & " ,SUM(ISNULL(実績PA労働時間,0)) AS 実績PA労働時間 "
	xSql = xSql & " ,SUM(ISNULL(実績労働時間日計,0)) AS 実績労働時間日計 "
	xSql = xSql & " ,SUM(ISNULL(実績労働時間日計,0)) - SUM(ISNULL(予算労働時間日計,0)) AS 時間差異"
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算労働時間日計,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND(SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算労働時間日計,0)),0) "
	xSql = xSql & "  END AS 予算人時売上高日計 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績労働時間日計,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND(SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績労働時間日計,0)),0) "
	xSql = xSql & "  END AS 実績人時売上高日計 "
	xSql = xSql & " ,(CASE WHEN SUM(ISNULL(実績労働時間日計,0)) = 0 "
	xSql = xSql & "        THEN 0 "
	xSql = xSql & "        ELSE ROUND(SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績労働時間日計,0)),0) "
	xSql = xSql & "   END "
	xSql = xSql & "   - "
	xSql = xSql & "   CASE WHEN SUM(ISNULL(予算労働時間日計,0)) = 0 "
	xSql = xSql & "        THEN 0 "
	xSql = xSql & "        ELSE ROUND(SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算労働時間日計,0)),0) "
	xSql = xSql & "   END ) AS 人時差異 "
	xSql = xSql & " ,SUM(ISNULL(仕入金額,0)) AS 仕入金額 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績金額,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE SUM(ISNULL(仕入金額,0))/SUM(ISNULL(実績金額,0))*100 "
	xSql = xSql & "  END AS 仕入率 "
	xSql = xSql & " ,SUM(ISNULL(予算客数,0)) AS 予算客数 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(予算客数,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND( SUM(ISNULL(予算金額,0))/SUM(ISNULL(予算客数,0)), 0 ) "
	xSql = xSql & "  END AS 予算客単価 "
	xSql = xSql & " ,SUM(ISNULL(実績客数,0)) AS 実績客数 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(実績客数,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND( SUM(ISNULL(実績金額,0))/SUM(ISNULL(実績客数,0)), 0 ) "
	xSql = xSql & "  END AS 実績客単価 "
	xSql = xSql & " ,SUM(ISNULL(前年実績客数,0)) AS 前年実績客数 "
	xSql = xSql & " ,CASE WHEN SUM(ISNULL(前年実績客数,0)) = 0 "
	xSql = xSql & "       THEN 0 "
	xSql = xSql & "       ELSE ROUND( SUM(ISNULL(前年実績金額,0))/SUM(ISNULL(前年実績客数,0)), 0 ) "
	xSql = xSql & "  END AS 前年実績客単価 "
	xSql = xSql & " ,対象日 "
	xSql = xSql & " ,開始日 "
	xSql = xSql & " ,終了日 "
	xSql = xSql & "   FROM SVA_店舗別日次予実表 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID  & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "    AND 店舗CD <> 99999 "
	xSql = xSql & "  GROUP BY SESSIONID "
	xSql = xSql & "         , 作成日時 "
	xSql = xSql & "         , 企業CDL "
	xSql = xSql & "         , 企業名称L "
	xSql = xSql & "         , 企業名称R "
	xSql = xSql & "         , 対象日 "
	xSql = xSql & "         , 開始日 "
	xSql = xSql & "         , 終了日 "
	
	'SQL実行
	objConn.EXECUTE xSql, xCnt
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afInsertNichijiTotal(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

    afInsertNichijiTotal = True

End Function
%>

<%
Function afReportHTML_Pattern1()
'************************************************************************
'*  関数名　　: Function afReportHTML_Pattern1() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xDispJyoken
	
On Error Resume Next
	
	afReportHTML_Pattern1 = False
	
	'表示条件設定
	If Cint(apintUriage) = 1 Then
		xDispJyoken = "(純売上(税込)表示)"
	ElseIf CInt(apintUriage) = 2 Then
		xDispJyoken ="(純売上(税抜)表示)"
	ElseIf CInt(apintUriage) = 3 Then
		xDispJyoken = "(総売上(税込)表示)"
	Else
		xDispJyoken = "(総売上(税抜)表示)"
	End If

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	If CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2 Then
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"
	End If
	xSql = xSql & "     , '" & xDispJyoken & "' AS 表示条件"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('000000000' + CONVERT(Varchar,SortCD), 9) AS 企業SortCD"
	xSql = xSql & "  FROM SVA_店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID& "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	'SVR以外、かつWk未作成時は企業CDを含める
	If apintFcKbn <> 3 and CInt(apintAddJyoken) = 1 Then
		xSql = xSql & "   AND 企業CD = " & apMeisaiKigyoCd
	End If
	xSql = xSql & " ORDER BY"
	Select Case CInt(apintFcKbn)
		'ｻﾞｰ・SVR時は自企業優先
		Case "2", "3"
			xSql = xSql & " CASE WHEN SVA_店舗別予算実績表.企業CD = " & aplngKigyoCd & " THEN 0 ELSE SVA_店舗別予算実績表.企業CD END "
		Case Else
			xSql = xSql & " SVA_店舗別予算実績表.企業CD "
	End Select
	xSql = xSql & " ,SVA_店舗別予算実績表.SortCD,SVA_店舗別予算実績表.店舗CD"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(err.number, "afReportHTML_Pattern1(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(SQL_NG)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar230.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	Select Case apintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "地区別"
		Case 2
			xobjSvf.AddItemAssign "順番名", "業態別"
		Case 3
			xobjSvf.AddItemAssign "順番名", "直営／ＦＣ別"
	End Select
	xobjSvf.AddItemAssign "表示順", CStr(apintSort)
	xobjSvf.AddItemAssign "企業計表示ﾌﾗｸﾞ", CStr(apintSumKigyo)
	xobjSvf.AddItemAssign "総合計表示ﾌﾗｸﾞ", CStr(apintTotal)

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSakuseiDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(ｴﾗｰﾒｯｾｰｼﾞ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示 %>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar230/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
		//-->
		</script>
<%	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML_Pattern1 = True
End Function
%>

<%
Function afReportHTML_Pattern2()
'************************************************************************
'*  関数名　　: Function afReportHTML_Pattern2()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.1.23 新規作成 by 神田
'************************************************************************
Dim fName
Dim bRunSuccess
Dim iWhichRpt
Dim xSql
Dim xobjSvf		'帳票エンジン


On Error Resume Next

	afReportHTML_Pattern2 = False

	'帳票データ抽出用SQL
	xSql = "SELECT * "
	If CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2 Then
		'FCｼﾞｰ・ｻﾞｰの場合
		xSql = xSql & " , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"
	Else
		xSql = xSql & " , 0 AS 改ページキー"
	End If
	xSql = xSql & " , 地区業態名称 AS 小計地区業態名称 "
	xSql = xSql & "  FROM SVA_店舗別日次予実表 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "
	'SVR以外、かつWk未作成時は企業CDを含める
	If apintFcKbn <> 3 And CInt(apintAddJyoken) = 1 Then
		xSql = xSql & "   AND 企業CD = " & apMeisaiKigyoCd
	End If
	xSql = xSql & " ORDER BY "
	Select Case CInt(apintFcKbn)
		Case "2", "3"
		'ｻﾞｰ・SVR時は自企業優先
			xSql = xSql & "   CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END "
		Case Else
			xSql = xSql & "   企業CD "
	End Select
	xSql = xSql & "        , 地区業態CD "
	xSql = xSql & "        , 店舗CD "	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(err.number, "afReportHTML_Pattern2(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			Call asErrorHTML(SQL_NG)
			Exit Function
	End Select


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar230_2.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Select Case Cstr(apintUriage)
		Case "1"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税込)表示)"
		Case "2"
			xobjSvf.AddItemAssign "表示金額", "(純売上(税抜)表示)"
		Case "3"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税込)表示)"
		Case "4"
			xobjSvf.AddItemAssign "表示金額", "(総売上(税抜)表示)"
	End Select
	Select Case apintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "地区別"
		Case 2
			xobjSvf.AddItemAssign "順番名", "業態別"
		Case 3
			xobjSvf.AddItemAssign "順番名", "直営／ＦＣ別"
	End Select
	Select Case apintJyoken
		Case 1,2
			apstrHeaderZ = " "
		Case 3
			apstrHeaderZ = Replace(apstrHeaderZ,"  ","")
	End Select
	xobjSvf.AddItemAssign "前年実績対象日", apstrHeaderZ
	xobjSvf.AddItemAssign "企業計表示ﾌﾗｸﾞ", CStr(apintSumKigyo)
	xobjSvf.AddItemAssign "総合計表示ﾌﾗｸﾞ", CStr(apintTotal)

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSakuseiDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(ｴﾗｰﾒｯｾｰｼﾞ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示 %>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar230/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
		//-->
		</script>
<%	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML_Pattern2 = True
End Function
%>

<%
Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xlngGraphDataCnt
	Dim xarrGraphDataTbl()
	Dim xDispJyoken
	
On Error Resume Next
	
	afGraphHTML = False
	
	'表示条件設定
	If Cint(apintUriage) = 1 Then
		xDispJyoken = "純売上(税込)"
	ElseIf CInt(apintUriage) = 2 Then
		xDispJyoken ="純売上(税抜)"
	ElseIf CInt(apintUriage) = 3 Then
		xDispJyoken = "総売上(税込)"
	Else
		xDispJyoken = "総売上(税抜)"
	End If
	
	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , (SELECT MAX(DATALENGTH(CONVERT(VARCHAR,店舗名称))) FROM SVA_店舗別予算実績表) AS 店舗名称最大バイト数"
	xSql = xSql & "     ,'" & xDispJyoken & "' AS 表示条件 "
	xSql = xSql & "  FROM SVA_G店舗別予算実績表"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "	  改頁区分"

	Select Case CInt(apintFcKbn)
		'ｻﾞｰ・SVR時は自企業優先
		Case "2", "3"
			xSql = xSql & " ,CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END "
		Case Else
			xSql = xSql & " ,企業CD "
	End Select
	
	xSql = xSql & ",SortCD,店舗CD"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngGraphDataCnt, xarrGraphDataTbl, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGraphHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'店舗名称のバイト数によって使用するグラフを変更する
	If xarrGraphDataTbl(12,0) > 20 Then
		'レイアウトファイル名
		xobjSvf.pLayoutFileName = "tar230g_1.xml"
	ELSE
		'レイアウトファイル名
		xobjSvf.pLayoutFileName = "tar230g_2.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSakuseiDate)
	End If
	
	'----------------------------------------------
	'画面出力準備(ｴﾗｰﾒｯｾｰｼﾞ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示 %>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar230/pop_pdf.asp?hidPdfName=<%=fName%>&outPutKind=1','',jOption)
		//-->
		</script>
<%	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afGraphHTML = True
End Function
%>

<%
Function afGetKigyoData()
'************************************************************************
'*  関数名　　: Function afGetKigyoData() 
'*  機能概要　: 明細ｾﾚｸﾄﾎﾞｯｸｽ内容取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetKigyoData = False

	'SVA_店舗別予算実績表より、実績のある企業のデータを取得する
	xSql = ""
	xSql = xSql & " SELECT SVA.企業CD, M_企業.企業略称 "
	If apintOutputPattern = 1 Then
		'パターン1
		xSql = xSql & "   FROM SVA_店舗別予算実績表 SVA "
	Else
		'パターン2
		xSql = xSql & "   FROM SVA_店舗別日次予実表 SVA "
	End If
	xSql = xSql & "   LEFT JOIN M_企業 "
	xSql = xSql & "     ON M_企業.企業CD = SVA.企業CD "
	xSql = xSql & "  WHERE SVA.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND SVA.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY SVA.企業CD, M_企業.企業略称 "
	xSql = xSql & " ORDER BY "
	Select Case CInt(apintFcKbn)
		'ｻﾞｰ・SVR時は自企業優先
		Case "2", "3"
			xSql = xSql & " CASE WHEN SVA.企業CD = " & aplngKigyoCd & " THEN 0 ELSE SVA.企業CD END "
		Case Else
			xSql = xSql & " SVA.企業CD "
	End Select
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrMeisaiSelKigyoData,False)
	Select Case xResult
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)	
		Exit Function	
	Case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)	
		Exit Function
	End Select
	
	If CStr(apMeisaiKigyoCd) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apMeisaiKigyoCd = Right("00000000" & apstrMeisaiSelKigyoData(0,0), 8)
	End If

	afGetKigyoData = True
	
End Function
%>

<%
Function afPreKensaku()
'************************************************************************
'*  関数名　　: function afPreKensaku() 
'*  機能概要　: SQL文作成(検索時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xTblNm
	
	'表示切替日の取得ﾃｰﾌﾞﾙを設定
	Select Case CInt(apintFcKbn)
	Case 0 '本部・店舗
		xTblNm = "MT_店舗選択表示"
	Case 1 'ｼﾞｰ
		xTblNm = "MT_店舗選択表示_See"
	Case 2 'ｻﾞｰ
		xTblNm = "MT_店舗選択表示_Sor"
	Case 3 'SVR
		xTblNm = "MT_店舗選択表示_Svr"
	End Select
	

	If apintOutputPattern = 1 Then
		'パターン1
		'SVA_店舗別予算実績表より明細表示用にﾃﾞｰﾀを取得する
		xSql =		  " SELECT"
		xSql = xSql & "   A.店舗CD "
		xSql = xSql & " , A.店舗名称 "
		xSql = xSql & " , A.集計ﾌﾗｸﾞ "
		xSql = xSql & " , A.Sortcd "
		xSql = xSql & " , A.sortNM "
		xSql = xSql & " , A.予算客数 "
		xSql = xSql & " , A.予算金額 "
		xSql = xSql & " , A.予算客単価 "
		xSql = xSql & " , A.実績客数 "
		xSql = xSql & " , A.実績金額 "
		xSql = xSql & " , A.実績客単価 "
		xSql = xSql & " , A.前年客数 "
		xSql = xSql & " , A.前年金額 "
		xSql = xSql & " , A.前年客単価 "
		xSql = xSql & " , A.企業CD "
		xSql = xSql & " , CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(VARCHAR(10),current_timestamp,111) "
		xSql = xSql & "        THEN 1 ELSE 0 END "
		xSql = xSql & " , RIGHT('0000000' + CONVERT(VARCHAR,A.企業CD),8)+RIGHT('0000' + CONVERT(VARCHAR,A.店舗CD),4) "
		xSql = xSql & " , A.企業略称 "
		xSql = xSql & " FROM SVA_店舗別予算実績表 A "
	Else
		'パターン2
		'SVA_店舗別日次予実表より明細表示用にﾃﾞｰﾀを取得する
		xSql =		  " SELECT"
		xSql = xSql & "   A.店舗CD "
		xSql = xSql & " , A.店舗名称 "
		xSql = xSql & " , 0 AS 集計ﾌﾗｸﾞ "
		xSql = xSql & " , A.地区業態CD AS Sortcd "
		xSql = xSql & " , A.地区業態名称 AS sortNM "
		xSql = xSql & " , A.予算客数 "
		xSql = xSql & " , A.予算金額 "
		xSql = xSql & " , A.予算客単価 "
		xSql = xSql & " , A.実績客数 "
		xSql = xSql & " , A.実績金額 "
		xSql = xSql & " , A.実績客単価 "
		xSql = xSql & " , A.前年実績客数 "
		xSql = xSql & " , A.前年実績金額 "
		xSql = xSql & " , A.前年実績客単価 "
		xSql = xSql & " , A.企業CD "
		xSql = xSql & " , CASE WHEN ISNULL(WK_閉店店舗.表示切替日, 0) < CONVERT(VARCHAR(10),current_timestamp,111) "
		xSql = xSql & "        THEN 1 ELSE 0 END "
		xSql = xSql & " , RIGHT('0000000' + CONVERT(VARCHAR,A.企業CD),8)+RIGHT('0000' + CONVERT(VARCHAR,A.店舗CD),4) "
		xSql = xSql & " , A.企業略称 "

		xSql = xSql & " , A.売上予算比 "
		xSql = xSql & " , A.売上前年比 "
		xSql = xSql & " , A.予算社員労働時間 "
		xSql = xSql & " , A.予算PA労働時間 "
		xSql = xSql & " , A.予算労働時間日計 "
		xSql = xSql & " , A.実績社員労働時間 "
		xSql = xSql & " , A.実績PA労働時間 "
		xSql = xSql & " , A.実績労働時間日計 "
		xSql = xSql & " , A.時間差異 "
		xSql = xSql & " , A.予算人時売上高日計 "
		xSql = xSql & " , A.実績人時売上高日計 "
		xSql = xSql & " , A.人時差異 "
		xSql = xSql & " , A.仕入金額 "
		xSql = xSql & " , A.仕入率 "
		xSql = xSql & " FROM SVA_店舗別日次予実表 A "
	End If
	
	'閉店店舗ﾘﾝｸ非表示対応
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "  SELECT 表示切替日, 表示企業CD, 表示店舗CD FROM " & xTblNm & " WK_店舗"
	xSql = xSql & "   INNER JOIN ("
	xSql = xSql &           cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyo, apstrSelTenpo)
	xSql = xSql & "        ) WK_選択店舗 "
	xSql = xSql & "      ON WK_店舗.表示企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "     AND WK_店舗.表示店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "   WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	If apintFcKbn = 3 Then
		'SVRの場合、ﾕｰｻﾞﾛｸﾞｲﾝIDも条件に
		xSql = xSql & "     AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "'"
	End If
	xSql = xSql & " ) WK_閉店店舗 "
	xSql = xSql & "   ON A.企業CD = WK_閉店店舗.表示企業CD "
	xSql = xSql & "  AND A.店舗CD = WK_閉店店舗.表示店舗CD "
	'WHERE句
	xSql = xSql & " WHERE A.SESSIONID = '" & apstrSessionID& "'"
	xSql = xSql & "   AND A.作成日時 = '" & apstrSysDate & "'"
	'SVRの場合、企業CDを含めない
	If apintFcKbn <> 3 Then
		xSql = xSql & "   AND A.企業CD = " & apMeisaiKigyoCd
	End If
	'ORDER句
	xSql = xSql & " ORDER BY "
	Select Case CInt(apintFcKbn)
		'ｻﾞｰ・SVR時は自企業優先
		Case "2", "3"
			xSql = xSql & " CASE WHEN A.企業CD = " & aplngKigyoCd & " THEN 0 ELSE A.企業CD END"
		Case Else
			xSql = xSql & " A.企業CD"
	End Select
	If apintOutputPattern = 1 Then
		'パターン1
		xSql = xSql & " , A.sortcd "
		xSql = xSql & " , A.集計ﾌﾗｸﾞ "
	Else
		'パターン2
		xSql = xSql & " , A.地区業態CD "
	End If
	xSql = xSql & " , A.店舗CD "
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xCnt,apstrTblData,False)
	Select Case xResult
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afPreKensaku(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
		'明細取得でﾃﾞｰﾀなし時、検索情報部を表示する
		Call asMakeKensakuInfoHTML(SQL_DATA_NONE)
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End Select

	afPreKensaku = True
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: xErr:エラーコード
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'************************************************************************	
Dim xSort
Dim xDispJyoken
Dim xSelectIdx
Dim xVal
Dim xDispNm
Dim xBackBtnDisp
Dim xNextBtnDisp
Dim xBtnTblDisp
Dim xHeader
Dim xZennenHeader
Dim xIdx
Dim xSeeSarFlg		'ｼﾞｰまたはｻﾞｰﾛｸﾞｲﾝ時、True
	
	xSeeSarFlg = False
	If apintFcKbn = 1 or apintFcKbn = 2 Then
		xSeeSarFlg = True
	End If
	
	'表示順表示設定
	If CInt(apintSort) = 1 Then
		xSort = "地区別"
	ElseIf CInt(apintSort) = 2 Then
		xSort = "業態別"
	Else
		xSort = "直営／ＦＣ別"
	End If
	
	'表示条件設定
	If Cint(apintUriage) = 1 Then
		xDispJyoken = "純売上(税込)"
	ElseIf CInt(apintUriage) = 2 Then
		xDispJyoken ="純売上(税抜)"
	ElseIf CInt(apintUriage) = 3 Then
		xDispJyoken = "総売上(税込)"
	Else
		xDispJyoken = "総売上(税抜)"
	End If
	
	'次へ/前へボタン表示制御
	'初期化
	xBackBtnDisp = "visibility:hidden;"
	xNextBtnDisp = "visibility:hidden;"
	xBtnTblDisp = "display:none;"

	If xSeeSarFlg = True Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時のみ)
		For xIdx = 0 To Ubound(apstrMeisaiSelKigyoData, 2)
			xVal = Right("00000000" & apstrMeisaiSelKigyoData(0,xIdx), 8)
			If CStr(xVal) = CStr(apMeisaiKigyoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xBackBtnDisp = "visibility:visible;"
		End If
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < UBound(apstrMeisaiSelKigyoData, 2) Then
			xNextBtnDisp = "visibility:visible;"
		End If
	End If
	
	If xBackBtnDisp = "visibility:visible;" OR xNextBtnDisp = "visibility:visible;" Then
		xBtnTblDisp = "display:block;"
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	Dim xDispPDFTbl
	Dim xDispPDFAll
	Dim xDispPDF
	Dim xDispPDFTan
	
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTan = "display:none;"
	
	'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時かつ、対象が2企業以上の場合、「全ﾃﾞｰﾀ出力」ﾎﾞﾀﾝを表示
	If xSeeSarFlg = True Then
		If UBound(apstrMeisaiSelKigyoData, 2) > 0 Then
		    xDispPDFAll = "display:block;"
		End If
	End If
			
	'ｴﾗｰ発生時(検索データ無し)時も、ﾎﾞﾀﾝは表示しない
	If xErr <> SQL_DATA_NONE then
		If xSeeSarFlg = True Then
			'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時は「選択ﾃﾞｰﾀPDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'本部ﾛｸﾞｲﾝ時は「ﾃﾞｰﾀ出力」ﾎﾞﾀﾝ
			xDispPDFTan = "display:block;"
		End If
	End If
	
	If xSeeSarFlg = True Then
		'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時
		If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" Then
			xDispPDFTbl = "display:block;"
		End If
	Else
		'
		'本部・店舗ﾛｸﾞｲﾝ時
		If xDispPDFTan = "display:block;" Then
			xDispPDFTbl = "display:block;"
		End If
	End If

	'全データ存在ﾌﾗｸﾞ
	Dim xDataExistFlg
	xDataExistFlg = 0
	If apDataExist = True Then
		xDataExistFlg = 1
	End If 
	
	'前年実績対象日ﾍｯﾀﾞ作成
	If apintFcKbn <> 3 Then
		For xIdx = 0 To Ubound(apstrHeaderData, 2)
			If CStr(Right("00000000" & apstrHeaderData(0, xIdx), 8)) = CStr(Right("00000000" & apMeisaiKigyoCd, 8)) Then
				xHeader = apstrHeaderData(1, xIdx)
				xZennenHeader = apstrHeaderData(2, xIdx)
			End If
		Next
	Else
		xHeader = apstrHeaderData(1, 0)
		xZennenHeader = apstrHeaderData(2, 0)
	End If
%>

<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
<!-- wkﾃﾞｰﾀ存在判定用ﾌﾗｸﾞ -->
	<input type="hidden" name="hidDataExistFlg" value="<%=xDataExistFlg%>">
<!-- wk作成日 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">

    <br>
    <div style="width:820px;">
<!-- 前へ / 次へ・PDF出力 ボタン -->	
	<table style="<%=xBtnTblDisp%>;">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
	           style="<%=xBackBtnDisp%>" onclick="asjBtnMovePage('0');" />
	    </td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_left" id="btnNextData" alt="次のデータ"
	           style="<%=xNextBtnDisp%>" onclick="asjBtnMovePage('1');" />
	    </td>
	  </tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
		<table>
		  <colgroup>
		    <col width="100px">
		    <col width="500px">
		    <col width="60px">
		    <col />
		  </colgroup>
		  <tr>
		    <td>対象日</td>
		    <td>：&nbsp;&nbsp; <%=xHeader%></td>
		    <td>表示順</td>
		    <td>：&nbsp;&nbsp; <%=xSort%></td>
		  </tr>
		  <tr>
		    <td>前年実績対象日</td>
		    <td>：&nbsp;&nbsp; <%=xZennenHeader%></td>
		    <td>表示条件</td>
		    <td>：&nbsp;&nbsp; <%=xDispJyoken%></td>
		  </tr>
		  
<% '本部・企業ﾛｸﾞｲﾝ時は企業セレクトを表示しない %>
<%  If xSeeSarFlg = True Then 
		Dim xKigyoTitle
		
		xKigyoTitle = "企業名"
		
		If CInt(apintFcKbn) = 1 Then
			xKigyoTitle = "企業名(R)"
		ElseIf CInt(apintFcKbn) = 2 Then
			xKigyoTitle = "企業名(E)"
		End If
%>
		  <tr>
			<td><%=xKigyoTitle%></td>
		    <td colspan="3">：&nbsp;&nbsp;
			  <select name="selKigyoMeisai" width="250px" class="sel_MeisaiTenpo" onchange="asjSelMeisaiKigyoChange(this.value)">
<%				For xIdx = 0 To UBound(apstrMeisaiSelKigyoData, 2) 
					xVal = Right("00000000" & apstrMeisaiSelKigyoData(0,xIdx), 8)
					xDispNm = apstrMeisaiSelKigyoData(1, xIdx)
					If CInt(apintFcKbn) = 2 and CStr(apstrMeisaiSelKigyoData(0,xIdx)) = CStr(aplngKigyoCd) Then
						xDispNm = "(自企業)"
					End If
					
					If CStr(xVal) = CStr(apMeisaiKigyoCd) Then %>
						<option value="<%=xVal%>" selected>
						  <%=xDispNm%></option>
<%                  Else %>
				        <option value="<%=xVal%>">
				          <%=xDispNm%></option>
<%                  End If %>
<%              Next %>
			  </select>
		    </td>
		  </tr>
<%  Else 
	    If apintFcKbn <> 3 Then 'SVRの場合企業名非表示 %>
		<tr>
			 <td>企業名</td>
			 <td colspan="3">：&nbsp;&nbsp;
			   <%=CStr(apstrMeisaiSelKigyoData(1, 0))%>
		</tr>
<%		End If 
		If apintFcKbn = 0 Then %>
			<input type="hidden" name="selKigyoMeisai" value="<%=Right("00000000" & aplngKigyoCd, 8)%>">
<%		ElseIf apintFcKbn = 3 Then %>
			<input type="hidden" name="selKigyoMeisai" value="0">
<%		End If
	End If %>
		</table>
	</div>

<!-- PDF出力ボタン-->	
	<br>
	<table style="<%=xDispPDFTbl%>">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全データ出力"
	           style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" />
	    </td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択データ出力"
	           style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
	      
	    </td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="データ出力"
	           style="<%=xDispPDFTan%>" onclick="asjOutPDFOnClick();" />
	      
	  </td></tr>
	</table>
  </div>
<%
End Sub
%>

<%
Sub asEditHTML_Pattern1()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Pattern1() 
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xIdx				'明細表示用INDEX
Dim xColIdx				'背景色設定用(行数ｶｳﾝﾄ)
Dim xOldSortCD			'キーブレイク判定用SortCD
Dim xOldKigyoCD			'キーブレイク判定用企業CD
Dim xBGColor			'背景色用使用クラス
Dim xMidashiStr			'見出文言
Dim xFooterStr			'フッター文言(小計)
Dim xFooterStrKigyo		'フッター文言(企業計)
Dim xLinkURL            '遷移先URL(予算実績表(月別/日別)
Dim xLinkTitle
Dim xLinkflg			'ﾘﾝｸ表示するか否かの判定ﾌﾗｸﾞ

'比率計算用
Dim xKyakuHiJ		'客数予算比
Dim xKingakuHiJ		'金額予算比
Dim xKyakuHiZ		'客数前年比
Dim xKingakuHiZ		'金額前年比

'合計計算用変数(ｷｰﾌﾞﾚｲｸ時に初期化)
Dim xSumKyakuY			'合計用-予算客数
Dim xSumKyakuTankaY		'合計用-予算客単価
Dim xSumKingakuY		'合計用-予算金額
Dim xSumKyakuJ			'合計用-実績客数
Dim xSumKyakuHiJ		'合計用-客数予算比
Dim xSumKyakuTankaJ		'合計用-実績客単価
Dim xSumKingakuJ		'合計用-実績金額
Dim xSumKingakuHiJ		'合計用-金額予算比
Dim xSumKyakuZ			'合計用-前年実績客数
Dim xSumKyakuHiZ		'合計用-客数前年比
Dim xSumKyakuTankaZ		'合計用-前年実績客単価
Dim xSumKingakuZ		'合計用-前年実績金額
Dim xSumKingakuHiZ		'合計用-金額前年比

'FC合計用計算変数
Dim xFcSumKyakuY		'FC合計用-予算客数
Dim xFcSumKyakuTankaY	'FC合計用-予算客単価
Dim xFcSumKingakuY		'FC合計用-予算金額
Dim xFcSumKyakuJ		'FC合計用-実績客数
Dim xFcSumKyakuHiJ		'FC合計用-客数予算比
Dim xFcSumKyakuTankaJ	'FC合計用-実績客単価
Dim xFcSumKingakuJ		'FC合計用-実績金額
Dim xFcSumKingakuHiJ	'FC合計用-金額予算比
Dim xFcSumKyakuZ		'FC合計用-前年実績客数
Dim xFcSumKyakuHiZ		'FC合計用-客数前年比
Dim xFcSumKyakuTankaZ	'FC合計用-前年実績客単価
Dim xFcSumKingakuZ		'FC合計用-前年実績金額
Dim xFcSumKingakuHiZ	'FC合計用-金額前年比

'企業計用計算変数
Dim xKigyoSumKyakuY		    '企業計用-予算客数
Dim xKigyoSumKyakuTankaY	'企業計用-予算客単価
Dim xKigyoSumKingakuY		'企業計用-予算金額
Dim xKigyoSumKyakuJ		    '企業計用-実績客数
Dim xKigyoSumKyakuHiJ		'企業計用-客数予算比
Dim xKigyoSumKyakuTankaJ	'企業計用-実績客単価
Dim xKigyoSumKingakuJ		'企業計用-実績金額
Dim xKigyoSumKingakuHiJ	    '企業計用-金額予算比
Dim xKigyoSumKyakuZ		    '企業計用-前年実績客数
Dim xKigyoSumKyakuHiZ		'企業計用-客数前年比
Dim xKigyoSumKyakuTankaZ	'企業計用-前年実績客単価
Dim xKigyoSumKingakuZ		'企業計用-前年実績金額
Dim xKigyoSumKingakuHiZ	    '企業計用-金額前年比

'総合計計算用変数
Dim xTotalSumKyakuY			'総合計用-予算客数
Dim xTotalSumKyakuTankaY	'総合計用-予算客単価
Dim xTotalSumKingakuY		'総合計用-予算金額
Dim xTotalSumKyakuJ			'総合計用-実績客数
Dim xTotalSumKyakuHiJ		'総合計用-客数予算比
Dim xTotalSumKyakuTankaJ	'総合計用-実績客単価
Dim xTotalSumKingakuJ		'総合計用-実績金額
Dim xTotalSumKingakuHiJ		'総合計用-金額予算比
Dim xTotalSumKyakuZ			'総合計用-前年実績客数
Dim xTotalSumKyakuHiZ		'総合計用-客数前年比
Dim xTotalSumKyakuTankaZ	'総合計用-前年実績客単価
Dim xTotalSumKingakuZ		'総合計用-前年実績金額
Dim xTotalSumKingakuHiZ		'総合計用-金額前年比

	'ﾌﾗｸﾞ初期化
	xLinkflg = False
	
	'合計用変数初期化
	xSumKyakuY      = 0
	xSumKyakuTankaY = 0
	xSumKingakuY    = 0
	xSumKyakuJ      = 0
	xSumKyakuHiJ    = "0.0"
	xSumKyakuTankaJ = 0
	xSumKingakuJ    = 0
	xSumKingakuHiJ  = "0.0"
	xSumKyakuZ      = 0
	xSumKyakuHiZ    = "0.0"
	xSumKyakuTankaZ = 0
	xSumKingakuZ    = 0
	xSumKingakuHiZ  = "0.0"
	xColIdx = 0

	'FC合計用変数初期化
	xFcSumKyakuY      = 0
	xFcSumKyakuTankaY = 0
	xFcSumKingakuY    = 0
	xFcSumKyakuJ      = 0
	xFcSumKyakuHiJ    = "0.0"
	xFcSumKyakuTankaJ = 0
	xFcSumKingakuJ    = 0
	xFcSumKingakuHiJ  = "0.0"
	xFcSumKyakuZ      = 0
	xFcSumKyakuHiZ    = "0.0"
	xFcSumKyakuTankaZ = 0
	xFcSumKingakuZ    = 0
	xFcSumKingakuHiZ  = "0.0"

	'企業計用変数初期化
	xKigyoSumKyakuY      = 0
	xKigyoSumKyakuTankaY = 0
	xKigyoSumKingakuY    = 0
	xKigyoSumKyakuJ      = 0
	xKigyoSumKyakuHiJ    = "0.0"
	xKigyoSumKyakuTankaJ = 0
	xKigyoSumKingakuJ    = 0
	xKigyoSumKingakuHiJ  = "0.0"
	xKigyoSumKyakuZ      = 0
	xKigyoSumKyakuHiZ    = "0.0"
	xKigyoSumKyakuTankaZ = 0
	xKigyoSumKingakuZ    = 0
	xKigyoSumKingakuHiZ  = "0.0"

	'総合計計算用変数
	xTotalSumKyakuY      = 0
	xTotalSumKyakuTankaY = 0
	xTotalSumKingakuY    = 0
	xTotalSumKyakuJ      = 0
	xTotalSumKyakuHiJ    = 0
	xTotalSumKyakuTankaJ = 0
	xTotalSumKingakuJ    = 0
	xTotalSumKingakuHiJ  = 0
	xTotalSumKyakuZ      = 0
	xTotalSumKyakuHiZ    = 0
	xTotalSumKyakuTankaZ = 0
	xTotalSumKingakuZ    = 0
	xTotalSumKingakuHiZ  = 0

	'リンク遷移先設定
	If apintJyoken = 1 Then
		'年度選択時:予算実績表(月別)
		xLinkURL = apstrLinkTar21x
		xLinkTitle = P_CON_PAGE_TITLE_TAR210
	Else
		'上記以外:予算実績表(日別)
		xLinkURL = apstrLinkTar18x
		xLinkTitle = P_CON_PAGE_TITLE_TAR180
	End If

	'明細ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得処理(SVRﾛｸﾞｲﾝ以外)
	If apintFcKbn <> 3 Then
		If afGetKigyoData() = False Then
			Exit Sub
		End If
	End If

	'明細表示用データ取得
	If afPreKensaku() = False Then
		Exit Sub
	End If
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<form name="frmMeisai">
<%  '■■■■検索条件部作成■■■■
	Call asMakeKensakuInfoHTML(0) %>
	
<%	'■■■■明細部■■■■%>
	<br>
	<table width="1600px" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="100px" />
			<col width="250px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
			<col width="90px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" rowspan="2">店舗コード</td>
			<td class="cell_header cell_center" rowspan="2">店舗</td>
			<td class="cell_header cell_center" colspan="3">予　　算</td>
			<td class="cell_header cell_center" colspan="5">実　　績</td>
			<td class="cell_header cell_center" colspan="5">前　年　実　績</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">予算比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">予算比</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">前年比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">前年比</td>
		</tr>
	  
<%	For xIdx = 0 To UBound(apstrTblData, 2)
		'1行目でなくｷｰﾌﾞﾚｲｸした場合、または最終行の場合、合計を出力
		If xIdx <> 0 And (xOldSortCD <> CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) or xOldKigyoCD <> CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx))) Then 
			'予算比・前年比を算出
			xSumKyakuHiJ    = "0.0"
			xSumKingakuHiJ  = "0.0"
			xSumKyakuHiZ    = "0.0"
			xSumKingakuHiZ  = "0.0"
			xSumKyakuTankaY = 0
			xSumKyakuTankaJ = 0
			xSumKyakuTankaZ = 0

			'実績客数予算比(実績客数/予算客数*100)
			If CCur(xSumKyakuJ) <> 0 and CCur(xSumKyakuY) <> 0 Then 
				xSumKyakuHiJ = CCur(xSumKyakuJ) / CCur(xSumKyakuY) * 100
				xSumKyakuHiJ = cfRoundFormatNumber(xSumKyakuHiJ, 1)
			End If

			'実績金額予算比(実績金額/予算金額*100)
			If CCur(xSumKingakuJ) <> 0 and CCur(xSumKingakuY) <> 0 Then
				xSumKingakuHiJ = CCur(xSumKingakuJ) / CCur(xSumKingakuY) * 100
				xSumKingakuHiJ = cfRoundFormatNumber(xSumKingakuHiJ, 1)
			End If

			'客数前年比(実績客数/前年実績客数*100)
			If CCur(xSumKyakuJ) <> 0 and CCur(xSumKyakuZ) <> 0 Then
				xSumKyakuHiZ = CCur(xSumKyakuJ) / CCur(xSumKyakuZ) * 100
				xSumKyakuHiZ = cfRoundFormatNumber(xSumKyakuHiZ, 1)
			End If

			'金額前年比(実績金額/前年実績金額*100)
			If CCur(xSumKingakuJ) <> 0 and CCur(xSumKingakuZ) <> 0 Then
				xSumKingakuHiZ = CCur(xSumKingakuJ) / CCur(xSumKingakuZ) * 100
				xSumKingakuHiZ = cfRoundFormatNumber(xSumKingakuHiZ, 1)
			End If

			'客単価の算出(予算・実績・前年実績)
			If CCur(xSumKingakuY) <> 0 and CCur(xSumKyakuY) <> 0 Then
				xSumKyakuTankaY = CCur(xSumKingakuY) / CCur(xSumKyakuY)
				xSumKyakuTankaY = cfRoundFormatNumber(xSumKyakuTankaY, 0)
			End If

			If CCur(xSumKingakuJ) <> 0 and CCur(xSumKyakuJ) <> 0 Then
				xSumKyakuTankaJ = CCur(xSumKingakuJ) / CCur(xSumKyakuJ)
				xSumKyakuTankaJ = cfRoundFormatNumber(xSumKyakuTankaJ, 0)
			End If

			If CCur(xSumKingakuZ) <> 0 and CCur(xSumKyakuZ) <> 0 Then
				xSumKyakuTankaZ = CCur(xSumKingakuZ) / CCur(xSumKyakuZ)
				xSumKyakuTankaZ = cfRoundFormatNumber(xSumKyakuTankaZ, 0)
			End If 
%>
		<tr>
			<td class="cell_header cell_left" colspan="2"><%=xFooterStr & "　計"%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKyakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaJ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKingakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKyakuHiZ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaZ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKingakuHiZ%>%</td>
		</tr>
<%			If CStr(xOldSortCD) <> "0" Then
				'FC合計を計算
				xFcSumKyakuY   = CCur(xFcSumKyakuY)   + CCur(xSumKyakuY)
				xFcSumKingakuY = CCur(xFcSumKingakuY) + CCur(xSumKingakuY)
				xFcSumKyakuJ   = CCur(xFcSumKyakuJ)   + CCur(xSumKyakuJ)
				xFcSumKingakuJ = CCur(xFcSumKingakuJ) + CCur(xSumKingakuJ)
				xFcSumKyakuZ   = CCur(xFcSumKyakuZ)   + CCur(xSumKyakuZ)
				xFcSumKingakuZ = CCur(xFcSumKingakuZ) + CCur(xSumKingakuZ)
			End If

			'総合計を計算
			xTotalSumKyakuY   = CCur(xTotalSumKyakuY)   + CCur(xSumKyakuY)
			xTotalSumKingakuY = CCur(xTotalSumKingakuY) + CCur(xSumKingakuY)
			xTotalSumKyakuJ   = CCur(xTotalSumKyakuJ)   + CCur(xSumKyakuJ)
			xTotalSumKingakuJ = CCur(xTotalSumKingakuJ) + CCur(xSumKingakuJ)
			xTotalSumKyakuZ   = CCur(xTotalSumKyakuZ)   + CCur(xSumKyakuZ)
			xTotalSumKingakuZ = CCur(xTotalSumKingakuZ) + CCur(xSumKingakuZ)
			
			If apintSumKigyo = 1 Then
			    '企業計を表示する場合、企業計を計算(SVRログイン時のみ)
		        xKigyoSumKyakuY   = CCur(xKigyoSumKyakuY)   + CCur(xSumKyakuY)
		        xKigyoSumKingakuY = CCur(xKigyoSumKingakuY) + CCur(xSumKingakuY)
		        xKigyoSumKyakuJ   = CCur(xKigyoSumKyakuJ)   + CCur(xSumKyakuJ)
		        xKigyoSumKingakuJ = CCur(xKigyoSumKingakuJ) + CCur(xSumKingakuJ)
		        xKigyoSumKyakuZ   = CCur(xKigyoSumKyakuZ)   + CCur(xSumKyakuZ)
		        xKigyoSumKingakuZ = CCur(xKigyoSumKingakuZ) + CCur(xSumKingakuZ)
			    
			    If xOldKigyoCD <> CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx)) Then
			        '企業CDでブレイクする場合、企業計を出力
		            '企業計の予算比・前年比を算出
		            xKigyoSumKyakuHiJ    = "0.0"
		            xKigyoSumKingakuHiJ  = "0.0"
		            xKigyoSumKyakuHiZ    = "0.0"
		            xKigyoSumKingakuHiZ  = "0.0"
		            xKigyoSumKyakuTankaY = 0
		            xKigyoSumKyakuTankaJ = 0
		            xKigyoSumKyakuTankaZ = 0
		            
		            '実績客数予算比(実績客数/予算客数*100)
		            If CCur(xKigyoSumKyakuJ) <> 0 And CCur(xKigyoSumKyakuY) <> 0 Then 
			            xKigyoSumKyakuHiJ = CCur(xKigyoSumKyakuJ) / CCur(xKigyoSumKyakuY) * 100
			            xKigyoSumKyakuHiJ = cfRoundFormatNumber(xKigyoSumKyakuHiJ, 1)
		            End If

		            '実績金額予算比(実績金額/予算金額*100)
		            If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKingakuY) <> 0 Then
			            xKigyoSumKingakuHiJ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKingakuY) * 100
			            xKigyoSumKingakuHiJ = cfRoundFormatNumber(xKigyoSumKingakuHiJ, 1)
		            End If

		            '客数前年比(実績客数/前年実績客数*100)
		            If CCur(xKigyoSumKyakuJ) <> 0 And CCur(xKigyoSumKyakuZ) <> 0 Then
			            xKigyoSumKyakuHiZ = CCur(xKigyoSumKyakuJ) / CCur(xKigyoSumKyakuZ) * 100
			            xKigyoSumKyakuHiZ = cfRoundFormatNumber(xKigyoSumKyakuHiZ, 1)
		            End If

		            '金額前年比(実績金額/前年実績金額*100)
		            If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKingakuZ) <> 0 Then
			            xKigyoSumKingakuHiZ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKingakuZ) * 100
			            xKigyoSumKingakuHiZ = cfRoundFormatNumber(xKigyoSumKingakuHiZ, 1)
		            End If

		            '客単価(予算/実績/前年実績)を算出する
		            If CCur(xKigyoSumKingakuY) <> 0 And CCur(xKigyoSumKyakuY) <> 0 Then
			            xKigyoSumKyakuTankaY = CCur(xKigyoSumKingakuY) / CCur(xKigyoSumKyakuY)
			            xKigyoSumKyakuTankaY = cfRoundFormatNumber(xKigyoSumKyakuTankaY, 0)
		            End If

		            If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKyakuJ) <> 0 Then
			            xKigyoSumKyakuTankaJ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKyakuJ)
			            xKigyoSumKyakuTankaJ = cfRoundFormatNumber(xKigyoSumKyakuTankaJ, 0)
		            End If

		            If CCur(xKigyoSumKingakuZ) <> 0 And CCur(xKigyoSumKyakuZ) <> 0 Then
			            xKigyoSumKyakuTankaZ = CCur(xKigyoSumKingakuZ) / CCur(xKigyoSumKyakuZ)
			            xKigyoSumKyakuTankaZ = cfRoundFormatNumber(xKigyoSumKyakuTankaZ, 0)
		            End If%>
		            <tr>
			            <td class="common_search_cell_header cell_left" colspan="2"><%=xFooterStrKigyo & "　計"%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuY))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaY))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuY))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuJ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKyakuHiJ%>%</td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaJ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuJ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKingakuHiJ%>%</td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuZ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKyakuHiZ%>%</td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaZ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuZ))%></td>
			            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKingakuHiZ%>%</td>
		            </tr>
<%                  '合計・見出しを初期化
                    xKigyoSumKyakuY     = 0
			        xKigyoSumKingakuY   = 0
			        xKigyoSumKyakuJ     = 0
			        xKigyoSumKingakuJ   = 0
			        xKigyoSumKyakuZ     = 0
			        xKigyoSumKingakuZ   = 0
			        xKigyoSumKyakuHiJ   = "0.0"
			        xKigyoSumKingakuHiJ = "0.0"
			        xKigyoSumKyakuHiZ   = "0.0"
			        xKigyoSumKingakuHiZ = "0.0"
			        xFooterStrKigyo = ""
			    End If
			End If

			'合計・見出しを初期化
			xSumKyakuY     = 0
			xSumKingakuY   = 0
			xSumKyakuJ     = 0
			xSumKingakuJ   = 0
			xSumKyakuZ     = 0
			xSumKingakuZ   = 0
			xSumKyakuHiJ   = "0.0"
			xSumKingakuHiJ = "0.0"
			xSumKyakuHiZ   = "0.0"
			xSumKingakuHiZ = "0.0"
			xColIdx        = 0 
			xMidashiStr    = ""
			xFooterStr     = ""
		End If
	   
		'1行目 or ｷｰﾌﾞﾚｲｸ時は見出しを出力
		If xIdx = 0 Or xOldSortCD <> CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) Or xOldKigyoCD <> CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx)) Then
			If apintSumKigyo = 1 Then
			    '企業計を表示する場合(SVRログイン時のみ)
			    If xOldKigyoCD <> CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx)) Then
			        '企業CDでブレイクする場合、企業見出しを出力%>
		            <tr>		
			            <td class="common_search_cell_header cell_left" colspan="15">(<%=apstrTblData(P_CON_COL_KIGYO_CD, xIdx)%>)  <%=apstrTblData(P_CON_COL_KIGYO_NM_RYAKU, xIdx)%></td>
		            </tr>
<%			        xFooterStrKigyo = apstrTblData(P_CON_COL_KIGYO_NM_RYAKU, xIdx)
                End If
            End If
			xMidashiStr = ""
			If CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_0_CHOKUEI And _
			   CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999998_NONE Then
				xMidashiStr = "(" & CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) & ")  "
			End If
			xMidashiStr = xMidashiStr & CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx))
			xFooterStr  = CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx)) %>
		<tr>		
			<td class="sub_cell_header cell_left" colspan="15"><%=xMidashiStr%></td>
		</tr>
<%		End If

		'背景色設定
		xBGColor = "cell_field_even"
		If xColIdx mod 2 = 0 Then
			'偶数行は背景色を変更
			xBGColor = "cell_field_odd"
		End If

		'実績予算比(客・客単価)、前年実績予算比、前年比を算出する
		xKyakuHiJ   = "0.0"
		xKingakuHiJ = "0.0"
		xKyakuHiZ   = "0.0"
		xKingakuHiZ = "0.0"

		'実績客数予算比(実績客数/予算客数*100)
		If CCur(apstrTblData(P_CON_COL_KYAKU_JI, xIdx)) <> 0 And _
		   CCur(apstrTblData(P_CON_COL_KYAKU_YO, xIdx)) <> 0 Then  
			xKyakuHiJ = (CCur(apstrTblData(P_CON_COL_KYAKU_JI, xIdx)) / CCur(apstrTblData(P_CON_COL_KYAKU_YO, xIdx))) * 100
			xKyakuHiJ = cfRoundFormatNumber(xKyakuHiJ, 1)
		End If

		'実績金額予算比(実績金額/予算金額*100)
		If CCur(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx)) <> 0 And _
		   CCur(apstrTblData(P_CON_COL_KINGAKU_YO, xIdx)) <> 0 Then 
			xKingakuHiJ = (CCur(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx)) / CCur(apstrTblData(P_CON_COL_KINGAKU_YO, xIdx))) * 100
			xKingakuHiJ = cfRoundFormatNumber(xKingakuHiJ, 1)
		End If

		'客数前年比(実績客数/前年実績客数*100)
		If CCur(apstrTblData(P_CON_COL_KYAKU_JI, xIdx)) <> 0 And _
		   CCur(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx)) <> 0 Then  
			xKyakuHiZ = (CCur(apstrTblData(P_CON_COL_KYAKU_JI, xIdx)) / CCur(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx))) * 100
			xKyakuHiZ = cfRoundFormatNumber(xKyakuHiZ, 1)
		End If

		'金額前年比(実績金額/前年実績金額*100)
		If CCur(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx)) <> 0 And _
		   CCur(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx)) <> 0 Then 
			xKingakuHiZ = (CCur(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx)) / CCur(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx))) * 100
			xKingakuHiZ = cfRoundFormatNumber(xKingakuHiZ, 1)
		End If

		'地区(業態)別合計計算
		xSumKyakuY   = xSumKyakuY   + CCur(apstrTblData(P_CON_COL_KYAKU_YO, xIdx))
		xSumKingakuY = xSumKingakuY + CCur(apstrTblData(P_CON_COL_KINGAKU_YO, xIdx))
		xSumKyakuJ   = xSumKyakuJ   + CCur(apstrTblData(P_CON_COL_KYAKU_JI, xIdx))
		xSumKingakuJ = xSumKingakuJ + CCur(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx))
		xSumKyakuZ   = xSumKyakuZ   + CCur(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx))
		xSumKingakuZ = xSumKingakuZ + CCur(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx))

		'ﾘﾝｸ表示の判定
		xLinkFlg = False

		'閉店していない、かつ前年・今年の金額・客数が0でなければﾘﾝｸ表示する
		If apstrTblData(P_COM_COL_HEITEN_FLG, xIdx) <> "1" Then
			If CStr(apstrTblData(P_CON_COL_KYAKU_JI, xIdx)) > "0" Or CStr(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx)) > "0" Or _
			   CStr(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx)) > "0" Or CStr(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx)) > "0" Then
				xLinkFlg = True
			End If
		End If
%>
		<tr>
<%		'ﾘﾝｸﾌﾗｸﾞがFalseの場合、ﾘﾝｸ表示しない
		If xLinkFlg = False Then %>
			<td class="cell_field cell_center <%=xBGColor%>"><%=CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx))%></td>
			<td class="cell_field cell_left   <%=xBGColor%>"><%=CStr(apstrTblData(P_CON_COL_TENPO_NM, xIdx))%></td>
<%		Else%>
			<td class="cell_field cell_center <%=xBGColor%>">
<%			If apstrHibetuLinkURLFlg = "1" Then %>
				<%=CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx))%>
<%			Else %>
				<a href="#" title="<%=xLinkTitle%>" onsubmit="return false;" 
				 onclick="asjLinkOnClick('<%=xLinkURL%>', '<%=CStr(apstrTblData(P_CON_COL_KIGYOTENPOCD, xIdx))%>');">
				<%=CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx))%> </a>
<%			End If %>
			</td>
			<td class="cell_field cell_left <%=xBGColor%>">
<%			If apstrTukibetuLinkURLFlg = "1" Then %>
				<%=CStr(apstrTblData(P_CON_COL_TENPO_NM, xIdx))%>
<%			Else %>
				<a href="#" title="<%=xLinkTitle%>" onsubmit="return false;" 
				 onclick="asjLinkOnClick('<%=xLinkURL%>', '<%=CStr(apstrTblData(P_CON_COL_KIGYOTENPOCD, xIdx))%>');">
				<%=CStr(apstrTblData(P_CON_COL_TENPO_NM, xIdx))%></a>
<%			End If %>
			</td>
<%		End If %>

			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_YO, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_YO, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_YO, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_JI, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=xKyakuHiJ%>%</td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_JI, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=xKingakuHiJ%>%</td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=xKyakuHiZ%>%</td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_ZN, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx))%></td>
			<td class="cell_field cell_right <%=xBGColor%>"><%=xKingakuHiZ%>%</td>
		</tr>

<%		'行数ｶｳﾝﾀｶｳﾝﾄｱｯﾌﾟ/ｷｰ設定
		xColIdx = xColIdx + 1
		xOldSortCD = CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx))
		xOldKigyoCD = CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx))
	Next

	'合計(最終行)・総合計を表示する
	'実績客数予算比(実績客数/予算客数*100)
	If CCur(xSumKyakuJ) <> 0 And CCur(xSumKyakuY) <> 0 Then 
		xSumKyakuHiJ = CCur(xSumKyakuJ) / CCur(xSumKyakuY) * 100
		xSumKyakuHiJ = cfRoundFormatNumber(xSumKyakuHiJ, 1)
	End If

	'実績金額予算比(実績金額/予算金額*100)
	If CCur(xSumKingakuJ) <> 0 And CCur(xSumKingakuY) <> 0 Then
		xSumKingakuHiJ = CCur(xSumKingakuJ) / CCur(xSumKingakuY) * 100
		xSumKingakuHiJ = cfRoundFormatNumber(xSumKingakuHiJ, 1)
	End If

	'客数前年比(実績客数/前年実績客数*100)
	If CCur(xSumKyakuJ) <> 0 And CCur(xSumKyakuZ) <> 0 Then
		xSumKyakuHiZ = CCur(xSumKyakuJ) / CCur(xSumKyakuZ) * 100
		xSumKyakuHiZ = cfRoundFormatNumber(xSumKyakuHiZ, 1)
	End If

	'金額前年比(実績金額/前年実績金額*100)
	If CCur(xSumKingakuJ) <> 0 And CCur(xSumKingakuZ) <> 0 Then
		xSumKingakuHiZ = CCur(xSumKingakuJ) / CCur(xSumKingakuZ) * 100
		xSumKingakuHiZ = cfRoundFormatNumber(xSumKingakuHiZ, 1)
	End If

	'客単価の算出(予算・実績・前年実績)
	xSumKyakuTankaY = 0
	xSumKyakuTankaJ = 0
	xSumKyakuTankaZ = 0
	
	If CCur(xSumKingakuY) <> 0 And CCur(xSumKyakuY) <> 0 Then
		xSumKyakuTankaY = CCur(xSumKingakuY) / CCur(xSumKyakuY)
		xSumKyakuTankaY = cfRoundFormatNumber(xSumKyakuTankaY, 0)
	End If

	If CCur(xSumKingakuJ) <> 0 And CCur(xSumKyakuJ) <> 0 Then
		xSumKyakuTankaJ = CCur(xSumKingakuJ) / CCur(xSumKyakuJ)
		xSumKyakuTankaJ = cfRoundFormatNumber(xSumKyakuTankaJ, 0)
	End If

	If CCur(xSumKingakuZ) <> 0 And CCur(xSumKyakuZ) <> 0 Then
		xSumKyakuTankaZ = CCur(xSumKingakuZ) / CCur(xSumKyakuZ)
		xSumKyakuTankaZ = cfRoundFormatNumber(xSumKyakuTankaZ, 0)
	End If
%>
		<tr>
			<td class="cell_header cell_left" colspan="2"><%=xFooterStr & "　計"%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKyakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaJ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKingakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKyakuHiZ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKyakuTankaZ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xSumKingakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xSumKingakuHiZ%>%</td>
		</tr>

<%
	If apintSort = 3 Then
		'FC合計の予算比・前年比を算出
		xFcSumKyakuHiJ    = "0.0"
		xFcSumKingakuHiJ  = "0.0"
		xFcSumKyakuHiZ    = "0.0"
		xFcSumKingakuHiZ  = "0.0"
		xFcSumKyakuTankaY = 0
		xFcSumKyakuTankaJ = 0
		xFcSumKyakuTankaZ = 0

		xFcSumKyakuY   = CCur(xFcSumKyakuY)   + CCur(xSumKyakuY)
		xFcSumKingakuY = CCur(xFcSumKingakuY) + CCur(xSumKingakuY)
		xFcSumKyakuJ   = CCur(xFcSumKyakuJ)   + CCur(xSumKyakuJ)
		xFcSumKingakuJ = CCur(xFcSumKingakuJ) + CCur(xSumKingakuJ)
		xFcSumKyakuZ   = CCur(xFcSumKyakuZ)   + CCur(xSumKyakuZ)
		xFcSumKingakuZ = CCur(xFcSumKingakuZ) + CCur(xSumKingakuZ)

		'実績客数予算比(実績客数/予算客数*100)
		If CCur(xFcSumKyakuJ) <> 0 And CCur(xFcSumKyakuY) <> 0 Then 
			xFcSumKyakuHiJ = CCur(xFcSumKyakuJ) / CCur(xFcSumKyakuY) * 100
			xFcSumKyakuHiJ = cfRoundFormatNumber(xFcSumKyakuHiJ, 1)
		End If

		'実績金額予算比(実績金額/予算金額*100)
		If CCur(xFcSumKingakuJ) <> 0 And CCur(xFcSumKingakuY) <> 0 Then
			xFcSumKingakuHiJ = CCur(xFcSumKingakuJ) / CCur(xFcSumKingakuY) * 100
			xFcSumKingakuHiJ = cfRoundFormatNumber(xFcSumKingakuHiJ, 1)
		End If

		'客数前年比(実績客数/前年実績客数*100)
		If CCur(xFcSumKyakuJ) <> 0 And CCur(xFcSumKyakuZ) <> 0 Then
			xFcSumKyakuHiZ = CCur(xFcSumKyakuJ) / CCur(xFcSumKyakuZ) * 100
			xFcSumKyakuHiZ = cfRoundFormatNumber(xFcSumKyakuHiZ, 1)
		End If

		'金額前年比(実績金額/前年実績金額*100)
		If CCur(xFcSumKingakuJ) <> 0 And CCur(xFcSumKingakuZ) <> 0 Then
			xFcSumKingakuHiZ = CCur(xFcSumKingakuJ) / CCur(xFcSumKingakuZ) * 100
			xFcSumKingakuHiZ = cfRoundFormatNumber(xFcSumKingakuHiZ, 1)
		End If

		'客単価(予算/実績/前年実績)を算出する
		If CCur(xFcSumKingakuY) <> 0 And CCur(xFcSumKyakuY) <> 0 Then
			xFcSumKyakuTankaY = CCur(xFcSumKingakuY) / CCur(xFcSumKyakuY)
			xFcSumKyakuTankaY = cfRoundFormatNumber(xFcSumKyakuTankaY, 0)
		End If

		If CCur(xFcSumKingakuJ) <> 0 And CCur(xFcSumKyakuJ) <> 0 Then
			xFcSumKyakuTankaJ = CCur(xFcSumKingakuJ) / CCur(xFcSumKyakuJ)
			xFcSumKyakuTankaJ = cfRoundFormatNumber(xFcSumKyakuTankaJ, 0)
		End If

		If CCur(xFcSumKingakuZ) <> 0 And CCur(xFcSumKyakuZ) <> 0 Then
			xFcSumKyakuTankaZ = CCur(xFcSumKingakuZ) / CCur(xFcSumKyakuZ)
			xFcSumKyakuTankaZ = cfRoundFormatNumber(xFcSumKyakuTankaZ, 0)
		End If%>
		<tr>
			<td class="cell_header cell_left" colspan="2">ＦＣ店　計</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuTankaY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKingakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xFcSumKyakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuTankaJ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKingakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xFcSumKingakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xFcSumKyakuHiZ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKyakuTankaZ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xFcSumKingakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xFcSumKingakuHiZ%>%</td>
		</tr>
<%	End If

    If apintSumKigyo = 1 Then
        '企業計を表示する場合(SVRログイン時のみ)
		'企業計の予算比・前年比を算出
		xKigyoSumKyakuHiJ    = "0.0"
		xKigyoSumKingakuHiJ  = "0.0"
		xKigyoSumKyakuHiZ    = "0.0"
		xKigyoSumKingakuHiZ  = "0.0"
		xKigyoSumKyakuTankaY = 0
		xKigyoSumKyakuTankaJ = 0
		xKigyoSumKyakuTankaZ = 0

		xKigyoSumKyakuY   = CCur(xKigyoSumKyakuY)   + CCur(xSumKyakuY)
		xKigyoSumKingakuY = CCur(xKigyoSumKingakuY) + CCur(xSumKingakuY)
		xKigyoSumKyakuJ   = CCur(xKigyoSumKyakuJ)   + CCur(xSumKyakuJ)
		xKigyoSumKingakuJ = CCur(xKigyoSumKingakuJ) + CCur(xSumKingakuJ)
		xKigyoSumKyakuZ   = CCur(xKigyoSumKyakuZ)   + CCur(xSumKyakuZ)
		xKigyoSumKingakuZ = CCur(xKigyoSumKingakuZ) + CCur(xSumKingakuZ)

		'実績客数予算比(実績客数/予算客数*100)
		If CCur(xKigyoSumKyakuJ) <> 0 And CCur(xKigyoSumKyakuY) <> 0 Then 
			xKigyoSumKyakuHiJ = CCur(xKigyoSumKyakuJ) / CCur(xKigyoSumKyakuY) * 100
			xKigyoSumKyakuHiJ = cfRoundFormatNumber(xKigyoSumKyakuHiJ, 1)
		End If

		'実績金額予算比(実績金額/予算金額*100)
		If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKingakuY) <> 0 Then
			xKigyoSumKingakuHiJ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKingakuY) * 100
			xKigyoSumKingakuHiJ = cfRoundFormatNumber(xKigyoSumKingakuHiJ, 1)
		End If

		'客数前年比(実績客数/前年実績客数*100)
		If CCur(xKigyoSumKyakuJ) <> 0 And CCur(xKigyoSumKyakuZ) <> 0 Then
			xKigyoSumKyakuHiZ = CCur(xKigyoSumKyakuJ) / CCur(xKigyoSumKyakuZ) * 100
			xKigyoSumKyakuHiZ = cfRoundFormatNumber(xKigyoSumKyakuHiZ, 1)
		End If

		'金額前年比(実績金額/前年実績金額*100)
		If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKingakuZ) <> 0 Then
			xKigyoSumKingakuHiZ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKingakuZ) * 100
			xKigyoSumKingakuHiZ = cfRoundFormatNumber(xKigyoSumKingakuHiZ, 1)
		End If

		'客単価(予算/実績/前年実績)を算出する
		If CCur(xKigyoSumKingakuY) <> 0 And CCur(xKigyoSumKyakuY) <> 0 Then
			xKigyoSumKyakuTankaY = CCur(xKigyoSumKingakuY) / CCur(xKigyoSumKyakuY)
			xKigyoSumKyakuTankaY = cfRoundFormatNumber(xKigyoSumKyakuTankaY, 0)
		End If

		If CCur(xKigyoSumKingakuJ) <> 0 And CCur(xKigyoSumKyakuJ) <> 0 Then
			xKigyoSumKyakuTankaJ = CCur(xKigyoSumKingakuJ) / CCur(xKigyoSumKyakuJ)
			xKigyoSumKyakuTankaJ = cfRoundFormatNumber(xKigyoSumKyakuTankaJ, 0)
		End If

		If CCur(xKigyoSumKingakuZ) <> 0 And CCur(xKigyoSumKyakuZ) <> 0 Then
			xKigyoSumKyakuTankaZ = CCur(xKigyoSumKingakuZ) / CCur(xKigyoSumKyakuZ)
			xKigyoSumKyakuTankaZ = cfRoundFormatNumber(xKigyoSumKyakuTankaZ, 0)
		End If%>

        <tr>
            <td class="common_search_cell_header cell_left" colspan="2"><%=xFooterStrKigyo & "　計"%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuY))%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaY))%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuY))%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuJ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKyakuHiJ%>%</td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaJ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuJ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKingakuHiJ%>%</td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuZ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKyakuHiZ%>%</td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKyakuTankaZ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=cfChgKingaku(CCur(xKigyoSumKingakuZ))%></td>
            <td class="cell_field_kigyosum cell_right"><%=xKigyoSumKingakuHiZ%>%</td>
        </tr>
<%  End If

    If apintTotal = 1 Then
        '総合計を表示する場合
	    '総合計の予算比・前年比を算出
	    xTotalSumKyakuHiJ    = "0.0"
	    xTotalSumKingakuHiJ  = "0.0"
	    xTotalSumKyakuHiZ    = "0.0"
	    xTotalSumKingakuHiZ  = "0.0"
	    xTotalSumKyakuTankaY = 0
	    xTotalSumKyakuTankaJ = 0
	    xTotalSumKyakuTankaZ = 0

	    xTotalSumKyakuY   = CCur(xTotalSumKyakuY)   + CCur(xSumKyakuY)
	    xTotalSumKingakuY = CCur(xTotalSumKingakuY) + CCur(xSumKingakuY)
	    xTotalSumKyakuJ   = CCur(xTotalSumKyakuJ)   + CCur(xSumKyakuJ)
	    xTotalSumKingakuJ = CCur(xTotalSumKingakuJ) + CCur(xSumKingakuJ)
	    xTotalSumKyakuZ   = CCur(xTotalSumKyakuZ)   + CCur(xSumKyakuZ)
	    xTotalSumKingakuZ = CCur(xTotalSumKingakuZ) + CCur(xSumKingakuZ)

	    '実績客数予算比(実績客数/予算客数*100)
	    If CCur(xTotalSumKyakuJ) <> 0 And CCur(xTotalSumKyakuY) <> 0 Then 
		    xTotalSumKyakuHiJ = CCur(xTotalSumKyakuJ) / CCur(xTotalSumKyakuY) * 100
		    xTotalSumKyakuHiJ = cfRoundFormatNumber(xTotalSumKyakuHiJ, 1)
	    End If

	    '実績金額予算比(実績金額/予算金額*100)
	    If CCur(xTotalSumKingakuJ) <> 0 And CCur(xTotalSumKingakuY) <> 0 Then
		    xTotalSumKingakuHiJ = CCur(xTotalSumKingakuJ) / CCur(xTotalSumKingakuY) * 100
		    xTotalSumKingakuHiJ = cfRoundFormatNumber(xTotalSumKingakuHiJ, 1)
	    End If

	    '客数前年比(実績客数/前年実績客数*100)
	    If CCur(xTotalSumKyakuJ) <> 0 And CCur(xTotalSumKyakuZ) <> 0 Then
		    xTotalSumKyakuHiZ = CCur(xTotalSumKyakuJ) / CCur(xTotalSumKyakuZ) * 100
		    xTotalSumKyakuHiZ = cfRoundFormatNumber(xTotalSumKyakuHiZ, 1)
	    End If

	    '金額前年比(実績金額/前年実績金額*100)
	    If CCur(xTotalSumKingakuJ) <> 0 And CCur(xTotalSumKingakuZ) <> 0 Then
		    xTotalSumKingakuHiZ = CCur(xTotalSumKingakuJ) / CCur(xTotalSumKingakuZ) * 100
		    xTotalSumKingakuHiZ = cfRoundFormatNumber(xTotalSumKingakuHiZ, 1)
	    End If

	    '客単価(予算/実績/前年実績)を算出する
	    If CCur(xTotalSumKingakuY) <> 0 And CCur(xTotalSumKyakuY) <> 0 Then
		    xTotalSumKyakuTankaY = CCur(xTotalSumKingakuY) / CCur(xTotalSumKyakuY)
		    xTotalSumKyakuTankaY = cfRoundFormatNumber(xTotalSumKyakuTankaY, 0)
	    End If

	    If CCur(xTotalSumKingakuJ) <> 0 And CCur(xTotalSumKyakuJ) <> 0 Then
		    xTotalSumKyakuTankaJ = CCur(xTotalSumKingakuJ) / CCur(xTotalSumKyakuJ)
		    xTotalSumKyakuTankaJ = cfRoundFormatNumber(xTotalSumKyakuTankaJ, 0)
	    End If

	    If CCur(xTotalSumKingakuZ) <> 0 And CCur(xTotalSumKyakuZ) <> 0 Then
		    xTotalSumKyakuTankaZ = CCur(xTotalSumKingakuZ) / CCur(xTotalSumKyakuZ)
		    xTotalSumKyakuTankaZ = cfRoundFormatNumber(xTotalSumKyakuTankaZ, 0)
	    End If
%>
		<tr>
			<td class="cell_header cell_center" colspan="2">総合計</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuTankaY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKingakuY))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xTotalSumKyakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuTankaJ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKingakuJ))%></td>
			<td class="sub_cell_field cell_right"><%=xTotalSumKingakuHiJ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xTotalSumKyakuHiZ%>%</td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKyakuTankaZ))%></td>
			<td class="sub_cell_field cell_right"><%=cfChgKingaku(CCur(xTotalSumKingakuZ))%></td>
			<td class="sub_cell_field cell_right"><%=xTotalSumKingakuHiZ%>%</td>
		</tr>
<%  End If%>
	</table>
</form>
<%
End Sub
%>

<%
Sub asEditHTML_Pattern2()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Pattern2() 
'*  機能概要　: 検索データ表示HTML文作成(パターン2)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.1.23 新規作成 by 神田
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'************************************************************************
Dim xIdx			'明細表示用INDEX
Dim xColIdx			'背景色設定用(行数ｶｳﾝﾄ)
Dim xOldSortCD		'キーブレイク判定用SortCD
Dim xOldKigyoCD		'キーブレイク判定用企業CD
Dim xBGColor		'背景色用使用クラス
Dim xBGColor_Left	'背景色用使用クラス
Dim xMidashiStr		'見出文言
Dim xFooterStr		'フッター文言(小計)
Dim xFooterStrKigyo	'フッター文言(企業計)
Dim xText_Left
Dim xHeaderTitle	'ヘッダタイトル(地区別or業態別)


	'ヘッダタイトルの設定
	If apintSort = 1 Then
		xHeaderTitle = "［地区別］"
	ElseIf apintSort = 2 Then
		xHeaderTitle = "［業態別］"
	Else
		xHeaderTitle = "［直営／ＦＣ別］"
	End If

	'明細ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得処理(SVRﾛｸﾞｲﾝ以外)
	If apintFcKbn <> 3 Then
		If afGetKigyoData() = False Then
			Exit Sub
		End If
	End If

	'明細表示用データ取得
	If afPreKensaku() = False Then
		Exit Sub
	End If
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<form name="frmMeisai">
<%  '検索条件部作成
	Call asMakeKensakuInfoHTML(0) %>
	
<!-- 明細部 -->
	<br>
	<table width="2000px">
		<colgroup>
			<col width="80px" />
			<col width="240px" />
			<!--売上高管理-->
			<col width="90px" />
			<col width="70px" />
			<col width="70px" />
			<col width="90px" />
			<col width="70px" />
			<col width="70px" />
			<col width="90px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<!--労働時間管理-->
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<!--人時売上高管理-->
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<!--仕入管理-->
			<col width="70px" />
			<col width="70px" />
		</colgroup>
		<tr>
			<td class="cell_center" valign="bottom" colspan="2" rowspan="2"><%= xHeaderTitle %></td>
			<td class="cell_header cell_center" colspan="11">売上高管理</td>
			<td class="cell_header cell_center" colspan="7">労働時間管理</td>
			<td class="cell_header cell_center" colspan="3">人時売上高管理</td>
			<td class="cell_header cell_center" colspan="2">仕入管理</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="3">予算</td>
			<td class="cell_header cell_center" colspan="3">実績</td>
			<td class="cell_header cell_center" colspan="3">前年実績</td>
			<td class="cell_header cell_center" rowspan="2">予算比</td>
			<td class="cell_header cell_center" rowspan="2">前年比</td>
			<td class="cell_header cell_center" colspan="3">予算(H)</td>
			<td class="cell_header cell_center" colspan="3">実績(H)</td>
			<td class="cell_header cell_center" rowspan="2">時間差異</td>
			<td class="cell_header cell_center" rowspan="2">予算</td>
			<td class="cell_header cell_center" rowspan="2">実績</td>
			<td class="cell_header cell_center" rowspan="2">人時差異</td>
			<td class="cell_header cell_center" rowspan="2">仕入金額</td>
			<td class="cell_header cell_center" rowspan="2">率</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">店舗コード</td>
			<td class="cell_header cell_center">店舗</td>
			<td class="cell_header cell_center">売上</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">売上</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">売上</td>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">社員</td>
			<td class="cell_header cell_center">PA</td>
			<td class="cell_header cell_center">合計</td>
			<td class="cell_header cell_center">社員</td>
			<td class="cell_header cell_center">PA</td>
			<td class="cell_header cell_center">合計</td>
		</tr>
<%
For xIdx = 0 To UBound(apstrTblData, 2)
	   
	'1行目 or ｷｰﾌﾞﾚｲｸ時は見出しを出力(FC店計、企業計、総合計時以外)
	If ( xIdx = 0 Or xOldSortCD <> CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) ) _
	   And CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999996_KIGYO_SUM _
	   And CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999998_FC_SUM _
	   And CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999999_TOTAL Then
	    If apintSumKigyo = 1 Then
	        '企業計を表示する場合(SVRログイン時のみ)
	        If xOldKigyoCD <> CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx)) Then
	            '企業CDでブレイクする場合、企業見出しを出力%>
		        <tr>
			        <td class="common_search_cell_header cell_left" colspan="25">(<%=apstrTblData(P_CON_COL_KIGYO_CD, xIdx)%>)  <%=apstrTblData(P_CON_COL_KIGYO_NM_RYAKU, xIdx)%></td>
		        </tr>
<%              xFooterStrKigyo = apstrTblData(P_CON_COL_KIGYO_NM_RYAKU, xIdx)
	        End If
	    End If
	    
		'見出しをセット
		xMidashiStr = ""
		xFooterStr  = ""
		If CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_0_CHOKUEI And _
		   CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999997_NONE And _
		   CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) <> P_CON_999999998_FC_SUM Then
			xMidashiStr = "(" & CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) & ")  "
		End If
		xMidashiStr = xMidashiStr & CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx))
		xFooterStr  = CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx))
		'カウントリセット
		xColIdx = 0%>
		<tr>
			<td class="sub_cell_header cell_left" colspan="25"><%= xMidashiStr %></td>
		</tr>
<%	ElseIf CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) = P_CON_999999998_FC_SUM Then
		xMidashiStr = CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx))
		xFooterStr  = CStr(apstrTblData(P_CON_COL_SORT_NM, xIdx))
	End If


	If CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx)) <> P_CON_99999_SUM Then
	'店舗データ
		'★背景色設定★
		xBGColor = "cell_field cell_field_even"
		If xColIdx mod 2 = 0 Then
			'偶数行は背景色を変更
			xBGColor = "cell_field cell_field_odd"
		End If
	Else
	'地区業態計・総合計・企業計
		'★背景色設定★
		If CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx)) = P_CON_999999996_KIGYO_SUM Then
    		'企業計
    		xBGColor = "cell_field_kigyosum"
    	Else
    	    '地区業態計・総合計
    		xBGColor = "sub_cell_field"
    	End If
	End If
%>
		<tr>
<%	If CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx)) <> P_CON_99999_SUM Then
	'店舗データ%>
			<%'店舗CD・店舗名称%>
			<td class="cell_field cell_center <%=xBGColor%>"><%=CStr(apstrTblData(P_CON_COL_TENPO_CD, xIdx))%></td>
			<td class="cell_field cell_left <%=xBGColor%>"><%=CStr(apstrTblData(P_CON_COL_TENPO_NM, xIdx))%></td>
<%	Else
		Select Case CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx))
		Case P_CON_999999999_TOTAL
		    '総合計%>
		    <td class="cell_header cell_center" colspan="2">総合計</td>
<%      Case P_CON_999999996_KIGYO_SUM
            '企業計%>
			<td class="common_search_cell_header cell_left" colspan="2"><%=xFooterStrKigyo%>　計</td>
<%      Case Else
			'地区業態計%>
			<td class="cell_header cell_left" colspan="2"><%=xFooterStr%>　計</td>
<%		End Select
	End If%>
			<%'売上高　予算%>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_YO, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_YO, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_YO, xIdx))%></td>
			<%'売上高　実績%>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_JI, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_JI, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_JI, xIdx))%></td>
			<%'売上高　前年実績%>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KINGAKU_ZN, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKU_ZN, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_KYAKUTAN_ZN, xIdx))%></td>
			<%'売上高　予算比・前年比%>
			<td class="cell_right <%=xBGColor%>"><%= FormatNumber(apstrTblData(P_CON_COL_URIAGE_HI_YO, xIdx),1,-1,0,-1) %></td>
			<td class="cell_right <%=xBGColor%>"><%= FormatNumber(apstrTblData(P_CON_COL_URIAGE_HI_ZN, xIdx),1,-1,0,-1) %></td>

			<%'労働時間管理　予算(H)%>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_SHAIN_YO,xIdx),1,-1,0,-1)%></td>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_PA_YO,xIdx),1,-1,0,-1)%></td>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_ALL_YO,xIdx),1,-1,0,-1)%></td>
			<%'労働時間管理　実績(H)%>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_SHAIN_ZI,xIdx),1,-1,0,-1)%></td>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_PA_ZI,xIdx),1,-1,0,-1)%></td>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_ALL_ZI,xIdx),1,-1,0,-1)%></td>
			<%'労働時間管理　時間差異%>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_WORKTIME_SAI,xIdx),1,-1,0,-1)%></td>

			<%'人時売上高管理%>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_URIAGE_DAKA_YO, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_URIAGE_DAKA_ZI, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_URIAGE_DAKA_SAI, xIdx))%></td>

			<%'仕入管理%>
			<td class="cell_right <%=xBGColor%>"><%=cfChgKingaku(apstrTblData(P_CON_COL_SHIIRE_KIN, xIdx))%></td>
			<td class="cell_right <%=xBGColor%>"><%=FormatNumber(apstrTblData(P_CON_COL_SHIIRE_RITU,xIdx),1,-1,0,-1)%></td>
		</tr>

<%	'行数ｶｳﾝﾀｶｳﾝﾄｱｯﾌﾟ/ｷｰ設定
	xColIdx = xColIdx + 1
	xOldSortCD = CStr(apstrTblData(P_CON_COL_SORT_CD, xIdx))
	xOldKigyoCD = CStr(apstrTblData(P_CON_COL_KIGYO_CD, xIdx))
Next%>

	</table>
</form>
<%
End Sub
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: xErrCd: エラーコード
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成 by 池松
'*            : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case xErrCd
	Case SQL_DATA_NONE
		'「検索データはありませんでした」
		xMsg = MSG_INF007
	Case 3
		'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
		xMsg = MSG_ERR018
	Case P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
		'「参照期間外です。<br>年度：yyyy、月度：yyyy/MM、日：yyyy/MM/dd 以降のデータが参照可能です。」
		xMsg = "参照期間外です。<br>" & apstrLimitMessage
	Case G_CON_RESULT_CODE_NG
		'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
        xMsg = MSG_ERR001
	Case Else
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	End Select
	
	'操作監視履歴(検索終了)
	If CInt(xErrCd)<>SQL_NG Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSakuseiDate)
		End If
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'HTML作成 
%>  
  <form name="frmMeisai">
	<table width="100%" height="100px">
	  <tr align="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><%=xMsg%></span>
		</td>
	  </tr>
    </table>
  </form>
<%
End Sub
%>