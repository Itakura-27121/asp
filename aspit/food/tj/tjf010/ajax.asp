<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="ajax_js.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax.asp
'*  機能概要  : ajaxサーバー側処理
'*  備考      :
'*  更新履歴  : Rev.11.11.17 新規作成 by 田坂
'*            : Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*            : Rev.12.9.19  発注コメント機能追加 by tamura
'*            : Rev.13.2.4   納品先追加対応(広島駅弁当) by 渡邉
'*            : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'*            : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 16.2.5   明細表示時（食材単位）の総合計の不具合修正 by 森川
'*            : Rev 17.9.5  【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*            : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'*            : Rev 19.4.4  【保守対応】ダウンロード時タイムアウト対応(LOOP JOIN 追加)  by tamura
'*            : Rev 19.4.11 【保守対応】ダウンロード時タイムアウト対応(OPTION(RECOMPILE) 追加)  by tamura
'*            : Rev 19.6.11 【保守対応】ダウンロード時タイムアウト対応(VJ_受注データDL2廃止 食材共通関数使用)  by tamura
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.3.21  V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 鶴丸
'*            : Rev 24.8.27 【保守対応】受注照会のアクセス集中エラー（help-12254）  by 村山
'*            : Rev 24.9.20  V2A9-1081 トーホー様買掛案件の追加対応2次 (s-1343)  by メーダーヴィ
'*            : Rev 24.11.8 【保守対応】受注照会画面の発注コメントが表示されない不具合を修正（help-12756）  by 末永
'*            : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
'■定数宣言
Const P_CON_SHITEIBI      = 0   '指定日
Const P_CON_KIGYO_CD      = 1   '企業CD
Const P_CON_KIGYO_NAME    = 2   '企業名
Const P_CON_TENPO_CD      = 3   '店舗CD
Const P_CON_TENPO_NAME    = 4   '店舗名
Const P_CON_BUMON_CD      = 5   '部門CD
Const P_CON_BUMON_NAME    = 6   '部門名称
Const P_CON_KAMOKU_CD     = 7   '科目CD
Const P_CON_KAMOKU_NAME   = 8   '科目名称
Const P_CON_MEISAIBI      = 9   '明細日
Const P_CON_DENPYO_NO     = 10  '伝票番号
Const P_CON_SHOKUZAI_CD   = 11  '食材CD
Const P_CON_SHOKUZAI_NAME = 12  '食材名
Const P_CON_KIKAKU        = 13  '規格
Const P_CON_IRISUU        = 14  '入数
Const P_CON_SUURYOU       = 15  '数量
Const P_CON_TANNI         = 16  '単位
Const P_CON_SOUGOUKEI     = 17  '総合計
Const P_CON_UPDATE_FLG    = 18  '更新フラグ
Const P_CON_HAISO_NAME    = 19  '配送ﾊﾟﾀｰﾝ名称
Const P_CON_PICKINGBI     = 20  'ﾋﾟｯｷﾝｸﾞ日
Const P_CON_HC_DATE       = 21  '発注コメント日付
Const P_CON_HC            = 22  '発注コメント
Const P_CON_OUTPUT_FLG    = 23  '出力内容フラグ
Const P_CON_COL_HACCHU_KBN_TAISHO   = 24        '発注区分対象
Const P_CON_DENPYO_SHUBETU          = 25        '伝票種別
Const P_CON_CHOKUSOUSAKI_NAME       = 26        '直送先名
Const P_CON_CHOKUSOU_BIKOU          = 27        '直送備考
Const P_CON_DENPYO_BIKOU            = 28        '伝票備考

Const P_CON_CHOHYO_TENPONANE_MAXLENGTH     = 26 '店舗名称（直送情報ある時の最大値）
Const P_CON_CHOHYO_CHOKUSOUSAKI_MAXLENGTH  = 15 '直送先名（直送情報ある時の最大値）

'■ 変数宣言
	Dim apstrSysDate		'ｼｽﾃﾑ日時
	Dim apArrMeisaiData()
	Dim apLngMeisaiDataCount
	Dim apstrPdfMeisaiKey()
	Dim aplngPdfMeisaiKey
	Dim apstrBreakDate
	Dim apstrBreakKey

	Dim bHeaderAdded
	
	Dim apintTokusyuFlg				'食材特殊フォーマット使用フラグ
	Dim apintNouhinFlg				'納品先使用フラグ
	Dim apintHacchuKbnFlg			'発注区分対象使用ﾌﾗｸﾞ

	Dim apintSelectEigyoshoCD		'引継営業所CD
	Dim apintLogonEigyoshoCd		'ﾛｸﾞｲﾝ営業所CD

    Dim apintResultCode             '結果コード
    Dim apZisyaKanriCodeFlg_Setting 'M_取引設定の自社管理コード使用フラグカウント用

		
	'Request値を取得
	apintHacchuKbnFlg = CDbl(Request("hidHacchuKbnFlg"))
	
	'作成日時をセット
	apstrSysDate = cfSetDatetime()

	'■■■■■■■■■■■■■■
	'■セッションチェック
	'■■■■■■■■■■■■■■
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'Session値をセット
	apintLogonEigyoshoCd = CInt(Session("wk_BrcCD"))
	apintSelectEigyoshoCD = CInt(Session("wk_BrcCD"))
	If Request("EigyoshoSelector") <> "" Then
		apintSelectEigyoshoCD = CInt(Request("EigyoshoSelector"))
	End If
	
	'■■■■■■■■■■■■■■
	'■DB接続
	'■■■■■■■■■■■■■■
	If Not cfConnectDatabase Then
		'エラーログ
		Call asOutputLogTxt("", "ajax.asp", "", "DB接続エラー")
		Response.End
	End If

	'■■■■■■■■■■■■■■
	'■操作監視履歴の登録
	'■■■■■■■■■■■■■■
	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH, P_CON_PHASE_PREVIEW,P_CON_PHASE_SELECTPDF,P_CON_PHASE_HYOUJI
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(False, apstrSysDate)
			End If
	End Select
	
	'■■■■■■■■■■■■■■
	'■特別置換ラベル用データを取得
	'■■■■■■■■■■■■■■
    If Not afGetSpecialLbl(False) Then
    	apintDefault_ErrCd = 99
    End If

	'■■■■■■■■■■■■■■
	'■ワーク登録
	'■■■■■■■■■■■■■■
	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH
			If Cint(Request.Form("rdoShuturyokuTanni")) <> P_CON_SHUTURYOKUTANNI_MEISAI Then
				If Not afInsertWork() Then
					Response.End
				End If
			Else
				If Not afInsertWorkPreview() Then
					Response.End
				End If
				'発注コメント表示チェック時
				if CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO and _
				CStr(Request("chkHattyuComment")) And Cint(Request("hidDenpyoShubetu")) <> P_CON_DENPYO_SHUBETU_CHOKUSOU Then
        			'発注コメントワークデータ登録
        			If Not afInsertWorkHattyuComment() Then
        				Response.End
    				End If
                End If
			End If

		Case P_CON_PHASE_PREVIEW, P_CON_PHASE_SELECTPDF, P_CON_PHASE_HYOUJI
			If Not afInsertWorkPreview() Then
				Response.End
			End If
			
			'発注コメント表示チェック時
			if CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO and _
				CStr(Request("chkHattyuComment")) And Cint(Request("hidDenpyoShubetu")) <> P_CON_DENPYO_SHUBETU_CHOKUSOU Then
    			'発注コメントワークデータ登録
    			If Not afInsertWorkHattyuComment() Then
    				Response.End
				End If
            End If
	End Select
	
	'【20220530保守調査用ここから】
	If Session("wk_ComCD") = "5100511" Or Session("wk_ComCD") = "15104141" Or Session("wk_ComCD") = "13102275" Or Session("wk_ComCD") = "20104953" Then
		Call afInsertWork_hosyu()
	End If
	'【20220530保守調査用ここまで】
	
	'■■■■■■■■■■■■■■
	'■ワークから抽出
	'■■■■■■■■■■■■■■
	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH, P_CON_PHASE_TENPOBETU, P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO, P_CON_PHASE_MODORU_TENPO
			If Cint(Request.Form("rdoShuturyokuTanni")) <> P_CON_SHUTURYOKUTANNI_MEISAI Then
				If Not afGetMeisaiData() Then
					Response.End
				End If
			Else
				If Not afGetPdfMeisaiData() Then
					Response.End
				End If
			End If

		Case P_CON_PHASE_HYOUJI, P_CON_PHASE_PAGE_MOVE
			If Not afGetPdfMeisaiData() Then
				Response.End
			End If
	End Select

	'■■■■■■■■■■■■■■
	'■出力
	'■■■■■■■■■■■■■■
	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH,P_CON_PHASE_TENPOBETU,P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO, P_CON_PHASE_MODORU_TENPO
			If Cint(Request.Form("rdoShuturyokuTanni")) <> P_CON_SHUTURYOKUTANNI_MEISAI Then
			'----------------------------------------------
			'　明細部表示
			'----------------------------------------------
				Call asCreateHtml()
			Else
			'----------------------------------------------
			'　明細部(帳票)表示
			'----------------------------------------------
				Call asCreatePdfMeisaiHtml()
			End If

		Case P_CON_PHASE_HYOUJI, P_CON_PHASE_PAGE_MOVE
		'----------------------------------------------
		'　明細部(帳票)表示
		'----------------------------------------------
			Call asCreatePdfMeisaiHtml()

		Case P_CON_PHASE_PREVIEW,P_CON_PHASE_SELECTPDF
		'----------------------------------------------
		'　レポート生成・表示処理実行
		'----------------------------------------------
			If Not afOpenRpt() Then
				Response.End
			End If

		Case P_CON_PHASE_DOWNLOAD1,P_CON_PHASE_DOWNLOAD2,P_CON_PHASE_SELECTCSV1,P_CON_PHASE_SELECTCSV2
		'----------------------------------------------
		'　ダウンロード処理実行
		'----------------------------------------------
			If Not afDownLoad() Then
				Response.End
			End If

	End Select

	'■■■■■■■■■■■■■■
	'■DB接続解除
	'■■■■■■■■■■■■■■
	Call cfCloseDatabase
	
%>

<%
Function afInsertWork()
'************************************************************************
'*  関数名		: Function afInsertWork
'*  機能概要	: ワーク作成
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.11.21 新規作成 by 田坂
'*	 　　　  　 : Rev 12.9.19  発注コメント機能追加 by tamura
'*	 　　　　   : Rev 13.12.5  複数便対応、取引終了判断、ﾋﾟｯｷﾝｸﾞ日検索追加 by 内田
'*              : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*              : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'*              : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 24.11.8 【保守対応】受注照会画面の発注コメントが表示されない不具合を修正（help-12756）  by 末永
'************************************************************************
	Dim xSql
	Dim xDateFrom
	Dim xDateTo
	Dim xPickingCnt
	Dim xpickingList()
	Dim xHidukeHaniFrom
	Dim xHidukeHaniTo

On Error Resume Next
	
	afInsertWork = False 

	xDateFrom = Request("DateFrom")
	Select Case Cint(Request("rdoDateKikan"))
	Case P_CON_HIDUKESITEI_TANJITU
		xDateTo = Request("DateFrom")
	Case P_CON_HIDUKESITEI_HANNI
		xDateTo = Request("DateTo")
	End Select

    'ﾋﾟｯｷﾝｸﾞ日検索の場合、ﾋﾟｯｷﾝｸﾞ日の対象範囲を取得
    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
	    xSql = ""
	    xSql = xSql & " SELECT MIN(S_入出荷予定伝票HF.精算仕入日)"
	    xSql = xSql & "       ,MAX(S_入出荷予定伝票HF.精算仕入日)"
	    xSql = xSql & "       ,COUNT(*) AS 件数"
	    xSql = xSql & "   FROM S_入出荷予定伝票HF "
	    xSql = xSql & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF "
	    xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	    xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
	    xSql = xSql & "  WHERE S_入出荷予定伝票HF.仕入先CD = " & Session("wk_ComCD")
		If apintSelectEigyoshoCD <> 9999 Then
			xSql = xSql & "    AND S_入出荷予定伝票HF.仕入先営業所CD = " & apintSelectEigyoshoCD
		End If
	    xSql = xSql & "    AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, S_入出荷予定伝票HF.精算仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
	    If Request("SKigyoSelector") Then
	        xSql = xSql & "    AND S_入出荷予定伝票HF.企業CD IN (" & Request("SKigyoSelector") & ")"
	    End If
        If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
	        xSql = xSql & "    AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IN (" & CStr(Request("SHaisoPatternSelector")) & ")"
	    End If
	    '発注区分対象 絞り込み
	    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_NYUUSYUKKA_SUB)

	    'アクションログ作成
	    Call asPutActionLog("検索実行：データ抽出",xSql)

	    'SQL実行
	    Select Case cfMkArraySearchData(xSql, xPickingCnt, xpickingList, False)
		    Case SQL_NG
			    Call csOutputLogTxt(err.number, "afInsertWork(ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
    			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			    Exit Function
		End Select

	    If CStr(xpickingList(2, 0)) = "0" Then
            'データ無し
		    asErrorHTML(P_CON_ERR_NODATA)
		    '操作監視履歴(検索終了)
		    If PG_KANSHI="ON" Then
			    Call cfSrchWriteEndLog(False, apstrSysDate)
		    End If
		    Exit Function
		End If
		
		If DateDiff("d", CStr(xpickingList(0, 0)), CStr(xpickingList(1, 0))) > 30 Then
            '対象期間が30日超
		    asErrorHTML(P_CON_ERR_OVER_30DAYS)
		    '操作監視履歴(検索終了)
		    If PG_KANSHI="ON" Then
			    Call cfSrchWriteEndLog(False, apstrSysDate)
		    End If
		    Exit Function
		
		End If

    End If

    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        'ﾋﾟｯｷﾝｸﾞ日検索の場合取得
        xHidukeHaniFrom = xpickingList(0, 0)
        xHidukeHaniTo = xpickingList(1, 0)
    Else
        xHidukeHaniFrom = xDateFrom
        xHidukeHaniTo = xDateTo
    End If

	'SQL作成
	xSql = ""
	'**** INSERT ****************
	xSql = xSql & "INSERT INTO WJ_受注照会"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 日付"
	xSql = xSql & "     , 曜日"
	xSql = xSql & "     , 曜日背景色区分"
	xSql = xSql & "     , 休日設定フラグ"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 受注件数"
	xSql = xSql & "     , 受注金額"
	xSql = xSql & "     , 受注ﾌﾗｸﾞ"
	xSql = xSql & "     , 最終締時間"
	'発注コメント使用可能時のみ
	If CStr(Request("chkHattyuComment")) Then
		xSql = xSql & "     , 発注コメント表示区分  "
	end if
    xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & "      ) "
	'**** SELECT ****************
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 日付範囲.日付"
	xSql = xSql & "     , LEFT (DATENAME(WEEKDAY, 日付範囲.日付), 1) 曜日"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 COUNT(M_祝祭日.年月日) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 M_祝祭日 "
	xSql = xSql & "             WHERE"
	xSql = xSql & "                 M_祝祭日.年月日 = 日付範囲.日付"
	xSql = xSql & "         ) "
	xSql = xSql & "       WHEN 1 THEN 2 "
	xSql = xSql & "       ELSE "
	xSql = xSql & "         CASE LEFT (DATENAME(WEEKDAY, 日付範囲.日付), 1) "
	xSql = xSql & "             WHEN '土' THEN 1 "
	xSql = xSql & "             WHEN '日' THEN 2 "
	xSql = xSql & "             ELSE 0 "
	xSql = xSql & "         END "
	xSql = xSql & "       END 曜日背景色区分"
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & "     , 0 休日設定フラグ"
	Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
		xSql = xSql & " , ( "
		xSql = xSql & "     SELECT"
		xSql = xSql & "         CASE COUNT(日付) "
		xSql = xSql & "             WHEN 0 THEN 0 "
		xSql = xSql & "             ELSE 1 "
		xSql = xSql & "         END "
		xSql = xSql & "     FROM"
		xSql = xSql & "         M_仕入先ｶﾚﾝﾀﾞ "
		xSql = xSql & "     WHERE"
		xSql = xSql & "         仕入先CD = " & Session("wk_ComCD")
		xSql = xSql & "         AND 休日区分 = 0 "
		xSql = xSql & "         AND 日付 = 日付範囲.日付"
		xSql = xSql & "   ) 休日設定フラグ"
	End Select
	xSql = xSql & "     , M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , M_店舗仕入先選択.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , IsNull(受注件数, 0) AS 受注件数"
	xSql = xSql & "     , IsNull(受注金額, 0) AS 受注金額"
	xSql = xSql & "     , CASE WHEN IsNull(受注件数, 0) = 0 THEN 0 ELSE 1 END AS ﾌﾗｸﾞ"
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & "     , H_発注締管理F.発注締時間 AS 最終締時間"
	Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
		xSql = xSql & "     , '' AS 最終締時間"
	End Select
	'発注コメント使用可能時のみ
	If CStr(Request("chkHattyuComment")) Then
	    If Cint(Request("hidDenpyoShubetu")) <> P_CON_DENPYO_SHUBETU_CHOKUSOU Then
            '発注コメント使用可能時のみ
		    xSql = xSql & "     , (CASE WHEN M_取引設定.発注時ｺﾒﾝﾄ使用区分 IS NULL THEN 0 ELSE (CASE WHEN H_発注コメントF.企業CD IS NULL THEN 1 ELSE 2 END) END) AS 発注ｺﾒﾝﾄ表示区分 "
        Else
            '伝票種別が直送伝票の場合、発注コメント使用しない
            xSql = xSql & "     , 0 AS 発注ｺﾒﾝﾄ表示区分"
        End If
    End If
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
        '配送パターン集約OFFの場合
	    xSql = xSql & "     , ISNULL(TMP_配送パターン.配送ﾊﾟﾀｰﾝCD, -999) AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & "     , CASE WHEN TMP_配送パターン.配送ﾊﾟﾀｰﾝCD = 0 "
	    xSql = xSql & "         THEN '基本配送' "
	    xSql = xSql & "         ELSE ISNULL(TMP_配送パターン.配送ﾊﾟﾀｰﾝ名称, '') "
	    xSql = xSql & "         END AS 配送ﾊﾟﾀｰﾝ名称"
	Else
	    xSql = xSql & "     , -999"
	    xSql = xSql & "     , '' "
    End If
	If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        xSql = xSql & "     , ISNULL(TMP_配送パターン.ﾋﾟｯｷﾝｸﾞ日,'')"
    Else
        xSql = xSql & "     , ''"
	End If
	
	'**** FROM ****************
	xSql = xSql & " FROM (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & xHidukeHaniFrom & "' AND '" & xHidukeHaniTo & "') 日付範囲"
	'**** JOIN ****************
	xSql = xSql & " CROSS JOIN"
	xSql = xSql & "      (SELECT 企業CD,仕入先CD,発注締時間,ﾄｰﾎｰ発注グループ利用フラグ FROM M_企業仕入先 WHERE M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
	'企業CD
	If Request("SKigyoSelector") Then
		xSql = xSql & "       AND 企業CD IN (" & Request("SKigyoSelector") & ")"
	End If
	xSql = xSql & "       ) AS M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT * FROM M_店舗仕入先選択 WHERE 仕入先CD=" & Session("wk_ComCD")
	xSql = xSql & "         AND 取引終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "       ) AS M_店舗仕入先選択"
	xSql = xSql & "	   ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "      M_店舗詳細 "
	xSql = xSql & "   ON M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "      M_企業修正 "
	xSql = xSql & "   ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "      M_仕入先 "
	xSql = xSql & "   ON M_仕入先.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CD"
	xSql = xSql & "             , 仕入先CD"
	xSql = xSql & "             , 発注締時間 "
	xSql = xSql & "             , 発注締日 "
	xSql = xSql & "         FROM"
	xSql = xSql & "             H_発注締管理F "
	xSql = xSql & "         WHERE"
	xSql = xSql & "             発注締日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
	xSql = xSql & "     ) H_発注締管理F "
	xSql = xSql & "    ON M_企業仕入先.企業CD = H_発注締管理F.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = H_発注締管理F.仕入先CD"
	xSql = xSql & "   AND 日付範囲.日付 = H_発注締管理F.発注締日"
	If (Request("EigyoshoSelector") = "") And (apintSelectEigyoshoCD <> 9999) Then
		xSql = xSql & "     LEFT JOIN ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             企業CD"
		xSql = xSql & "             , 店舗CD"
		xSql = xSql & "             , 仕入先CD"
		xSql = xSql & "             , 営業所CD"
		xSql = xSql & "             , 0 AS CHK_CD"
		xSql = xSql & "             , 日付"
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_仕入先営業所設定 "
		xSql = xSql & "              CROSS JOIN"
		xSql = xSql & "                  (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & xHidukeHaniFrom & "' AND '" & xHidukeHaniTo & "') 日付範囲 "
		xSql = xSql & "         WHERE"
		xSql = xSql & "             仕入先CD = " & Session("wk_ComCD")
		xSql = xSql & "         UNION "
		xSql = xSql & "         SELECT DISTINCT"
		xSql = xSql & "             S_入出荷予定伝票HF.企業CD"
		xSql = xSql & "             , S_入出荷予定伝票HF.店舗CD"
		xSql = xSql & "             , S_入出荷予定伝票HF.仕入先CD"
		xSql = xSql & "             , 仕入先営業所CD AS 営業所CD"
		xSql = xSql & "             , 1 AS CHK_CD "
		Select Case Cint(Request("rdoHidukeSitei"))
		Case P_CON_HIDUKESITEI_JUTYUBI
			xSql = xSql & "              , S_入出荷予定伝票HF.発注日 日付"
		Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
			xSql = xSql & "              , S_入出荷予定伝票HF.仕入日 日付"
		End Select
		xSql = xSql & "         FROM"
		xSql = xSql & "             S_入出荷予定伝票HF"
		xSql = xSql & "             , M_仕入先営業所設定 "
		If Not CStr(Request("chkHaisoSyuyakuFlg")) or Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI _
													or ( apintHacchuKbnFlg = 1 AND CDbl(cfNullToDefault(Request("hidHacchuKbn"),0)) <> P_CON_HATTYU_KBN_ALL ) Then
			'配送パターン集約OFFまたはﾋﾟｯｷﾝｸﾞ日検索の場合 または、発注区分対象が"全て"以外の場合
			xSql = xSql & "             ,S_入出荷予定伝票ｻﾌﾞHF "
		End If
		xSql = xSql & "         WHERE"
		xSql = xSql & "             S_入出荷予定伝票HF.仕入先CD = " & Session("wk_ComCD")
		Select Case Cint(Request("rdoHidukeSitei"))
		Case P_CON_HIDUKESITEI_JUTYUBI
			xSql = xSql & "             AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		Case P_CON_HIDUKESITEI_NOUHINBI
			xSql = xSql & "             AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
			If Not CStr(Request("chkDenpyo")) Then
				xSql = xSql & "             AND 発注日 <> '' "
			End If
		Case P_CON_HIDUKESITEI_PICKINGBI
			xSql = xSql & "             AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
			If Not CStr(Request("chkDenpyo")) Then
				xSql = xSql & "             AND 発注日 <> '' "
			End If
		End Select
		xSql = xSql & "             AND 発注日 IS NOT NULL "
		If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
			xSql = xSql & "             AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
		End If
		xSql = xSql & "             AND 仕入先営業所CD = " & apintSelectEigyoshoCD
		xSql = xSql & "             AND S_入出荷予定伝票HF.企業CD = M_仕入先営業所設定.企業CD "
		xSql = xSql & "             AND S_入出荷予定伝票HF.店舗CD = M_仕入先営業所設定.店舗CD "
		xSql = xSql & "             AND S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所設定.仕入先CD "
		xSql = xSql & "             AND S_入出荷予定伝票HF.仕入先営業所CD <> M_仕入先営業所設定.営業所CD"
		If Not CStr(Request("chkHaisoSyuyakuFlg")) or Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			'配送パターン集約OFFまたはﾋﾟｯｷﾝｸﾞ日検索の場合
			xSql = xSql & "             AND S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
			xSql = xSql & "             AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
		End If
		xSql = xSql & "     ) TMP_営業所 "
		xSql = xSql & "         ON M_店舗仕入先選択.企業CD = TMP_営業所.企業CD "
		xSql = xSql & "         AND M_店舗仕入先選択.店舗CD = TMP_営業所.店舗CD "
		xSql = xSql & "         AND M_店舗仕入先選択.仕入先CD = TMP_営業所.仕入先CD"
		xSql = xSql & "         AND 日付範囲.日付 = TMP_営業所.日付"
	End If
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             S_入出荷予定伝票HF.企業CD"
	xSql = xSql & "             , S_入出荷予定伝票HF.店舗CD"
	xSql = xSql & "             , S_入出荷予定伝票HF.仕入先CD"
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & "             , 発注日"
	Case P_CON_HIDUKESITEI_NOUHINBI
		xSql = xSql & "             , 仕入日"
	Case P_CON_HIDUKESITEI_PICKINGBI
		xSql = xSql & "             , 仕入日"
		xSql = xSql & "             , ﾋﾟｯｷﾝｸﾞ日"
	End Select
	xSql = xSql & "             , SUM(明細件数) AS 受注件数"
	xSql = xSql & "             , SUM(CASE S_入出荷予定伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_入出荷予定伝票HF.伝票合計金額) AS 受注金額"
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
        '配送パターン集約OFFの場合
	    xSql = xSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, -999) AS 配送ﾊﾟﾀｰﾝCD "
    End If
	xSql = xSql & " 		   FROM S_入出荷予定伝票HF"
    xSql = xSql & "            LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF "
    xSql = xSql & "              ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & "             AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & "            LEFT JOIN M_仕入先 "
	xSql = xSql & "              ON M_仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "            LEFT JOIN M_企業仕入先 "
	xSql = xSql & "              ON M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "             AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
	If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        xSql = xSql & "            LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF "
        xSql = xSql & "              ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
        xSql = xSql & "             AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
	end if
	xSql = xSql & "           WHERE S_入出荷予定伝票HF.仕入先CD=" & Session("wk_ComCD")
	
	'営業所セレクトによる絞り込み
	Select Case apintSelectEigyoshoCD
		Case 9999
			'営業所セレクトで"全ての営業所"を選択の場合
			'　ログオン営業所のほか、トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
			xSql = xSql & " AND (   [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
			xSql = xSql & "      OR S_入出荷予定伝票HF.仕入先営業所CD = " & apintLogonEigyoshoCd
			If CInt(apintLogonEigyoshoCd) = 0 Then
				'営業所なしユーザの場合
				'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
				xSql = xSql & "      OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
			End If
			xSql = xSql & ")"
		Case Else
			xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD = " & apintSelectEigyoshoCD
			If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
				'ログオン営業所と営業所セレクト選択が異なる場合
				'　発注グループ利用企業仕入先のみを表示可とする
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				If CInt(apintLogonEigyoshoCd) = 0 Then
					'営業所無しユーザの場合
					'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
					xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
				End If
				xSql = xSql & ")"
			End If
	End Select
	
	'科目CD
	If Request("SKamokuSelector") Then
		xSql = xSql & "       AND 科目CD IN (" & Request("SKamokuSelector") & ")"
	End If
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & " 		 AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
	Case P_CON_HIDUKESITEI_NOUHINBI
		xSql = xSql & " 		 AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		If Not CStr(Request("chkDenpyo")) Then
			xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 IS NOT NULL"
		End If
	Case P_CON_HIDUKESITEI_PICKINGBI
		xSql = xSql & " 		 AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		If Not CStr(Request("chkDenpyo")) Then
			xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 IS NOT NULL"
		End If
	End Select
    If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
    	xSql = xSql & "         AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
    End If
    
    '発注区分対象 絞り込み
    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_NYUUSYUKKA_SUB)
	
	'伝票種別 絞り込み
	If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
		Select Case Cint(Request("hidDenpyoShubetu"))
			Case P_CON_DENPYO_SHUBETU_NORMAL
				xSql = xSql & "   AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 "
			Case P_CON_DENPYO_SHUBETU_CHOKUSOU
				xSql = xSql & "   AND S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別 IN (1,2) "
		End Select
	End If
	
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "             S_入出荷予定伝票HF.企業CD"
	xSql = xSql & "             , S_入出荷予定伝票HF.店舗CD"
	xSql = xSql & "             , S_入出荷予定伝票HF.仕入先CD"
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
        '配送パターン集約OFFの場合
	    xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD"
    End If
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & "             , 発注日"
	Case P_CON_HIDUKESITEI_NOUHINBI
		xSql = xSql & "             , 仕入日"
	Case P_CON_HIDUKESITEI_PICKINGBI
		xSql = xSql & "             , 仕入日"
		xSql = xSql & "             , ﾋﾟｯｷﾝｸﾞ日"
	End Select
	xSql = xSql & "       ) AS 入出荷予定伝票HF"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = 入出荷予定伝票HF.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = 入出荷予定伝票HF.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = 入出荷予定伝票HF.仕入先CD"
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		xSql = xSql & "   AND 日付範囲.日付 = 入出荷予定伝票HF.発注日"
	Case P_CON_HIDUKESITEI_NOUHINBI
		xSql = xSql & "   AND 日付範囲.日付 = 入出荷予定伝票HF.仕入日"
    Case P_CON_HIDUKESITEI_PICKINGBI
	    xSql = xSql & "   AND 日付範囲.日付 = 入出荷予定伝票HF.仕入日"
	End Select

    If Not CStr(Request("chkHaisoSyuyakuFlg")) or Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        '配送パターン集約OFFまたはﾋﾟｯｷﾝｸﾞ日検索の場合
	    xSql = xSql & "  LEFT JOIN ("
	    xSql = xSql & "     SELECT"
	    xSql = xSql & "         S_入出荷予定伝票HF.企業CD"
	    xSql = xSql & "         , S_入出荷予定伝票HF.店舗CD"
	    xSql = xSql & "         , S_入出荷予定伝票HF.仕入先CD"
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
	        xSql = xSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, -999) AS 配送ﾊﾟﾀｰﾝCD "
	        xSql = xSql & "         , M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	    End If
	    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
	        xSql = xSql & "         , S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日"
	    End If
	    xSql = xSql & "     FROM S_入出荷予定伝票HF"
	    xSql = xSql & "     LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF"
	    xSql = xSql & "          ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD"
	    xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号"
		xSql = xSql & "    LEFT JOIN M_仕入先 "
		xSql = xSql & "      ON M_仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
		xSql = xSql & "    LEFT JOIN M_企業仕入先 "
		xSql = xSql & "      ON M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD "
		xSql = xSql & "     AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
		If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
	        xSql = xSql & "     LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ"
	        xSql = xSql & "          ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
	        xSql = xSql & "         AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
	        xSql = xSql & "         AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
	    End If
		If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
			xSql = xSql & "    LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF "
			xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
			xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
		end if
	    xSql = xSql & "     WHERE S_入出荷予定伝票HF.仕入先CD = " & Session("wk_ComCD")
		
		'営業所セレクトによる絞り込み
		Select Case apintSelectEigyoshoCD
			Case 9999
				'営業所セレクトで"全ての営業所"を選択の場合
				'　ログオン営業所のほか、トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
				xSql = xSql & " AND (   [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				xSql = xSql & "      OR S_入出荷予定伝票HF.仕入先営業所CD = " & apintLogonEigyoshoCd
				If CInt(apintLogonEigyoshoCd) = 0 Then
					'営業所なしユーザの場合
					'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
					xSql = xSql & "      OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
				End If
				xSql = xSql & ")"
			Case Else
				xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD = " & apintSelectEigyoshoCD
				If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
					'ログオン営業所と営業所セレクト選択が異なる場合
					'　発注グループ利用企業仕入先のみを表示可とする
					xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
					If CInt(apintLogonEigyoshoCd) = 0 Then
						'営業所無しユーザの場合
						'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
						xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					End If
					xSql = xSql & ")"
				End If
		End Select
		
	    '科目CD
	    If Request("SKamokuSelector") Then
	        xSql = xSql & "       AND S_入出荷予定伝票HF.科目CD IN (" & Request("SKamokuSelector") & ")"
	    End If
	    Select Case Cint(Request("rdoHidukeSitei"))
	    Case P_CON_HIDUKESITEI_JUTYUBI
		    xSql = xSql & " 		 AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
	    Case P_CON_HIDUKESITEI_NOUHINBI
		    xSql = xSql & " 		 AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		    If Not CStr(Request("chkDenpyo")) Then
			    xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 IS NOT NULL"
		    End If
    	Case P_CON_HIDUKESITEI_PICKINGBI
		    xSql = xSql & " 		 AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		    If Not CStr(Request("chkDenpyo")) Then
			    xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 IS NOT NULL"
		    End If
	    End Select
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
                xSql = xSql & "     AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
            End If
        End If
        
	    '発注区分対象 絞り込み
	    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_NYUUSYUKKA_SUB)
		
		'伝票種別 絞り込み
		If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
			Select Case Cint(Request("hidDenpyoShubetu"))
				Case P_CON_DENPYO_SHUBETU_NORMAL
					xSql = xSql & "   AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 "
				Case P_CON_DENPYO_SHUBETU_CHOKUSOU
					xSql = xSql & "   AND S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別 IN (1,2) "
			End Select
		End If
		
	    xSql = xSql & "     GROUP BY"
	    xSql = xSql & "          S_入出荷予定伝票HF.企業CD"
	    xSql = xSql & "         ,S_入出荷予定伝票HF.店舗CD"
	    xSql = xSql & "         ,S_入出荷予定伝票HF.仕入先CD"
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
	        xSql = xSql & "         ,S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD"
	        xSql = xSql & "         ,M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
        End If
	    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
	        xSql = xSql & "         ,S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日"
	    End If
	    xSql = xSql & "  ) AS TMP_配送パターン"
	    xSql = xSql & "      ON 入出荷予定伝票HF.企業CD = TMP_配送パターン.企業CD"
	    xSql = xSql & "     AND 入出荷予定伝票HF.店舗CD = TMP_配送パターン.店舗CD"
	    xSql = xSql & "     AND 入出荷予定伝票HF.仕入先CD = TMP_配送パターン.仕入先CD"
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            '配送パターン集約OFFの場合
    	    xSql = xSql & "   AND 入出荷予定伝票HF.配送ﾊﾟﾀｰﾝCD = TMP_配送パターン.配送ﾊﾟﾀｰﾝCD"
	    End If
	    Select Case Cint(Request("rdoHidukeSitei"))
	    Case P_CON_HIDUKESITEI_PICKINGBI
		    xSql = xSql & "   AND ISNULL(入出荷予定伝票HF.ﾋﾟｯｷﾝｸﾞ日, '') = ISNULL(TMP_配送パターン.ﾋﾟｯｷﾝｸﾞ日, '')"
	    End Select
    End If
	
	'発注コメント使用可能時のみ
	If CStr(Request("chkHattyuComment")) Then

		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       M_取引設定"
		xSql = xSql & "    ON M_取引設定.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "   AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "   AND M_取引設定.発注時コメント使用区分 = 1"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " ( SELECT"
		If Request("EigyoshoSelector") <> "" And apintSelectEigyoshoCD = 9999 Then
			'全ての営業所が選択されている場合は営業所CDごとのレコードは取得しない
			xSql = xSql & " 企業CD,店舗CD,仕入先CD"
		Else
			xSql = xSql & " 企業CD,店舗CD,仕入先CD,営業所CD"
		End If
		xSql = xSql & "       ," & afGetPdfHidukeTitle() & " FROM H_発注コメントF "
		xSql = xSql & "				WHERE H_発注コメントF.仕入先CD = " & Session("wk_ComCD")
		xSql = xSql & " 			AND H_発注コメントF." & afGetPdfHidukeTitle() & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
		xSql = xSql & "				AND H_発注コメントF.締フラグ = 1"
	    '発注区分対象 絞り込み
	    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_HACCHU_COMMENT)
		If Request("EigyoshoSelector") <> "" And apintSelectEigyoshoCD = 9999 Then
			xSql = xSql & "	GROUP BY 企業CD,店舗CD,仕入先CD"
		Else
			xSql = xSql & "	GROUP BY 企業CD,店舗CD,仕入先CD,営業所CD"
		End If
		xSql = xSql & "				 ," & afGetPdfHidukeTitle() & " "
		xSql = xSql & "		  ) AS H_発注コメントF "
		xSql = xSql & "    ON H_発注コメントF.企業CD = M_取引設定.企業CD"
		xSql = xSql & "   AND H_発注コメントF.店舗CD = M_店舗仕入先選択.店舗CD "
		xSql = xSql & "   AND H_発注コメントF.仕入先CD = M_取引設定.仕入先CD"
		xSql = xSql & "   AND H_発注コメントF." & afGetPdfHidukeTitle() & " = 日付範囲.日付"
		
		If Request("EigyoshoSelector") <> "" Then
			'営業所セレクトボックス表示あり
			If apintSelectEigyoshoCD = 0 Then
				'営業所セレクトボックスにて「営業所設定無し」を選択
				xSql = xSql & " AND H_発注コメントF.営業所CD = 0"
			ElseIf apintSelectEigyoshoCD = 9999 Then
				'営業所セレクトボックスにて「全ての営業所」を選択
				'→営業所の紐付けは行わない
			Else
				'営業所セレクトボックスにて特定の営業所を選択
				xSql = xSql & " AND H_発注コメントF.営業所CD = " & apintSelectEigyoshoCD
			End If
		Else
			'営業所セレクトボックス表示無し
			If apintSelectEigyoshoCD = 0 Then
				'営業所ログイン指定無しユーザ
				xSql = xSql & " AND H_発注コメントF.営業所CD = 0"
			Else '※apintSelectEigyoshoCD = 9999 のパターンは無い
				'営業所ログイン指定有りユーザ
				xSql = xSql & " AND H_発注コメントF.営業所CD = TMP_営業所.営業所CD "
			End If
		End If

	end if
	
	'**** WHERE ****************
	'受注データ有 Or 閉店以外
	xSql = xSql & " WHERE ( CASE WHEN IsNull(受注件数, 0) = 0 THEN 0 ELSE 1 END = 1 "	'受注データ有
	xSql = xSql & "       OR "
	xSql = xSql & "      (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
	xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITデータ終了日付),111) "
	xSql = xSql & "            ELSE '9999/99/99' "
	xSql = xSql & "       END "
	xSql = xSql & "      ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & "     ) "
	
	If (Request("EigyoshoSelector") = "") And (apintSelectEigyoshoCD <> 9999) Then
		If apintLogonEigyoshoCd = 0 Then
			xSql = xSql & " AND (TMP_営業所.営業所CD IS NULL OR TMP_営業所.CHK_CD = 1)"
		Else
			xSql = xSql & " AND (TMP_営業所.営業所CD = " & Session("wk_BrcCD") & " OR TMP_営業所.CHK_CD = 1)"
		End If
	End If
	
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    '配送パターン集約OFFの場合
        If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
            xSql = xSql & " AND 入出荷予定伝票HF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
        End If
    End If

    Select Case Cint(Request("rdoHidukeSitei"))
    Case P_CON_HIDUKESITEI_PICKINGBI
	    xSql = xSql & " AND ISNULL(入出荷予定伝票HF.ﾋﾟｯｷﾝｸﾞ日, 入出荷予定伝票HF.仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
    End Select

    ' 参照可能店舗が存在しない企業を省く
	xSql = xSql & afCreateSqlFromWhere_ReferenceableTenpo()

	xSql = xSql & " ORDER BY"
	xSql = xSql & "     日付範囲.日付"
	xSql = xSql & "     , M_企業仕入先.企業CD"
	xSql = xSql & "     , M_店舗仕入先選択.店舗CD"

	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call asOutputLogTxt("afInsertWork", "ajax.asp", xSql, "")
		asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End If

	'アクションログ作成
	Call asPutActionLog("検索実行：ワーク登録",xSql)

	'正常終了
	afInsertWork = True

End Function
%>

<%
'【20220530保守調査用ここから】
Function afInsertWork_hosyu()
'************************************************************************
'*  関数名		: Function afInsertWork_hosyu
'*  機能概要	: ワーク作成（保守調査用）
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 保守調査用の一時的な実装
'*  更新履歴	: Rev 22.5.30  V2A9-382 締時間後に受注データがひとつだけ確認できなかった件(help-7863) by 松尾
'************************************************************************
	Dim xSql

On Error Resume Next
	
	'常に正常終了とする（戻り値見てないけど）
	afInsertWork_hosyu = True 

    '検索条件をログに吐き出す（検索条件が効くのは検索実行 or プレビューのとき）
    If Cint(Request("Phase")) = P_CON_PHASE_SEARCH Or Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Then 
        Call csOutputLogTxt(-1, "【調査用】▼▼▼検索条件▼▼▼", "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】出力単位[1:企業単位/2:店舗単位/3:明細単位]     ：" & Request("rdoShuturyokuTanni"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】選択企業CD                                     ：" & Request("SKigyoSelector"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】選択科目CD                                     ：" & Request("SKamokuSelector"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】選択配送パターンCD                             ：" & Request("SHaisoPatternSelector"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]        ：" & Request("rdoHidukeSitei"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】修正・追加伝票を含む                           ：" & Request("chkDenpyo"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】日付指定[1:単日指定/2:範囲指定]                ：" & Request("rdoDateKikan"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】FROM年月日                                     ：" & Request("DateFrom"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】TO年月日                                       ：" & Request("DateTo"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】改ページ[1:なし/2:店舗単位]                    ：" & Request("rdoKaiPage"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】出力条件                                       ：" & Request("chkShuturyokuJouken"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]：" & Request("rdoJuchuShuturyokuTanni"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】食材表示単位[1:単価単位/2:発注単位]            ：" & Request("rdoShokuzaiTanni"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】発注コメント表示チェックフラグ                 ：" & Request("chkHattyuComment"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】発注コメント使用フラグ                         ：" & Request("HattyuCommentUseFlg"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】配送パターン集約チェックフラグ                 ：" & Request("chkHaisoSyuyakuFlg"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】発注区分対象 使用ﾌﾗｸﾞ                          ：" & Request("hidHacchuKbnFlg"), "Error", "tjf010調査用")
        Call csOutputLogTxt(-1, "【調査用】発注区分対象                                   ：" & Request("hidHacchuKbn"), "Error", "tjf010調査用")
    End If

    Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH
			'SQL作成（DELETE）
	        xSql = ""
	        xSql = xSql & " DELETE FROM WJ_受注照会_調査用"
	        xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	        xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
	        'SQL実行
	        objConn.execute xSql
	
	        'SQL作成（INSERT）
	        xSql = ""
	        xSql = xSql & " INSERT INTO WJ_受注照会_調査用"
	        xSql = xSql & " SELECT * FROM WJ_受注照会 WHERE SESSIONID = '" & Session.SessionID & "'"
	        xSql = xSql & "                             AND 作成日時 = '" & apstrSysDate & "'"
            'SQL実行
	        objConn.execute xSql
		Case P_CON_PHASE_PREVIEW, P_CON_PHASE_SELECTPDF, P_CON_PHASE_HYOUJI
			'SQL作成（DELETE）
	        xSql = ""
	        xSql = xSql & " DELETE FROM SVJ_受注照会_調査用"
	        xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	        xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
	        'SQL実行
	        objConn.execute xSql
	
	        'SQL作成（INSERT）
	        xSql = ""
	        xSql = xSql & " INSERT INTO SVJ_受注照会_調査用"
	        xSql = xSql & " SELECT * FROM SVJ_受注照会 WHERE SESSIONID = '" & Session.SessionID & "'"
	        xSql = xSql & "                              AND 作成日時 = '" & apstrSysDate & "'"
	        'SQL実行
	        objConn.execute xSql
	End Select

End Function
'【20220530保守調査用ここまで】
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名		: afGetMeisaiData
'*  機能概要	: 明細データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.11.21 新規作成 by 田坂
'*  　　　　　  : Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　   : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'************************************************************************
	Dim xSql
	Dim xIdx

On Error Resume Next

	afGetMeisaiData = False

	Dim xDate
	Dim xKigyouCD
	If CStr(Request("hidKigyoCheckDate")) <> "" And CStr(Request("hidKigyoCheckKigyoCd")) <> "" Then
	'企業選択チェックが存在する場合
		xDate     = Split(CStr(Request("hidKigyoCheckDate")),",")
		xKigyouCD = Split(CStr(Request("hidKigyoCheckKigyoCd")),",")
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            Dim xHaisoCD
		    xHaisoCD = Split(CStr(Request("hidKigyoCheckHaisoCd")),",")
		End If
		If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            Dim xPickingBi
            Dim xArrPickingBi
		    xArrPickingBi = Split(CStr(Request("hidKigyoCheckPickingBi")),",")
        End If
	End If

	If Cint(Request.Form("Phase")) = P_CON_PHASE_TENPOBETU _
	   Or _
	   Cint(Request.Form("rdoShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_TENPO _
	   Or _
	   Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_TENPO Then
		'店舗別受注状況押下時または出力単位が店舗単位または受注内容から戻る押下時の場合
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     日付"
		xSql = xSql & "     , 曜日"
		xSql = xSql & "     , 曜日背景色区分"
		xSql = xSql & "     , 休日設定フラグ"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , CASE "
		xSql = xSql & "         WHEN 受注ﾌﾗｸﾞ = 0 "
		xSql = xSql & "         THEN '×' "
		xSql = xSql & "         ELSE '○' "
		xSql = xSql & "         END 受注状況"
		xSql = xSql & "     , 受注件数"
		xSql = xSql & "     , 受注金額"
		xSql = xSql & "     , ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             COUNT(店舗CD) "
		xSql = xSql & "         FROM"
		xSql = xSql & "             ( "
		xSql = xSql & "                 SELECT"
		xSql = xSql & "                     店舗CD "
		xSql = xSql & "                 FROM"
		xSql = xSql & "                     WJ_受注照会 WJ_受注照会_TEMP"
		xSql = xSql & "                 WHERE"
		xSql = xSql & "                     SESSIONID = '" & Session.SessionID & "'"
		If Cint(Request.Form("Phase")) = P_CON_PHASE_TENPOBETU _
		   Or _
		   Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_TENPO Then
			'店舗別受注状況 Or 戻る
			xSql = xSql & "                     AND 作成日時 = '" & Request.Form("apstrSysDate") & "'"
			If IsArray(xDate) Then
				xSql = xSql & "                     AND ("
				For xIdx = 0 To Ubound(xDate)
					If xIdx <> 0 Then
						xSql = xSql & "                         OR"
					End If
					xSql = xSql & "                         (日付 = '" & xDate(xIdx) & "' AND 企業CD = " & xKigyouCD(xIdx)
                    '配送パターン集約OFFの場合
                    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    					xSql = xSql & "                         AND ISNULL(配送ﾊﾟﾀｰﾝCD, -999) = " & xHaisoCD(xIdx)
		            End If
                    'ﾋﾟｯｷﾝｸﾞ検索の場合
                    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                        If xArrPickingBi(xIdx) = "0000/00/00" Then
                            xPickingBi = ""
                        Else
                            xPickingBi = xArrPickingBi(xIdx)
                        End If
    					xSql = xSql & "                         AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, '') = '" & xPickingBi & "'"
		            End If
					xSql = xSql & "                         )"
				Next
				xSql = xSql & "                     )"
				xSql = xSql & "                     AND WJ_受注照会_TEMP.日付 = WJ_受注照会.日付"
			End If
		Else
			xSql = xSql & "                     AND 作成日時 = '" & apstrSysDate & "'"
		End If
		xSql = xSql & "                     AND WJ_受注照会_TEMP.日付 = WJ_受注照会.日付"
		xSql = xSql & "                 GROUP BY"
		xSql = xSql & "                     企業CD"
		xSql = xSql & "                     , 店舗CD"
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    		xSql = xSql & "                     , 配送ﾊﾟﾀｰﾝCD"
		End If
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日 "
        End If
		xSql = xSql & "             ) WJ_受注照会"
		xSql = xSql & "     ) 店舗数"
		'発注コメント使用可能時のみ
		If CStr(Request("chkHattyuComment")) Then
			xSql = xSql & "     , 発注コメント表示区分 "
		end if
        '配送パターンで集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD "
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称 "
        End If
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日 "
        End If
		xSql = xSql & " FROM"
		xSql = xSql & "     WJ_受注照会 "
		xSql = xSql & " WHERE"
		xSql = xSql & "     SESSIONID = '" & Session.SessionID & "'"
		If Cint(Request.Form("Phase")) = P_CON_PHASE_TENPOBETU _
		   Or _
		   Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_TENPO Then
			'店舗別受注状況 Or 戻る
			xSql = xSql & "     AND 作成日時 = '" & Request.Form("apstrSysDate") & "'"
			If IsArray(xDate) Then
				xSql = xSql & "                     AND ("
				For xIdx = 0 To Ubound(xDate)
					If xIdx <> 0 Then
						xSql = xSql & "                         OR"
					End If
					xSql = xSql & "                         (日付 = '" & xDate(xIdx) & "' AND 企業CD = " & xKigyouCD(xIdx)
                    '配送パターン集約OFFの場合
                    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    					xSql = xSql & "                         AND ISNULL(配送ﾊﾟﾀｰﾝCD, -999) = " & xHaisoCD(xIdx)
		            End If
                    'ﾋﾟｯｷﾝｸﾞ検索の場合
                    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                        If xArrPickingBi(xIdx) = "0000/00/00" Then
                            xPickingBi = ""
                        Else
                            xPickingBi = xArrPickingBi(xIdx)
                        End If
    					xSql = xSql & "                         AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, '') = '" & xPickingBi & "'"
		            End If
					xSql = xSql & "                         )"
				Next
				xSql = xSql & "                     )"
			End If
		Else
			xSql = xSql & "     AND 作成日時 = '" & apstrSysDate & "'"
		End If
	ElseIf Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU _
	       Or _
	       Cint(Request.Form("rdoShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_KIGYOU _
	       Or _
	       Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_KIGYO Then
		'戻る押下時または出力単位が企業単位の場合
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     日付"
		xSql = xSql & "     , 曜日"
		xSql = xSql & "     , 曜日背景色区分"
		xSql = xSql & "     , 休日設定フラグ"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , SUM(受注ﾌﾗｸﾞ) 受注店舗数"
		xSql = xSql & "     , COUNT(店舗CD) 取引店舗数"
		xSql = xSql & "     , SUM(受注件数) 受注件数"
		xSql = xSql & "     , SUM(受注金額) 受注金額"
		xSql = xSql & "     , 最終締時間"
		xSql = xSql & "     , ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             COUNT(企業CD) "
		xSql = xSql & "         FROM"
		xSql = xSql & "             ( "
		xSql = xSql & "                 SELECT"
		xSql = xSql & "                     WJ_受注照会.企業CD "
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    		xSql = xSql & "                     ,WJ_受注照会.配送ﾊﾟﾀｰﾝCD"
		End If
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "                     ,WJ_受注照会.ﾋﾟｯｷﾝｸﾞ日 "
        End If
		xSql = xSql & "                 FROM"
		xSql = xSql & "                     WJ_受注照会 "
		xSql = xSql & "                 WHERE"
		xSql = xSql & "                     SESSIONID = '" & Session.SessionID & "'"
		If Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU _
		   Or _
		   Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_KIGYO Then
			xSql = xSql & "                     AND 作成日時 = '" & Request.Form("apstrSysDate") & "'"
		Else
			xSql = xSql & "                     AND 作成日時 = '" & apstrSysDate & "'"
		End If
		xSql = xSql & "                     AND 日付 = WJ_受注照会_M.日付 "
		xSql = xSql & "                 GROUP BY"
		xSql = xSql & "                      WJ_受注照会.企業CD"
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    		xSql = xSql & "                     ,WJ_受注照会.配送ﾊﾟﾀｰﾝCD"
		End If
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "                     ,WJ_受注照会.ﾋﾟｯｷﾝｸﾞ日 "
        End If
		xSql = xSql & "             ) WJ_受注照会"
		xSql = xSql & "     ) 企業数"
		'発注コメント使用可能時のみ
		If CStr(Request("chkHattyuComment")) Then
			xSql = xSql & "     , MAX(発注コメント表示区分) "
		end if
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD "
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称 "
        End If		
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "                     ,ﾋﾟｯｷﾝｸﾞ日 "
        End If
		xSql = xSql & " FROM"
		xSql = xSql & "     WJ_受注照会 AS WJ_受注照会_M "
		xSql = xSql & " WHERE"
		xSql = xSql & "     SESSIONID = '" & Session.SessionID & "'"
		If Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU _
		   Or _
		   Cint(Request.Form("Phase")) = P_CON_PHASE_MODORU_KIGYO Then
			xSql = xSql & "     AND 作成日時 = '" & Request.Form("apstrSysDate") & "'" 
		Else
			xSql = xSql & "     AND 作成日時 = '" & apstrSysDate & "'" 
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "     日付"
		xSql = xSql & "     , 曜日"
		xSql = xSql & "     , 曜日背景色区分"
		xSql = xSql & "     , 休日設定フラグ"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 最終締時間"
        '配送パターン集約OFFの場合
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD "
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称 "
        End If
        'ﾋﾟｯｷﾝｸﾞ日検索の場合
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
			xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日 "
        End If
	End If

	'アクションログ作成
	Call asPutActionLog("検索実行：データ抽出",xSql)
	
	'【20220530保守調査用ここから】
	If Session("wk_ComCD") = "5100511" Or Session("wk_ComCD") = "15104141" Or Session("wk_ComCD") = "13102275" Or Session("wk_ComCD") = "20104953" Then
		Call csOutputLogTxt(-1, "【調査用】" & xSql, "Error", "tjf010調査用")
	End If
	'【20220530保守調査用ここまで】
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apLngMeisaiDataCount, apArrMeisaiData, False)
		Case SQL_NG
			Call asOutputLogTxt("afGetMeisaiData", "ajax.asp", xSql, "")
			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			asErrorHTML(P_CON_ERR_NODATA)
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
			Exit Function
	End Select

	'正常終了
	afGetMeisaiData = True

End Function
%>

<%
Sub asCreateHtml()
'************************************************************************
'*  関数名　　: asCreateHtml
'*  機能概要　: 明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'************************************************************************

	'ボタン生成
	Call asCreateHtml_Buttons()

	'件数部生成
	Call asCreateHtml_Information()

	'明細部生成
	Call asCreateHtml_Meisai()

	'メッセージ生成
	Call asCreateHtml_Message()

	'ボタン生成
	Call asCreateHtml_Buttons()

	'hidden項目の値設定
	Call asMakeHiddenHtml()

	'JavaScript関数の設定
	Call asMakeJavaScript_Ajax()

End Sub
%>

<%
Sub asMakeHiddenHtml()
'************************************************************************
'*  関数名　　　: asMakeHiddenHtml
'*  機能概要　　: 検索画面の値を保持するhidden項目
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev.12.6.15 新規作成 by 神田
'*	 　　　     : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'************************************************************************
Dim xDate
Dim xPdfDate

	xDate = apstrSysDate
	If Request.Form("apstrSysDate") <> "" Then
		xDate = Request.Form("apstrSysDate")
	End If

	xPdfDate = apstrSysDate
	If CStr(Request("hidPdfSysDate")) <> "" Then
		xPdfDate = CStr(Request("hidPdfSysDate"))
	End If
%>
	<script type="text/javascript">
	<!--
	    //明細引継項目
	    $('#hidapstrSysDate').val('<%= xDate %>'); 					    //ワーク作成日時[WJ_受注照会]
	    $('#hidPdfSysDate').val('<%= xPdfDate %>'); 					    //ワーク作成日時[SVJ_受注照会]
	    $('#hidCheckDate').val('<%= Request.Form("Date") %>'); 		    //明細部で選択した日付(カンマ編集)
	    $('#hidCheckKigyoCd').val('<%= Request.Form("KigyouCD") %>');     //明細部で選択した企業CD(カンマ編集)
	    $('#hidCheckSelectedKey').val('<%= Request("SelectedKey") %>');     //明細部で選択したキー項目(カンマ編集)
	    $('#hidCheckHaisoCd').val('<%= Request.Form("HaisoCD") %>');        //明細部で選択した配送パターンCD(カンマ編集)
	    $('#hidCheckPickingBi').val('<%= Request.Form("PickingBi") %>');    //明細部で選択したﾋﾟｯｷﾝｸﾞ日(カンマ編集)
	//-->
	</script>
<%
End Sub
%>

<%
Sub asCreateHtml_Message()
'************************************************************************
'*  関数名　　: asCreateHtml_Message
'*  機能概要　: 明細HTML生成(メッセージ)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.12.6.15 新規作成 by 神田
'************************************************************************
Dim xTableClass

	Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		Case G_CON_DEVICE_PC
			xTableClass = "tbl_ShokuzaiMeisai"
		Case Else
			xTableClass = "tbl_ShokuzaiMeisai_Tablet"
	End Select
%>
	<%'明細部(PDF出力時ﾛｰﾄﾞ用メッセージ表示のみ)%>
	<div id="divMeisaiForMessage"  class="<%= xTableClass %>"></div>
<%
End Sub
%>

<%
Sub asCreateHtml_Buttons()
'************************************************************************
'*  関数名　　: asCreateHtml_Buttons
'*  機能概要　: 明細HTML生成(ボタン)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'************************************************************************
%>
	<br />
	<table>
		<tr>
			<td>
			<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL%>" id="imgSubSelectAll" class="img_left img_button imgSubSelectAll" alt="全選択">
			<%Else%>
				<input type="button" value="全選択" style="width:80px; height:30px;" class="imgSubSelectAll">
			<%End If%>
			</td>
			<td>
			<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" id="imgSubSelectAllCancel" class="img_left img_button imgSubSelectAllCancel" alt="全選択解除">
			<%Else%>
				<input type="button" value="選択解除" style="width:90px; height:30px;padding:0px;" class="imgSubSelectAllCancel">
			<%End If%>
			</td>
			<td>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			</td>
			<td>
			<%Select Case cfGetDeviceType'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと%>
			<%Case G_CON_DEVICE_PC%>
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" id="imgSubDataPDF" class="img_left img_button imgSubDataPDF" alt="選択データ出力">
			<%Case G_CON_DEVICE_IPAD,G_CON_DEVICE_IPHONE,G_CON_DEVICE_ANDROID_TABLET%>
				<input type="button" value="選択データ出力" style="width:130px; height:30px;padding:0px;" class="imgSubDataPDF">
			<%End Select%>
			</td>
		<!--PCの場合、ダウンロードボタンを表示-->
		<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_DOWNLOAD%>" id="imgSubDownload" class="img_left img_button imgSubDownload" alt="ダウンロード">
			</td>
		<%End If%>

<%	'店舗別受注状況押下時 Or 企業選択された店舗選択画面に戻る押下時 のみ戻るボタン表示
	If Cint(Request("Phase")) = P_CON_PHASE_TENPOBETU _
	   Or _
	   (Cint(Request("Phase")) = P_CON_PHASE_MODORU_TENPO And CStr(Request("hidKigyoCheckDate")) <> "") Then
		If cfGetDeviceType <> G_CON_DEVICE_IPHONE Then '2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then」に書き換えること・書き換え後このコメントも消すこと
		'スマホ以外(PC/タブレット)%>
			<td>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			</td>
			<td>
<%		Else
		'スマホ%>
		</tr>
		<tr>
			<td colspan="4" align="left">
<%		End If%>
<%		If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" id="imgSubReturn" class="img_left img_button imgSubReturn" alt="戻る">
<%		Else%>
				<input type="button" value="戻る" style="width:80px; height:30px;" class="imgSubReturn">
<%		End If%>
			</td>
<%	End If%>
		</tr>
	</table>
	<br />
<%
End Sub
%>

<%
Sub asCreateHtml_Information()
'************************************************************************
'*  関数名　　: asCreateHtml_Information
'*  機能概要　: 明細HTML生成(件数等)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'************************************************************************
Dim xChkDenpyoText
Dim xRowSpan

	xChkDenpyoText = ""
	'納品日の場合、修正・追加伝票を含むor含まない
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		'修正・追加伝票を含まない
		xChkDenpyoText = "※修正・追加伝票を含まない。"
	Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
		If Not CStr(Request("chkDenpyo")) Then
		'修正・追加伝票を含まない
			xChkDenpyoText = "※修正・追加伝票を含まない。"
		Else
		'修正・追加伝票を含む
			xChkDenpyoText = "※修正・追加伝票を含む。"
		End If
	End Select


	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC
	'-------------------------
	'　PC端末
	'-------------------------%>
		<table>
			<tr>
				<td class="cell_header" style="width:auto">
					<nobr>件数</nobr>
				</td>
				<td class="cell_field">
					<nobr><%=apLngMeisaiDataCount%>件</nobr>
				</td>
<%			Select Case Cint(Request("rdoHidukeSitei"))
			Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
				<td>&nbsp;&nbsp;
					<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center" alt="休日設定">
					配送・締時間設定(臨時)での休日設定あり
				</td>
<%			End Select

			'科目CD
			If Request("SKamokuSelector") <> "0" Then%>
				<td class="forMessage">&nbsp;&nbsp;
					※科目で絞り込みされています。
				</td>
<%			End If

			If xChkDenpyoText <> "" Then
				'修正・追加伝票を含まない%>
				<td class="forMessage">&nbsp;&nbsp;
					<%= xChkDenpyoText %>
				</td>
<%			End If%>
			</tr>
		</table>
<%
	Case G_CON_DEVICE_SMARTPHONE,G_CON_DEVICE_TABLET
	'-------------------------
	'　スマホ・タブレット
	'-------------------------

		xRowSpan = 1
		If Request("SKamokuSelector") <> "0" Then
			xRowSpan = xRowSpan + 1
		End If
		If xChkDenpyoText <> "" Then
			Select Case cfGetDeviceTypeWithoutOS
			Case G_CON_DEVICE_SMARTPHONE
				xRowSpan = xRowSpan + 1
			End Select
		End If
%>
		<table>
			<tr>
				<td class="cell_header" rowspan="<%=xRowSpan%>" style="width:30px">
					<nobr>件数</nobr>
				</td>
				<td class="cell_field" rowspan="<%=xRowSpan%>" style="width:30px">
					<nobr><%=apLngMeisaiDataCount%>件</nobr>
				</td>
<%			Select Case Cint(Request("rdoHidukeSitei"))
			Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
				<td class="forMessage" style="color:Black">
					<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center" alt="休日設定">
					配送・締時間設定(臨時)での休日設定あり
				</td>
<%			End Select

			'科目CD
			If Request("SKamokuSelector") <> "0" Then%>
			</tr>
			<tr>
				<td class="forMessage">
					※科目で絞り込みされています。
				</td>
<%			End If

			If xChkDenpyoText <> "" Then
				Select Case cfGetDeviceTypeWithoutOS
				Case G_CON_DEVICE_SMARTPHONE%>
			</tr>
			<tr>
<%				End Select
				'修正・追加伝票を含まない%>
				<td class="forMessage">
					<%= xChkDenpyoText %>
				</td>
<%			End If%>

			</tr>
		</table>
<%	End Select

End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　: asCreateHtml_Meisai
'*  機能概要　: 明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'************************************************************************

	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH
		'検索実行
			Select Case Cint(Request("rdoShuturyokuTanni"))
				Case P_CON_SHUTURYOKUTANNI_KIGYOU
				'企業単位の明細表示
					Call asCreateHtml_Meisai_Kigyou()
				Case P_CON_SHUTURYOKUTANNI_TENPO
				'店舗単位の明細表示
					Call asCreateHtml_Meisai_Tenpo()
			End Select

			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If

		Case P_CON_PHASE_TENPOBETU, P_CON_PHASE_MODORU_TENPO
		'店舗単位の明細表示
			Call asCreateHtml_Meisai_Tenpo()

		Case P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO
		'企業単位の明細表示
			Call asCreateHtml_Meisai_Kigyou()

	End Select
%>
	<!-- ダウンロード押下時用 -->
	<input type="hidden" name="Phase" value="<%=P_CON_PHASE_SELECTCSV2%>">
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Kigyou()
'************************************************************************
'*  関数名　　: asCreateHtml_Meisai_Kigyou
'*  機能概要　: 明細HTML生成(企業単位検索時)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'*	 　　　　 : Rev 12.9.19  発注コメント機能追加 by tamura
'*	 　　　   : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'************************************************************************
	Dim xIdx
	Dim xBackColorClass
	Dim xJutyuKeyCSV
	Dim xImgKyuujitu
	Dim xColHaisoCD
	Dim xColHaisoNm
	Dim xColPickingBi
	Dim xchkSelectVal_Haiso
	Dim xchkSelectVal_Picking
    Dim xOld_Date
    xOld_Date = ""
    
	Select Case Cint(Request("Phase"))
	Case P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO
		Dim xDate
		Dim xKigyouCD
		Dim xIdx2
		Dim xChecked
		xDate     = Split(Request.Form("Date"),",")
		xKigyouCD = Split(Request.Form("KigyouCD"),",")
		'配送パターン集約OFFの場合
		If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            Dim xHaisoCD
		    xHaisoCD = Split(Request.Form("HaisoCD"),",")
		End If
		If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            Dim xPickingBi
		    xPickingBi = Split(Request.Form("PickingBi"),",")
        End If
	End Select

	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC
		xImgKyuujitu = "imgKyuujitu"
	End Select

    '配送CD、配送パターン名称の行番号設定
    If CStr(Request("chkHattyuComment")) Then
        '発注コメント使用可能時
        xColHaisoCD = 13
        xColHaisoNm = 14
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            '配送パターン集約OFFの場合
            xColPickingBi = 15
        Else
            xColPickingBi = 13
        End If
    Else
        xColHaisoCD = 12
        xColHaisoNm = 13
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            '配送パターン集約OFFの場合
            xColPickingBi = 14
        Else
            xColPickingBi = 12
        End If
    End If

	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET
		'PC、タブレットの場合
		Select Case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_PC%>
			<table>
<%		Case G_CON_DEVICE_TABLET%>
			<table style="width:100%">
<%		End Select%>
<!--明細ヘッダ-->
			<tr>
				<td class="cell_header cell_center" colspan=2>
					<%If( afGetHidukeTitle() = "受注日" )Then%>
						<% = apstrLabelJuchubi %>
					<%Else%>
						<% = apstrLabelNohinbi %>
					<%End If%>
				</td>
<%			Select Case Cint(Request("rdoHidukeSitei"))
				Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
				<td class="cell_header cell_center">
					休日設定
				</td>
<%			End Select%>
				<td class="cell_header cell_center">
					選択
				</td>
				<td class="cell_header cell_center">
					企業コード
				</td>
				<td class="cell_header cell_center">
					企業名
				</td>
				<td class="cell_header cell_center">
					受注状況<br />受注店／取引店
				</td>
				<td class="cell_header cell_center">
					受注件数
				</td>
				<td class="cell_header cell_center">
					受注金額
				</td>
				<td class="cell_header cell_center">
					最終締時間
				</td>
			<%'発注コメント使用可能時のみ%>
			<%If CStr(Request("chkHattyuComment")) Then%>
				<td class="cell_header cell_center">
					発注コメント
				</td>
			<%end if%>
			<%'配送パターン集約OFFの場合%>
			<%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
				<td class="cell_header cell_center">
					配送パターン
				</td>
			<%End If%>
			<%'ﾋﾟｯｷﾝｸﾞ日検索の場合%>
	        <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
				<td class="cell_header cell_center">
					ﾋﾟｯｷﾝｸﾞ日
				</td>
            <%End If%>
			</tr>
<!--明細-->
<%			For xIdx = 0 to ubound(apArrMeisaiData,2) %>
				<tr>
					<!--納品日-->
<%					If Cstr(xOld_Date) <> CStr(apArrMeisaiData(0,xIdx)) Then
                        '前レコードと日付が違う場合%>
						<!--日付-->
						<td class="cell_header cell_center" rowspan=<%=apArrMeisaiData(11,xIdx)%>>
							<%=apArrMeisaiData(0,xIdx)%>
						</td>
						<!--曜日-->
<%						Select Case Clng(apArrMeisaiData(2,xIdx))
						Case P_CON_DOYOUBI
							xBackColorClass = "doyoubi"
						Case P_CON_NITISHUKUSAIJITU
							xBackColorClass = "kyuujitu"
						Case Else
							xBackColorClass = ""
						End Select%>
						<td class="cell_header cell_center <%=xBackColorClass%>" rowspan=<%=apArrMeisaiData(11,xIdx)%>>
							<%=apArrMeisaiData(1,xIdx)%>
						</td>
<%						'休日設定
						Select Case Cint(Request("rdoHidukeSitei"))
						Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
							<td class="cell_field cell_center" rowspan=<%=apArrMeisaiData(11,xIdx)%>>
<%							If Clng(apArrMeisaiData(3,xIdx)) = 1 Then%>
									<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center img_button <%=xImgKyuujitu%>" alt="休日設定">
<%							End If%>
							</td>
<%						End Select
					End If
					'選択
					Select Case Cint(Request("Phase"))
					Case P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO
						xChecked = ""
						xchkSelectVal_Picking = "0000/00/00"
						If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
						    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
    					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
						        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
						    End If
						End If
						For xIdx2 = 0 To Ubound(xDate)
                            If Not CStr(Request("chkHaisoSyuyakuFlg")) and Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                '配送パターン集約OFF＆ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                                '配送パターン集約OFFの場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                'ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            Else
							    If xDate(xIdx2) & xKigyouCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
							End If
						Next
					Case Else
						xChecked = "checked"
					End Select
					
					'チェックボックスのValue値設定
					xchkSelectVal_Haiso = "0000"
					xchkSelectVal_Picking = "0000/00/00"
					If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
					    '配送パターン集約OFFの場合
                        xchkSelectVal_Haiso = Right("0000" & apArrMeisaiData(xColHaisoCD,xIdx), 4)
                    End If
					If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
					    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
                            xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
                        End If
                    End If
%>
					<td class="cell_field cell_center">
					    <input type="checkbox" class="chkSelect" name="chkSelect[]" value="<%=apArrMeisaiData(0,xIdx)%><%=xchkSelectVal_Haiso%><%=xchkSelectVal_Picking%><%=apArrMeisaiData(4,xIdx)%>" <%=xChecked%>/>
					</td>
					<!--企業コード-->
					<td class="cell_field cell_right">
						<%=apArrMeisaiData(4,xIdx)%>
					</td>
					<!--企業名-->
					<td class="cell_field cell_left">
						<%=apArrMeisaiData(5,xIdx)%>
					</td>
					<!--受注状況-->
					<td class="cell_field cell_center">
<%						If Clng(apArrMeisaiData(6,xIdx)) <> 0 Then
							If xJutyuKeyCSV <> "" Then
								xJutyuKeyCSV = xJutyuKeyCSV & ","
							End If
						    xJutyuKeyCSV = xJutyuKeyCSV & apArrMeisaiData(0,xIdx) & xchkSelectVal_Haiso & xchkSelectVal_Picking & apArrMeisaiData(4,xIdx)
						End If
%>
						<%=apArrMeisaiData(6,xIdx) & "/" & apArrMeisaiData(7,xIdx)%>
					</td>
					<!--受注件数-->
					<td class="cell_field cell_right">
						<%=afFormatNumber(apArrMeisaiData(8,xIdx))%>
					</td>
					<!--受注金額-->
					<td class="cell_field cell_right">
						<%=afFormatNumber(apArrMeisaiData(9,xIdx))%>
					</td>
					<!--最終締時間-->
					<td class="cell_field cell_center">
						<%=apArrMeisaiData(10,xIdx)%>
					</td>
				<%'発注コメント使用可能時のみ%>
				<%If CStr(Request("chkHattyuComment")) Then%>
					<!--発注コメント-->
					<%select case cint(apArrMeisaiData(12,xIdx))%>
					<%case 1%>
						<td class="cell_field cell_center">
							&nbsp;
						</td>
					<%case 2%>
						<td class="cell_field cell_center">
							有
						</td>
					<%case else%>
						<td class="cell_field cell_center cell_field_HattyuComment_Disable">
							&nbsp;
						</td>
					<%End Select%>
				<%end if%>
			    <%'配送パターン集約OFFの場合%>
			    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
					<!--配送パターン-->
					<%If Trim(CStr(apArrMeisaiData(xColHaisoNm,xIdx))) = "" Then %>
					    <td class="cell_field cell_left cell_field_HattyuComment_Disable">
					    &nbsp;
					<%Else %>
					    <td class="cell_field cell_left">
						<%=apArrMeisaiData(xColHaisoNm,xIdx)%>
					<%End If %>
					</td>
                <%End If %>
			    <%'ﾋﾟｯｷﾝｸﾞ日検索の場合%>
	            <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
					<%If Trim(CStr(apArrMeisaiData(xColPickingBi,xIdx))) = "" Then %>
					    <td class="cell_field cell_left cell_field_HattyuComment_Disable">
					    &nbsp;
					<%Else %>
					    <td class="cell_field cell_left">
					    <%=apArrMeisaiData(xColPickingBi,xIdx)%>
					<%End If %>
				    </td>
                <%End If%>
				</tr>
<%			xOld_Date = apArrMeisaiData(0,xIdx)
            Next%>
		</table>
<%
	Case G_CON_DEVICE_SMARTPHONE
		'スマートフォンの場合
%>
		<table style="width:100%">
<!--明細-->
<%			For xIdx = 0 to ubound(apArrMeisaiData,2) %>
				<tr>
					<!--納品日-->
<%					If Cstr(xOld_Date) <> CStr(apArrMeisaiData(0,xIdx)) Then%>
						<table style="width:100%">
							<tr>
								<!--日付-->
								<td class="cell_header cell_center">
									<nobr>
									<%If( afGetHidukeTitle() = "受注日" )Then%>
										<% = apstrLabelJuchubi %>
									<%Else%>
										<% = apstrLabelNohinbi %>
									<%End If%>
									 : <%=apArrMeisaiData(0,xIdx)%></nobr>
								</td>
								<!--曜日-->
<%								Select Case Clng(apArrMeisaiData(2,xIdx))
								Case P_CON_DOYOUBI
									xBackColorClass = "doyoubi"
								Case P_CON_NITISHUKUSAIJITU
									xBackColorClass = "kyuujitu"
								Case Else
									xBackColorClass = ""
								End Select%>
								<td class="cell_header cell_center <%=xBackColorClass%>" style="width:20px">
									<%=apArrMeisaiData(1,xIdx)%>
								</td>
<%								'休日設定
								Select Case Cint(Request("rdoHidukeSitei"))
								Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
									<td class="cell_field cell_center" style="width:30px">
<%									If Clng(apArrMeisaiData(3,xIdx)) = 1 Then%>
											<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center img_button" alt="休日設定">
<%									End If%>
									</td>
<%								End Select%>
							</tr>
						<tr>
<%					End If
					'選択
					Select Case Cint(Request("Phase"))
					Case P_CON_PHASE_MODORU, P_CON_PHASE_MODORU_KIGYO
						xChecked = ""
						xchkSelectVal_Picking = "0000/00/00"
						If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
						    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
    					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
						        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
						    End If
						End If
						For xIdx2 = 0 To Ubound(xDate)
                            If Not CStr(Request("chkHaisoSyuyakuFlg")) and Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                '配送パターン集約OFF＆ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                                '配送パターン集約OFFの場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                'ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            Else
							    If xDate(xIdx2) & xKigyouCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
							End If
						Next
					Case Else
						xChecked = "checked"
					End Select

					'セレクトボックスのValue値設定
					xchkSelectVal_Haiso = "0000"
					xchkSelectVal_Picking = "0000/00/00"
					If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
					    '配送パターン集約OFFの場合
                        xchkSelectVal_Haiso = Right("0000" & apArrMeisaiData(xColHaisoCD,xIdx), 4)
                    End If
					If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
					    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
                            xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
                        End If
                    End If
%>
				<table style="width:100%" class="cell_field">
				<tr>
					<td style="width:20px">
						<input type="checkbox" class="chkSelect" name="chkSelect[]" value="<%=apArrMeisaiData(0,xIdx)%><%=xchkSelectVal_Haiso%><%=xchkSelectVal_Picking%><%=apArrMeisaiData(4,xIdx)%>" <%=xChecked%>/>
					</td>
					<!--詳細表示ボタン-->
					<td align="left" style="width:40px">
						<button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
						<span id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</span>
						</button>
					</td>
					<!--企業名-->
					<td>
						<table style="width:100%">
							<tr><td class="tdDenInfoHeader" align="left">企業名</td></tr>
							<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(5,xIdx)%></td></tr>
						</table>
			            <%'配送パターン集約OFFの場合%>
			            <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
						    <table style="width:100%">
							    <tr><td class="tdDenInfoHeader" align="left">配送パターン名</td></tr>
							    <tr><td class="tdDenInfoField"  align="left">
    						            <%=apArrMeisaiData(xColHaisoNm,xIdx)%>
							        </td></tr>
						    </table>
            			<%End If%>
            			<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
            			    <%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
						    <table style="width:100%">
							    <tr><td class="tdDenInfoHeader" align="left">ﾋﾟｯｷﾝｸﾞ日</td></tr>
							    <tr><td class="tdDenInfoField"  align="left">
    						            <%=apArrMeisaiData(xColPickingBi,xIdx)%>
							        </td></tr>
						    </table>
            			<%End If%>
					</td>
					<!--受注状況-->
					<td align="right" width="50px">
<%						If Clng(apArrMeisaiData(6,xIdx)) <> 0 Then
							If xJutyuKeyCSV <> "" Then
								xJutyuKeyCSV = xJutyuKeyCSV & ","
							End If
						    xJutyuKeyCSV = xJutyuKeyCSV & apArrMeisaiData(0,xIdx) & xchkSelectVal_Haiso & xchkSelectVal_Picking & apArrMeisaiData(4,xIdx)
						End If
%>
						<table style="width:100%">
							<tr><td class="tdDenInfoHeader" align="left">受注状況</td></tr>
							<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(6,xIdx) & "/" & apArrMeisaiData(7,xIdx)%></td></tr>
						</table>
					</td>
				</tr>
				<!--隠れている部分↓↓↓-->
				<tr>
					<td colspan="4">
						<div id="divDenpyou_<%=xIdx%>" style="display:none;">
						<table width="100%">
							<tr>
								<td><hr size="1"></td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">企業コード</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(4,xIdx)%></td></tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">受注件数</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=afFormatNumber(apArrMeisaiData(8,xIdx))%></td></tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">受注金額</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=afFormatNumber(apArrMeisaiData(9,xIdx))%></td></tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">最終締時間</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(10,xIdx)%></td></tr>
									</table>
								</td>
							</tr>
						<%'発注コメント使用可能時のみ%>
						<%If CStr(Request("chkHattyuComment")) Then%>
							<%if cint(apArrMeisaiData(12,xIdx)) > 0 then%>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">発注コメント</td></tr>
										<tr>
											<td class="tdDenInfoField"  align="left">
												<%if cint(apArrMeisaiData(12,xIdx)) = 2 then%>
													有
												<%else%>
													無
												<%end if%>
											</td>
										</tr>
									</table>
								</td>
							</tr>
							<%end if%>
						<%end if%>
						</table>
						</div>
					</td>
				</tr>
				</table>
<%			xOld_Date = apArrMeisaiData(0,xIdx)
            Next%>
		</table>
<%
	End Select
%>

	<input type="hidden" id="hidJutyuKeyCSV"         value="<%=xJutyuKeyCSV%>">

<script type="text/javascript">
    //企業単位の場合、店舗別受注状況ボタン・受注内容表示ボタン表示
    $(function() {
        $("#imgTenpobetu").show();
        $('#imgJuchuNaiyou').show();
        $('#hidModoruPhase').val('<%= P_CON_PHASE_MODORU_KIGYO %>'); //戻るときのphase

        //企業明細画面である
        $('#hidDisplayMode').val('0');
    });
</script>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Tenpo()
'************************************************************************
'*  関数名　　: asCreateHtml_Meisai_Tenpo
'*  機能概要　: 明細HTML生成(店舗単位検索時)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'*	 　　　　 : Rev 12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'************************************************************************
	Dim xIdx
	Dim xBackColorClass
	Dim xJutyuKeyCSV
	Dim xBeforeDate
	Dim xBeforeKigyoCD
	Dim xImgKyuujitu
	Dim xDate
	Dim xKigyouCD
	Dim xIdx2
	Dim xChecked
	Dim xColHaisoCD
	Dim xColHaisoNm
	Dim xColPickingBi
	Dim xchkSelectVal_Haiso
	Dim xchkSelectVal_Picking

	Select Case Cint(Request("Phase"))
	Case P_CON_PHASE_MODORU_TENPO
		xDate     = Split(Request.Form("Date"),",")
		xKigyouCD = Split(Request.Form("KigyouCD"),",")
		'配送パターン集約OFFの場合
		If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            Dim xHaisoCD
		    xHaisoCD = Split(Request.Form("HaisoCD"),",")
		End If
		If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            Dim xPickingBi
		    xPickingBi = Split(Request.Form("PickingBi"),",")
        End If
	End Select

	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC
		xImgKyuujitu = "imgKyuujitu"
	End Select

    '配送CD、配送パターン名称の行番号設定
    If CStr(Request("chkHattyuComment")) Then
        '発注コメント使用可能時
        xColHaisoCD = 13
        xColHaisoNm = 14
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            '配送パターン集約OFFの場合
            xColPickingBi = 15
        Else
            xColPickingBi = 13
        End If
    Else
        xColHaisoCD = 12
        xColHaisoNm = 13
        If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
            '配送パターン集約OFFの場合
            xColPickingBi = 14
        Else
            xColPickingBi = 12
        End If
    End If

	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET
		'PC、タブレットの場合
		Select Case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_PC%>
			<table>
		<%Case G_CON_DEVICE_TABLET%>
			<table style="width:100%">
		<%End Select%>
	<!--明細ヘッダ-->
			<tr>
				<td class="cell_header cell_center" colspan=2>
					<%If( afGetHidukeTitle() = "受注日" )Then%>
						<% = apstrLabelJuchubi %>
					<%Else%>
						<% = apstrLabelNohinbi %>
					<%End If%>
				</td>
<%				Select Case Cint(Request("rdoHidukeSitei"))
				Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
				<td class="cell_header cell_center">
					休日設定
				</td>
<%				End Select%>
				<td class="cell_header cell_center">
					選択
				</td>
				<td class="cell_header cell_center">
					企業コード
				</td>
				<td class="cell_header cell_center">
					企業名
				</td>
				<td class="cell_header cell_center">
					店舗コード
				</td>
				<td class="cell_header cell_center">
					店舗名
				</td>
				<td class="cell_header cell_center">
					受注状況
				</td>
				<td class="cell_header cell_center">
					受注件数
				</td>
				<td class="cell_header cell_center">
					受注金額
				</td>
				<%'発注コメント使用可能時のみ%>
				<%If CStr(Request("chkHattyuComment")) Then%>
					<td class="cell_header cell_center">
						発注コメント
					</td>
				<%end if%>
			    <%'配送パターン集約OFFの場合%>
			    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
				    <td class="cell_header cell_center">
					    配送パターン
				    </td>
                <%End If %>
			    <%'ﾋﾟｯｷﾝｸﾞ日検索の場合%>
	            <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
				    <td class="cell_header cell_center">
					    ﾋﾟｯｷﾝｸﾞ日
				    </td>
                <%End If%>
			</tr>
<!--明細-->
<%
			For xIdx = 0 to ubound(apArrMeisaiData,2)%>
				<tr>
					<!--納品日-->
<%					If xBeforeDate <> apArrMeisaiData(0,xIdx) Then
						xBeforeDate = apArrMeisaiData(0,xIdx)%>
						<!--日付-->
						<td class="cell_header cell_center" rowspan=<%=apArrMeisaiData(11,xIdx)%> nowrap>
							<%=apArrMeisaiData(0,xIdx)%>
						</td>
						<!--曜日-->
<%						Select Case Clng(apArrMeisaiData(2,xIdx))
						Case P_CON_DOYOUBI
							xBackColorClass = "doyoubi"
						Case P_CON_NITISHUKUSAIJITU
							xBackColorClass = "kyuujitu"
						Case Else
							xBackColorClass = ""
						End Select%>
						<td class="cell_header cell_center <%=xBackColorClass%>" rowspan=<%=apArrMeisaiData(11,xIdx)%>>
							<%=apArrMeisaiData(1,xIdx)%>
						</td>
<%						'休日設定
						Select Case Cint(Request("rdoHidukeSitei"))
						Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
						<td class="cell_field cell_center" rowspan=<%=apArrMeisaiData(11,xIdx)%>>
<%							If Clng(apArrMeisaiData(3,xIdx)) = 1 Then%>
								<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center img_button <%=xImgKyuujitu%>" alt="休日設定">
<%							End If%>
						</td>
<%						End Select
					End If
					'選択
					Select Case Cint(Request("Phase"))
					Case P_CON_PHASE_MODORU_TENPO
						xChecked = ""
						xchkSelectVal_Picking = "0000/00/00"
						If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
						    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
    					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
						        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
						    End If
						End If
						For xIdx2 = 0 To Ubound(xDate)
                            If Not CStr(Request("chkHaisoSyuyakuFlg")) and Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                '配送パターン集約OFF＆ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                                '配送パターン集約OFFの場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                'ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
							Else
							    If xDate(xIdx2) & xKigyouCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
							End If
						Next
					Case Else
						xChecked = "checked"
					End Select
					
					'セレクトボックスのValue値設定
					xchkSelectVal_Haiso = "0000"
					xchkSelectVal_Picking = "0000/00/00"
					If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
					    '配送パターン集約OFFの場合
                        xchkSelectVal_Haiso = Right("0000" & apArrMeisaiData(xColHaisoCD,xIdx), 4)
                    End If
					If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
					    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
					        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
					    End If
                    End If
%>
					<td class="cell_field cell_center">
						<input type="checkbox" class="chkSelect" name="chkSelect[]" value="<%=apArrMeisaiData(0,xIdx)%><%=xchkSelectVal_Haiso%><%=xchkSelectVal_Picking%><%=apArrMeisaiData(4,xIdx)%>_<%=apArrMeisaiData(6,xIdx)%>" <%= xChecked %>/>
					</td>
					<!--企業コード-->
					<td class="cell_field cell_right">
						<%=apArrMeisaiData(4,xIdx)%>
					</td>
					<!--企業名-->
					<td class="cell_field cell_left">
						<%=apArrMeisaiData(5,xIdx)%>
					</td>
					<!--店舗コード-->
					<td class="cell_field cell_right">
						<%=apArrMeisaiData(6,xIdx)%>
					</td>
					<!--店舗名-->
					<td class="cell_field cell_left">
						<%=apArrMeisaiData(7,xIdx)%>
					</td>
					<!--受注状況-->
					<td class="cell_field cell_center">
<%						If apArrMeisaiData(8,xIdx) = "○" Then
							If xJutyuKeyCSV <> "" Then
								xJutyuKeyCSV = xJutyuKeyCSV & ","
							End If
							xJutyuKeyCSV = xJutyuKeyCSV & apArrMeisaiData(0,xIdx) & xchkSelectVal_Haiso & xchkSelectVal_Picking & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx)
						End If
%>
						<%=apArrMeisaiData(8,xIdx)%>
					</td>
					<!--受注件数-->
					<td class="cell_field cell_right">
						<%=afFormatNumber(apArrMeisaiData(9,xIdx))%>
					</td>
					<!--受注金額-->
					<td class="cell_field cell_right">
						<%=afFormatNumber(apArrMeisaiData(10,xIdx))%>
					</td>
				<%'発注コメント使用可能時のみ%>
				<%If CStr(Request("chkHattyuComment")) Then%>
					<!--発注コメント-->
					<%select case cint(apArrMeisaiData(12,xIdx))%>
					<%case 1%>
						<td class="cell_field cell_center">
							&nbsp;
						</td>
					<%case 2%>
						<td class="cell_field cell_center">
							有
						</td>
					<%case else%>
						<td class="cell_field cell_center cell_field_HattyuComment_Disable">
							&nbsp;
						</td>
					<%End Select%>
				<%end if%>
		        <%'配送パターン集約OFFの場合%>
		        <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
				    <!--配送パターン-->
					<%If Trim(CStr(apArrMeisaiData(xColHaisoNm,xIdx))) = "" Then %>
					    <td class="cell_field cell_left cell_field_HattyuComment_Disable">
					    &nbsp;
					<%Else %>
					    <td class="cell_field cell_left">
						<%=apArrMeisaiData(xColHaisoNm,xIdx)%>
					<%End If %>
					</td>
                <%End If%>
		        <%'ﾋﾟｯｷﾝｸﾞ日検索の場合%>
                <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
					<%If Trim(CStr(apArrMeisaiData(xColPickingBi,xIdx))) = "" Then %>
					    <td class="cell_field cell_left cell_field_HattyuComment_Disable">
					    &nbsp;
					<%Else %>
			            <td class="cell_field cell_center">
				        <%=apArrMeisaiData(xColPickingBi,xIdx)%>
					<%End If %>
			        </td>
                <%End If%>
				</tr>
<%			Next%>
			</table>
<%
	Case G_CON_DEVICE_SMARTPHONE
		'スマートフォンの場合
%>
		<table style="width:100%">
<!--明細-->
<%			For xIdx = 0 to ubound(apArrMeisaiData,2)%>
				<tr>
					<!--納品日-->
<%					If xBeforeDate <> apArrMeisaiData(0,xIdx) Then
						xBeforeDate = apArrMeisaiData(0,xIdx)
						xBeforeKigyoCD = 0%>
						</table>
						<table style="width:100%">
						<tr>
						<!--日付-->
						<td class="cell_header cell_center">
							<%If( afGetHidukeTitle() = "受注日" )Then%>
								<% = apstrLabelJuchubi %>
							<%Else%>
								<% = apstrLabelNohinbi %>
							<%End If%>
							 : <%=apArrMeisaiData(0,xIdx)%>
						</td>
						<!--曜日-->
<%						Select Case Clng(apArrMeisaiData(2,xIdx))
						Case P_CON_DOYOUBI
							xBackColorClass = "doyoubi"
						Case P_CON_NITISHUKUSAIJITU
							xBackColorClass = "kyuujitu"
						Case Else
							xBackColorClass = ""
						End Select%>
						<td class="cell_header cell_center <%=xBackColorClass%>">
							<%=apArrMeisaiData(1,xIdx)%>
						</td>
<%						'休日設定
						Select Case Cint(Request("rdoHidukeSitei"))
						Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI%>
						<td class="cell_field cell_center">
<%							If Clng(apArrMeisaiData(3,xIdx)) = 1 Then%>
								<img src="<%=G_CON_IMG_BTN_HOLIDAY_SETTING%>" class="img_center img_button" alt="休日設定">
<%							End If%>
						</td>
<%						End Select
					End If%>
<%					If Clng(xBeforeKigyoCD) <> Clng(apArrMeisaiData(4,xIdx)) Then
						xBeforeKigyoCD = apArrMeisaiData(4,xIdx)%>
						</table>
						<table style="width:100%">
						<tr>
						<!--企業コード＆企業名-->
						<td class="cell_header cell_left kigyou_header_Color">
							<%=apArrMeisaiData(4,xIdx)%>：<%=apArrMeisaiData(5,xIdx)%>
						</td>
<%
					End If%>
			<table style="width:100%" class="cell_field">
				<tr>
					<!--選択-->
<%					'選択
					Select Case Cint(Request("Phase"))
					Case P_CON_PHASE_MODORU_TENPO
						xChecked = ""
						xchkSelectVal_Picking = "0000/00/00"
						If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
						    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
    					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
						        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
						    End If
						End If
						For xIdx2 = 0 To Ubound(xDate)
                            If Not CStr(Request("chkHaisoSyuyakuFlg")) and Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                '配送パターン集約OFF＆ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                                '配送パターン集約OFFの場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xHaisoCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & apArrMeisaiData(xColHaisoCD,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
                            ElseIf Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                                'ﾋﾟｯｷﾝｸﾞ日で検索の場合
							    If xDate(xIdx2) & xKigyouCD(xIdx2) & xPickingBi(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) & xchkSelectVal_Picking Then
								    xChecked = "checked"
								    Exit For
							    End If
							Else
							    If xDate(xIdx2) & xKigyouCD(xIdx2) = apArrMeisaiData(0,xIdx) & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx) Then
								    xChecked = "checked"
								    Exit For
							    End If
							End If
						Next
					Case Else
						xChecked = "checked"
					End Select
					
					'セレクトボックスのValue値設定
					xchkSelectVal_Haiso = "0000"
					xchkSelectVal_Picking = "0000/00/00"
					If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
					    '配送パターン集約OFFの場合
                        xchkSelectVal_Haiso = Right("0000" & apArrMeisaiData(xColHaisoCD,xIdx), 4)
                    End If
					If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
					    If apArrMeisaiData(xColPickingBi,xIdx) <> "" Then
					        'ﾋﾟｯｷﾝｸﾞ日検索かつﾋﾟｯｷﾝｸﾞ日が空白でない場合
					        xchkSelectVal_Picking = apArrMeisaiData(xColPickingBi,xIdx)
					    End If
                    End If
%>
					<td style="width:20px">
						<input type="checkbox" class="chkSelect" name="chkSelect[]" value="<%=apArrMeisaiData(0,xIdx)%><%=xchkSelectVal_Haiso%><%=xchkSelectVal_Picking%><%=apArrMeisaiData(4,xIdx)%>_<%=apArrMeisaiData(6,xIdx)%>" <%= xChecked %>/>
					</td>
					<!--詳細表示ボタン-->
					<td align="left" style="width:40px">
						<button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
						<span id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</span>
						</button>
					</td>
					<!--店舗名-->
					<td>
						<table style="width:100%">
							<tr><td class="tdDenInfoHeader" align="left">店舗名</td></tr>
							<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(7,xIdx)%></td></tr>
						</table>
			            <%'配送パターン集約OFFの場合%>
			            <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
						    <table style="width:100%">
							    <tr><td class="tdDenInfoHeader" align="left">配送パターン名</td></tr>
							    <tr><td class="tdDenInfoField"  align="left">
    						            <%=apArrMeisaiData(xColHaisoNm,xIdx)%>
							        </td></tr>
						    </table>
            			<%End If%>
            			<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then %>
						    <table style="width:100%">
							    <tr><td class="tdDenInfoHeader" align="left">ﾋﾟｯｷﾝｸﾞ日</td></tr>
							    <tr><td class="tdDenInfoField"  align="left">
    						            <%=apArrMeisaiData(xColPickingBi,xIdx)%>
							        </td></tr>
						    </table>
            			<%End If%>
					</td>
					<!--受注状況-->
					<td align="right" width="50px">
<%						If apArrMeisaiData(8,xIdx) = "○" Then
							If xJutyuKeyCSV <> "" Then
								xJutyuKeyCSV = xJutyuKeyCSV & ","
							End If
							xJutyuKeyCSV = xJutyuKeyCSV & apArrMeisaiData(0,xIdx) & xchkSelectVal_Haiso & xchkSelectVal_Picking & apArrMeisaiData(4,xIdx) & "_" & apArrMeisaiData(6,xIdx)
						End If
%>
						<table style="width:100%">
							<tr><td class="tdDenInfoHeader" align="center">受注<br />状況</td></tr>
							<tr><td class="tdDenInfoField"  align="center"><%=apArrMeisaiData(8,xIdx)%></td></tr>
						</table>
					</td>
				</tr>
				<!--隠れている部分↓↓↓-->
				<tr>
					<td colspan="4">
						<div id="divDenpyou_<%=xIdx%>" style="display:none;">
						<table width="100%">
							<tr>
								<td><hr size="1"></td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">店舗コード</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=apArrMeisaiData(6,xIdx)%></td></tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">受注件数</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=afFormatNumber(apArrMeisaiData(9,xIdx))%></td></tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">受注金額</td></tr>
										<tr><td class="tdDenInfoField"  align="left"><%=afFormatNumber(apArrMeisaiData(10,xIdx))%></td></tr>
									</table>
								</td>
							</tr>
						<%'発注コメント使用可能時のみ%>
						<%If CStr(Request("chkHattyuComment")) Then%>
							<%if cint(apArrMeisaiData(12,xIdx)) > 0 then%>
							<tr>
								<td>
									<table align="right" style="width:100%">
										<tr><td class="tdDenInfoHeader" align="left">発注コメント</td></tr>
										<tr>
											<td class="tdDenInfoField"  align="left">
											<%if cint(apArrMeisaiData(12,xIdx)) = 2 then%>
												有
											<%else%>
												無
											<%end if%>
											</td>
										</tr>
									</table>
								</td>
							</tr>
							<%end if%>
						<%end if%>
						</table>
						</div>
					</td>
				</tr>
				</table>
<%			Next%>
			</table>
<%
	End Select
%>

<script type="text/javascript">
    $(function() {
        //受注内容ボタン表示
        $('#imgJuchuNaiyou').show();
        $('#hidModoruPhase').val('<%= P_CON_PHASE_MODORU_TENPO %>'); //戻るときのphase

        //店舗明細画面である
        $('#hidDisplayMode').val('1');
    });
</script>

		<input type="hidden" id="hidJutyuKeyCSV" value="<%=xJutyuKeyCSV%>">
<%
End Sub
%>

<%
Sub asCreatePdfMeisaiHtml()
'************************************************************************
'*  関数名　　: asCreatePdfMeisaiHtml()
'*  機能概要　: PDF明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.15 新規作成 by 神田
'************************************************************************

	'ボタン生成
	Call asCreatePdfHtml_Buttons(0)

	'緑枠生成
	Call asCreatePdfHtml_Information()

	'明細生成
	Call asCreatePdfHtml_Meisai()

	'ボタン生成
	Call asCreatePdfHtml_Buttons(1)

	'hidden項目の値設定
	Call asMakeHiddenHtml()

	'JavaScript関数の設定
	Call asMakeJavaScript_Ajax()
%>
<script type="text/javascript">
<!--
	$(function () {
	<%	If Cint(Request("Phase")) = P_CON_PHASE_HYOUJI Then%>
		//明細部クリア
		$('#divMeisai').html('');
	<%	End If%>

		if ($('#hidCheckKigyoCd').val()=='' && $('#hidKigyoCheckDate').val()==''){
			//戻るボタン非表示
			$('.imgSubReturnMeisai').hide();
		}

		//受注内容表示ボタンを非表示に
		$('#hidJuchuNaiyouFlag').val('0');

		//受注内容表示画面である
		$('#hidDisplayMode').val('2');
	});
//-->
</script>
<%
End Sub
%>

<%
Sub asCreatePdfHtml_Buttons(vFlag)
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Buttons
'*  機能概要　: PDF明細HTML生成(ボタン)
'*  引数　　　: vFlag:0[上に表示させる] / 1[下に表示させる]
'*  備考　　　:
'*  更新履歴　: Rev 12.5.15 新規作成 by 神田
'************************************************************************
%>
	<br />
	<table>
		<tr>
<%	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_PC%>
			<td>
<%				'次のデータ・前のデータ
				Call asCreatePdfHtml_Buttons_Page()%>
			</td>
			<td>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			</td>
<%	End Select%>
			<td>
<%				'出力系・戻る
				Call asCreatePdfHtml_Buttons_OutputAndBack()%>
			</td>
		</tr>
	</table>
	<br />
<%	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_TABLET, G_CON_DEVICE_SMARTPHONE
		If CStr(vFlag) = "1" Then%>
	<table width="100%">
		<tr>
			<td>
<%				'次のデータ・前のデータ
				Call asCreatePdfHtml_Buttons_Page()%>
			</td>
		</tr>
	</table>
<%		End If
	End Select%>

<%
End Sub
%>

<%
Sub asCreatePdfHtml_Buttons_Page()
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Buttons_Page
'*  機能概要　: PDF明細HTML生成(ボタン[次のデータ・前のデータ])
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.5.15 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xSelectIndex
Dim xPrev_BreakDate
Dim xPrev_BreakKey
Dim xNext_BreakDate
Dim xNext_BreakKey
Dim xPrev_Class
Dim xNext_Class
Dim xTableWidth

	For xIdx = 0 To Ubound(apstrPdfMeisaiKey, 2)
		If CStr(apstrBreakDate) = CStr(apstrPdfMeisaiKey(0, xIdx)) _
		   And _
		   CStr(apstrBreakKey) = CStr(apstrPdfMeisaiKey(1, xIdx)) Then
			xSelectIndex = xIdx
			Exit For
		End If
	Next

	'初期値
	xPrev_BreakDate = ""
	xPrev_BreakKey  = ""
	xNext_BreakDate = ""
	xNext_BreakKey  = ""
	xPrev_Class     = "nodisp"
	xNext_Class     = "nodisp"

	If xSelectIndex > 0 Then
		'前のデータ
		xPrev_BreakDate = CStr(apstrPdfMeisaiKey(0, xSelectIndex - 1))
		xPrev_BreakKey  = CStr(apstrPdfMeisaiKey(1, xSelectIndex - 1))
		xPrev_Class     = ""
	End If

	If xSelectIndex < Ubound(apstrPdfMeisaiKey, 2) Then
		'次のデータ
		xNext_BreakDate = CStr(apstrPdfMeisaiKey(0, xSelectIndex + 1))
		xNext_BreakKey  = CStr(apstrPdfMeisaiKey(1, xSelectIndex + 1))
		xNext_Class     = ""
	End If

	'table横幅
	Select Case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_PC
			xTableWidth = "220px"
		Case G_CON_DEVICE_TABLET, G_CON_DEVICE_SMARTPHONE
			xTableWidth = "100%"
	End Select
%>
	<table width="<%= xTableWidth %>">
		<tr>
			<td align="left">
			<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" class="img_button imgSubPrevData <%= xPrev_Class %>" alt="前のデータ">
			<%Else%>
				<input type="button" value="前のデータ" style="width:110px; height:30px;" class="imgSubPrevData <%= xPrev_Class %>">
			<%End If%>
			</td>
			<td align="right">
			<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" class="img_button imgSubNextData <%= xNext_Class %>" alt="次のデータ">
			<%Else%>
				<input type="button" value="次のデータ" style="width:110px; height:30px;padding:0px;" class="imgSubNextData <%= xNext_Class %>">
			<%End If%>
			</td>
		</tr>
	</table>

	<input type="hidden" id="hidPrevBreakDate" value="<%= xPrev_BreakDate %>">
	<input type="hidden" id="hidPrevBreakKey"  value="<%= xPrev_BreakKey %>">
	<input type="hidden" id="hidNextBreakDate" value="<%= xNext_BreakDate %>">
	<input type="hidden" id="hidNextBreakKey"  value="<%= xNext_BreakKey %>">
<%
End Sub
%>

<%
Sub asCreatePdfHtml_Buttons_OutputAndBack()
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Buttons_Page
'*  機能概要　: PDF明細HTML生成(ボタン[出力系・戻る])
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.5.15 新規作成 by 神田
'************************************************************************
%>
	<table>
		<tr>
			<td>
			<%Select Case cfGetDeviceType'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと%>
			<%Case G_CON_DEVICE_PC%>
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" id="imgSubDataPDF" class="img_left img_button imgSubDataPDF" alt="選択データ出力">
			<%Case G_CON_DEVICE_IPAD,G_CON_DEVICE_IPHONE,G_CON_DEVICE_ANDROID_TABLET%>
				<input type="button" value="選択データ出力" style="width:130px; height:30px;padding:0px;" class="imgSubDataPDF" id=button3 name=button3>
			<%End Select%>
			</td>
		<!--PCの場合、ダウンロードボタンを表示-->
		<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_DOWNLOAD%>" id="imgSubDownload" class="img_left img_button imgSubDownload" alt="ダウンロード">
			</td>
		<%End If%>
			<td>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			</td>
			<td>
			<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
				<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" id="imgSubReturnMeisai" class="img_left img_button imgSubReturnMeisai" alt="戻る">
			<%Else%>
				<input type="button" value="戻る" style="width:80px; height:30px;" class="imgSubReturnMeisai" id=button4 name=button4>
			<%End If%>
			</td>
		</tr>
	</table>
<%
End Sub
%>

<%
Sub asCreatePdfHtml_Information()
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Information
'*  機能概要　: PDF明細HTML生成(緑枠情報)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.15 新規作成 by 神田
'*	 　　　   : Rev 13.12.5  複数便対応 by 内田
'*            : Rev 24.1.18  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） 新規作成 by 白水
'************************************************************************
Dim xShiteibi
Dim xTableWidth

	xShiteibi = CLng(Left(apstrBreakDate, 4)) & "年" & CInt(Mid(apstrBreakDate, 6, 2)) & "月" & CInt(Right(apstrBreakDate, 2)) & "日"

Select Case cfGetDeviceTypeWithoutOS
Case G_CON_DEVICE_PC
'---------------------------------------
'  PC
'---------------------------------------
%>
	<div class="divMeisaiFrame divPdfMeisaiFrame" style="width:700px;">
	<table class="tblPdfMeisaiHeaderInfo">
		<tr>
			<td width="50px">
				<%If( afGetHidukeTitle() = "受注日" )Then%>
					<% = apstrLabelJuchubi %>
				<%Else%>
					<% = apstrLabelNohinbi %>
				<%End If%>
			</td>
			<td>：&nbsp;&nbsp;<%= xShiteibi %></td>
		</tr>
<%		Select Case Cint(Request("rdoJuchuShuturyokuTanni"))
			Case P_CON_SHUTURYOKUTANNI_DENPYO
			'伝票単位%>
		<tr>
			<td>企業名</td>
			<td>：&nbsp;&nbsp;<%= apArrMeisaiData(P_CON_KIGYO_CD, 0) %>&nbsp;&nbsp;<%= apArrMeisaiData(P_CON_KIGYO_NAME, 0) %></td>
		</tr>
		<tr>
			<td>店舗名</td>
			<td>：&nbsp;&nbsp;<%= apArrMeisaiData(P_CON_TENPO_CD, 0) %>&nbsp;&nbsp;<%= apArrMeisaiData(P_CON_TENPO_NAME, 0) %></td>
		</tr>
<%			Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
			'食材単位(店舗別)%>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
		<tr>
			<td width="90px">配送パターン名</td>
			<td>：&nbsp;&nbsp;<%=afGetHaisoPatternName(apArrMeisaiData(P_CON_KIGYO_CD, 0), 0) %></td>
		</tr>
        <%End If%>
<%		End Select%>
	    <%If CStr(Request("hidExistTohoTradeKigyoFlg")) Then%>
		<tr>
			<td width="90px">伝票種別</td>
			<td>：&nbsp;&nbsp;<%= afGetDenpyoShubetuTitle() %></td>
		</tr>
        <%End If%>
	</table>

	<table class="tblPdfMeisaiHeaderInfo" style="margin-left:50px;">
<%		If CStr(Request("SKamokuSelector")) <> "0" Then%>
		<tr>
			<td width="90px">科目名</td>
			<td>：&nbsp;&nbsp;<%= CStr(Request("SKamokuSelector")) %>&nbsp;&nbsp;<%= afGetKamokuName(apArrMeisaiData(P_CON_KIGYO_CD, 0),CStr(Request("SKamokuSelector"))) %></td>
		</tr>
<%		End If%>
		<tr>
			<td width="90px">表示単位</td>
			<td>：&nbsp;&nbsp;<%= afGetTanniTitle() %></td>
		</tr>
<%		Select Case Cint(Request("rdoJuchuShuturyokuTanni"))
			Case P_CON_SHUTURYOKUTANNI_DENPYO
			'伝票単位%>
		<tr>
			<td width="90px">配送パターン名</td>
			<td>：&nbsp;&nbsp;<%=afGetHaisoPatternName(apArrMeisaiData(P_CON_KIGYO_CD, 0), 0) %></td>
		</tr>
		<% If( apintHacchuKbnFlg = 1 )Then %>
		<tr>
			<td width="90px">発注区分対象</td>
			<td>：&nbsp;&nbsp;<%= afGetHacchuKbnTitle() %></td>
		</tr>
		<% End If %>
<%		End Select%>
	</table>
	</div>

<%Case G_CON_DEVICE_TABLET, G_CON_DEVICE_SMARTPHONE
'---------------------------------------
'  タブレット／スマートフォン
'---------------------------------------
	Select Case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_TABLET
			xTableWidth = "100%"
		Case G_CON_DEVICE_SMARTPHONE
			xTableWidth = "95%"
	End Select%>
	<table class="tbl_radius tbl_shadow tbl_border" width="<%= xTableWidth %>" align="center">
		<tr>
			<td colspan="3" class="cell_searchtitle cell_center">伝票情報</td>
		</tr>
		<tr>
			<td width="20%" class="nodisp">a</td>
			<td width="30%" class="nodisp">b</td>
			<td width="50%" class="nodisp">c</td>
		</tr>
		<tr>
			<td width="50%" class="cell_field" colspan="2">
				<table>
				<tr><td class="tdInfoHeader" nowrap>
						<%If afGetPdfHidukeTitle() = "発注日" Then%>
							<% = apstrLabelHacchubi %>
						<%Else%>
							<% = apstrLabelNohinbi %>
						<%End If%>
					</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= xShiteibi %></td></tr>
				</table>
			</td>
			<td width="50%" class="cell_field">
				<table>
				<tr><td class="tdInfoHeader" nowrap>表示単位</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= afGetTanniTitle() %></td></tr>
				</table>
			</td>
		</tr>
<%		Select Case Cint(Request("rdoJuchuShuturyokuTanni"))
			Case P_CON_SHUTURYOKUTANNI_DENPYO
			'伝票単位%>
		<tr>
			<td class="cell_field" width="20%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>企業CD</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= apArrMeisaiData(P_CON_KIGYO_CD, 0) %></td></tr>
				</table>
			</td>
			<td colspan="2" class="cell_field" width="80%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>企業名</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= apArrMeisaiData(P_CON_KIGYO_NAME, 0) %></td></tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_field" width="20%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>店舗CD</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= apArrMeisaiData(P_CON_TENPO_CD, 0) %></td></tr>
				</table>
			</td>
			<td colspan="2" class="cell_field" width="80%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>店舗名</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= apArrMeisaiData(P_CON_TENPO_NAME, 0) %></td></tr>
				</table>
			</td>
		</tr>
<%		End Select
		If CStr(Request("SKamokuSelector")) <> "0" Then%>
		<tr>
			<td class="cell_field" width="20%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>科目CD</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= CStr(Request("SKamokuSelector")) %></td></tr>
				</table>
			</td>
			<td colspan="2" class="cell_field" width="80%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>科目名</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= afGetKamokuName(apArrMeisaiData(P_CON_KIGYO_CD, 0),CStr(Request("SKamokuSelector"))) %></td></tr>
				</table>
			</td>
		</tr>
<%		End If%>
<%		If Cint(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO or Not (CStr(Request("chkHaisoSyuyakuFlg"))) Then
			'伝票単位 or 配送パターン集約OFFの場合%>
		<tr>
			<td class="cell_field" width="20%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>配送パターンCD</td></tr>
				<tr><td class="tdInfoField"  nowrap><%=afGetHaisoPatternName(apArrMeisaiData(P_CON_KIGYO_CD, 0), 1) %></td></tr>
				</table>
			</td>
			<td colspan="2" class="cell_field" width="80%">
				<table>
				<tr><td class="tdInfoHeader" nowrap>配送パターン名</td></tr>
				<tr><td class="tdInfoField"  nowrap><%=afGetHaisoPatternName(apArrMeisaiData(P_CON_KIGYO_CD, 0), 2) %></td></tr>
				</table>
			</td>
		</tr>
<%		End If%>
	    <%If CStr(Request("hidExistTohoTradeKigyoFlg")) Then%>
		<tr>
			<td class="cell_field" colspan="3">
				<table>
				<tr><td class="tdInfoHeader" nowrap>伝票種別</td></tr>
				<tr><td class="tdInfoField"  nowrap><%= afGetDenpyoShubetuTitle() %></td></tr>
				</table>
			</td>
		</tr>
        <%End If%>
	</table>
<%End Select%>

<br />
<%
End Sub
%>

<%
Sub asCreatePdfHtml_Meisai()
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Meisai()
'*  機能概要　: PDF明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.15 新規作成 by 神田
'*	 　　　　 : Rev 12.9.19  発注コメント機能追加 by tamura
'************************************************************************

	Select Case Cint(Request("rdoJuchuShuturyokuTanni"))
		Case P_CON_SHUTURYOKUTANNI_DENPYO
		'伝票単位
			Call asCreatePdfHtml_Meisai_Denpyou()

		Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
		'食材単位(店舗別)
			Call asCreatePdfHtml_Meisai_Shokuzai()

	End Select
	
	Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_SEARCH,P_CON_PHASE_SELECTPDF,P_CON_PHASE_HYOUJI
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
	end select
	
%>
	<!-- ダウンロード押下時用 -->
	<input type="hidden" name="Phase" value="<%=P_CON_PHASE_SELECTCSV2%>">
<%
End Sub
%>

<%
Sub asCreatePdfHtml_Meisai_Denpyou()
'************************************************************************
'*  関数名    : asCreatePdfHtml_Meisai_Denpyou()
'*  機能概要  : PDF明細HTML生成(伝票単位)
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : Rev 12.6.15 新規作成 by 神田
'*            : Rev.12.9.19  発注コメント機能追加 by tamura
'*            : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
Dim xIdx
Dim xChkDenpyoText
Dim xBackBumon
Dim xBackKamoku
Dim xBackMeisaibi
Dim xBackDenpyoNo
Dim xMeisaibi
Dim xDenpyoNo
Dim xDenpyoShubetu
Dim xChokusousakiName
Dim xChokusouBikou
Dim xDenpyoBikou
Dim xTableClass
Dim xBumonHeaderFlg
Dim xKamokuHeaderFlg
Dim xTdLastLeftClass
Dim xTdLastRightClass
Dim xBackHCMeisaibi
Dim xHCMeisaibi
Dim xHattyuCommentDisp
Dim xBackOutputFlg
Dim xOutputFlg
Dim xHCDispMeisaibi
Dim xDenpyoKihyo
Dim xPlusColCnt
Dim xPickingBi
Dim xHaisoPatternName
Dim xStrHacchuKbnMark

    Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
    Case G_CON_DEVICE_PC
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            xTableClass = "tbl_ShokuzaiMeisai_2_1"
        Else
            If Request("hidExistTohoTradeKigyoFlg") Then
                xTableClass = "tbl_ShokuzaiMeisai_2_2"
            Else
                xTableClass = "tbl_ShokuzaiMeisai_2"
            End If
        End If
    Case Else
        xTableClass = "tbl_ShokuzaiMeisai_Tablet"
    End Select

    'Colspanの値
    xPlusColCnt = 0
    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        xPlusColCnt = 1
    End If
    
    If apintHacchuKbnFlg = 1 Then
        xPlusColCnt = xPlusColCnt + 1
    End If
    
    If Request("hidExistTohoTradeKigyoFlg") Then
        xPlusColCnt = xPlusColCnt + 4
    End If

    xChkDenpyoText = ""
    '納品日の場合、修正・追加伝票を含むor含まない
    Select Case Cint(Request("rdoHidukeSitei"))
    Case P_CON_HIDUKESITEI_JUTYUBI
        '修正・追加伝票を含まない
        xChkDenpyoText = "※修正・追加伝票を含まない。"
    Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
        If Not CStr(Request("chkDenpyo")) Then
        '修正・追加伝票を含まない
            xChkDenpyoText = "※修正・追加伝票を含まない。"
        Else
        '修正・追加伝票を含む
            xChkDenpyoText = "※修正・追加伝票を含む。"
		End If
	End Select


Select Case cfGetDeviceTypeWithoutOS
Case G_CON_DEVICE_PC, G_CON_DEVICE_TABLET
'---------------------------------------
'  PC/タブレット
'---------------------------------------
%>

<%  If xChkDenpyoText <> "" Then%>
<table class="<%= xTableClass %>">
    <tr>
        <td class="cell_right forMessage"><%= xChkDenpyoText %></td>
    </tr>
</table>
<%  End If%>


<table class="<%= xTableClass %>">
<%  Select Case cfGetDeviceTypeWithoutOS
        Case G_CON_DEVICE_TABLET%>
    <tr>
        <td colspan="<%=10 + xPlusColCnt%>" class="cell_searchtitle cell_center td_radius_TopLeft td_radius_TopRight">伝票明細</td>
    </tr>
<%  End Select%>
    <tr>
        <% If( apintHacchuKbnFlg = 1 )Then %>
        <td class="cell_header cell_center">発注区分<br>対象</td>
        <% End If %>
        <td class="cell_header cell_center"><%= afGetPdfHidukeReverseTitle() %></td>
        <td class="cell_header cell_center">伝票番号</td>
        <% If( Request("hidExistTohoTradeKigyoFlg") )Then %>
        <td class="cell_header cell_center">伝票種別</td>
        <td class="cell_header cell_center">直送先名</td>
        <td class="cell_header cell_center">直送備考</td>
        <td class="cell_header cell_center">備考</td>
        <% End If %>
        <td class="cell_header cell_center">食材コード</td>
        <td class="cell_header cell_center">食材名</td>
        <td class="cell_header cell_center">規格</td>
        <td class="cell_header cell_center">入数</td>
        <td class="cell_header cell_center">数量</td>
        <td class="cell_header cell_center">単位</td>
        <td class="cell_header cell_center">配送パターン</td>
        <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then %>
            <td class="cell_header cell_center">ﾋﾟｯｷﾝｸﾞ日</td>
        <%End If %>
        <td class="cell_header cell_center">伝票起票</td>
    </tr>
<%  xBackBumon    = ""
    xBackKamoku   = ""
    xBackMeisaibi = ""
    xBackHCMeisaibi = ""
    xBackOutputFlg = 1  '出力内容(0:発注コメント 1:明細 default:1)
    For xIdx = 0 To Ubound(apArrMeisaiData, 2)

        '発注コメント表示区分
        If CStr(Request("chkHattyuComment")) Then
            xOutputFlg = cint(apArrMeisaiData(P_CON_OUTPUT_FLG, xIdx))
            xHCMeisaibi = apArrMeisaiData(P_CON_HC_DATE, xIdx)
        else
            xOutputFlg = 1
            xHCMeisaibi = ""
        end if

        '発注区分対象の星をつけるorつけない
        If( CStr(apArrMeisaiData(P_CON_COL_HACCHU_KBN_TAISHO,xIdx)) = "1" )Then
            xStrHacchuKbnMark = P_CON_TUIKAHACCHU_IMG
        Else
            xStrHacchuKbnMark = ""
        End If

        '部門ヘッダー
        If xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) _
           And _
           CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) <> "0" Then%>
    <tr>
        <td class="cell_headerSub_1" colspan="<%=10 + xPlusColCnt%>">部門名&nbsp;：&nbsp;<%= CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) %>&nbsp;<%= CStr(apArrMeisaiData(P_CON_BUMON_NAME, xIdx)) %></td>
    </tr>
<%      End If
    '発注コメントヘッダー部
        If xOutputFlg = 0 and (xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx))) Then%>
    <tr>
        <td class="TdHattyuCommentTitle" align="left" colspan="<%=10 + xPlusColCnt%>">発注コメント</td>
    </tr>
<%      End If
    '発注コメント明細部
        If xOutputFlg = 0 then
            If xBackHCMeisaibi = xHCMeisaibi and xIdx <> 0 Then
                xHCDispMeisaibi = "&nbsp;"
            Else
                xHCDispMeisaibi = CStr(apArrMeisaiData(P_CON_HC_DATE, xIdx))
            End If
            xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbCrLf, "<br>")
            if xHattyuCommentDisp = apArrMeisaiData(P_CON_HC,xIdx) then
                xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbCr, "<br>")
            end if
            if xHattyuCommentDisp = apArrMeisaiData(P_CON_HC,xIdx) then
                xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbLf, "<br>")
            end if
            %>
        <tr>
            <td class="TdHattyuCommentMeisai cell_center" nowrap><%= xHCDispMeisaibi %></td>
            <td class="TdHattyuCommentMeisai cell_left" colspan="<%=10 + xPlusColCnt%>"><%= xHattyuCommentDisp %></td>
        </tr>
<%      end if
        '科目ヘッダー
        If (xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) _
            Or _
            xBackKamoku <> CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx))) _
           And _
           CStr(apArrMeisaiData(P_CON_KAMOKU_NAME, xIdx)) <> "" Then%>
    <tr>
        <td class="cell_headerSub_2" colspan="<%=10 + xPlusColCnt%>">科目名&nbsp;：&nbsp;<%= CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx)) %>&nbsp;<%= CStr(apArrMeisaiData(P_CON_KAMOKU_NAME, xIdx)) %></td>
    </tr>
<%      End If
        
        '明細（発注コメント明細以外）
        If xOutputFlg <> 0 then
            If xBackMeisaibi = CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx)) Then
                xMeisaibi = "&nbsp;"
            Else
                xMeisaibi = CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))
            End If
            If xBackDenpyoNo = CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx)) Then
                '同一伝票内であれば先頭行のみ表示
                xDenpyoNo = "&nbsp;"
                xDenpyoShubetu = "&nbsp;"
                xChokusousakiName = "&nbsp;"
                xChokusouBikou = "&nbsp;"
                xDenpyoBikou = "&nbsp;"
                xPickingBi = "&nbsp;"
                xHaisoPatternName = "&nbsp;"
                xDenpyoKihyo = "&nbsp;"
            Else
                xDenpyoNo = CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx))
                If( Request("hidExistTohoTradeKigyoFlg"))then
                    If( CStr(apArrMeisaiData(P_CON_DENPYO_SHUBETU, xIdx)) = 0 )Then 
                        xDenpyoShubetu = "通常"
                        xChokusousakiName = "&nbsp;"
                        xChokusouBikou = "&nbsp;"
                        xDenpyoBikou = CStr(apArrMeisaiData(P_CON_DENPYO_BIKOU, xIdx))
                    Else
                        xDenpyoShubetu = "お客様直送"
                        xChokusousakiName = CStr(apArrMeisaiData(P_CON_CHOKUSOUSAKI_NAME, xIdx))
                        xChokusouBikou = CStr(apArrMeisaiData(P_CON_CHOKUSOU_BIKOU, xIdx))
                        xDenpyoBikou = "&nbsp;"
                    End if
                End if

                xPickingBi = CStr(apArrMeisaiData(P_CON_PICKINGBI, xIdx))
                xHaisoPatternName = CStr(apArrMeisaiData(P_CON_HAISO_NAME, xIdx))
                '伝票起票判定
                If Trim(CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))) = "" Then
                    If CStr(apArrMeisaiData(P_CON_UPDATE_FLG, xIdx)) = "0" Then
                        xDenpyoKihyo = "自社"
                   Else
                        xDenpyoKihyo = "企業"
                    End If
                Else
                    xDenpyoKihyo = "&nbsp;"
                End If
            End If

            xTdLastLeftClass  = ""
            xTdLastRightClass = ""
            If xIdx = Ubound(apArrMeisaiData, 2) Then
                xTdLastLeftClass  = "td_radius_BottomLeft"
                xTdLastRightClass = "td_radius_BottomRight"
            End If
            
            %>
        <tr>
            <% If( apintHacchuKbnFlg = 1 )Then %>
            <td class="cell_field cell_center <%=xTdLastLeftClass%>" nowrap><%= xStrHacchuKbnMark %></td>
            <% End If %>
            <td class="cell_field cell_center <%=xTdLastLeftClass%>" nowrap><%= xMeisaibi %></td>
            <td class="cell_field cell_right" nowrap><%= xDenpyoNo %></td>
            <% If( Request("hidExistTohoTradeKigyoFlg") )Then %>
            <td class="cell_field cell_center" nowrap><%= xDenpyoShubetu %></td>
            <td class="cell_field cell_left" nowrap><%= xChokusousakiName %></td>
            <td class="cell_field cell_left" nowrap><%= xChokusouBikou %></td>
            <td class="cell_field cell_left" nowrap><%= xDenpyoBikou %></td>
            <% End If %>
            <td class="cell_field cell_right" nowrap><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx)) %></td>
            <td class="cell_field cell_left"  ><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx)) %></td>
            <td class="cell_field cell_left"  ><%= CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx)) %></td>
            <td class="cell_field cell_right" nowrap><%= CStr(apArrMeisaiData(P_CON_IRISUU, xIdx)) %></td>
            <td class="cell_field cell_right" nowrap><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SUURYOU, xIdx))) %></td>
            <td class="cell_field cell_center" nowrap><%= CStr(apArrMeisaiData(P_CON_TANNI, xIdx)) %></td>
            <td class="cell_field cell_left"  ><%= xHaisoPatternName %></td>
            <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then %>
                <td class="cell_field cell_center" nowrap><%= xPickingBi %></td>
            <%End If %>
            <td class="cell_field cell_center <%=xTdLastRightClass%>" nowrap><%=xDenpyoKihyo %></td>
        </tr>
    <%  end if
        xBackBumon    = CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx))
        xBackKamoku   = CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx))
        xBackMeisaibi = CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))
        xBackDenpyoNo = CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx))
        xBackOutputFlg = xOutputFlg
        xBackHCMeisaibi = xHCMeisaibi
    Next%>
</table>


<%Case G_CON_DEVICE_SMARTPHONE
'---------------------------------------
'  スマートフォン
'---------------------------------------%>
<%  If xChkDenpyoText <> "" Then%>
<table width="95%" align="center">
    <tr>
        <td class="cell_right forMessage"><%= xChkDenpyoText %></td>
    </tr>
</table>
<%  End If%>
<table class="tbl_radius tbl_shadow tbl_border" width="95%" align="center">
    <tr>
        <td colspan="2" class="cell_searchtitle cell_center">伝票明細</td>
    </tr>
<%  xBackBumon    = ""
    xBackKamoku   = ""
    xBackMeisaibi = ""
    xBackHCMeisaibi = ""
    xBackOutputFlg = 1
    xBumonHeaderFlg  = False
    xKamokuHeaderFlg = False
    For xIdx = 0 To Ubound(apArrMeisaiData, 2)

        '発注コメント表示区分
        If CStr(Request("chkHattyuComment")) Then
            xOutputFlg = cint(apArrMeisaiData(P_CON_OUTPUT_FLG, xIdx))
            xHCMeisaibi = apArrMeisaiData(P_CON_HC_DATE, xIdx)
        else
            xOutputFlg = 1
            xHCMeisaibi = ""
        end if

        '発注区分対象の星をつけるorつけない
        If( CStr(apArrMeisaiData(P_CON_COL_HACCHU_KBN_TAISHO,xIdx)) = "1" )Then
            xStrHacchuKbnMark = P_CON_TUIKAHACCHU_IMG
        Else
            xStrHacchuKbnMark = ""
        End If

        If xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) Then

            xBumonHeaderFlg = True
            If xIdx <> 0 Then%>
                    </table>
                    </div>
                    </td>
                </tr>
            </table>
        </td>
    </tr>
<%          End If%>
<%          if CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) <> "0" Then%>
    <tr>
        <td width="20%" class="cell_headerSub_1">
            <table>
            <tr><td class="tdInfoHeader" nowrap>部門コード</td></tr>
            <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) %></td></tr>
            </table>
        </td>
        <td width="80%" class="cell_headerSub_1">
            <table>
            <tr><td class="tdInfoHeader" nowrap>部門名称</td></tr>
            <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_BUMON_NAME, xIdx)) %></td></tr>
            </table>
        </td>
    </tr>
<%          End If%>
<%      End If
    '発注コメントヘッダー部
        If xOutputFlg = 0 and (xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx))) Then%>
    <tr>
        <td class="TdHattyuCommentTitle" align="left" colspan="2">発注コメント</td>
    </tr>
<%      End If

    '発注コメント明細部
        If xOutputFlg = 0 then
            If xBackHCMeisaibi = xHCMeisaibi and xIdx <> 0 Then
                xHCDispMeisaibi = "&nbsp;"
            Else
                xHCDispMeisaibi = CStr(apArrMeisaiData(P_CON_HC_DATE, xIdx))
            End If
            xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbCrLf, "<br>")
            if xHattyuCommentDisp = apArrMeisaiData(P_CON_HC,xIdx) then
                xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbCr, "<br>")
            end if
            if xHattyuCommentDisp = apArrMeisaiData(P_CON_HC,xIdx) then
                xHattyuCommentDisp = Replace(apArrMeisaiData(P_CON_HC,xIdx), vbLf, "<br>")
            end if
            %>
        <tr>
            <td class="TdHattyuCommentMeisai cell_center" width="20%" nowrap><%= xHCDispMeisaibi %></td>
            <td class="TdHattyuCommentMeisai cell_left" width="80%"><%= xHattyuCommentDisp %></td>
        </tr>
    <%  end if
        If (xBackBumon <> CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx)) _
            Or _
            xBackKamoku <> CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx))) _
           And _
           CStr(apArrMeisaiData(P_CON_KAMOKU_NAME, xIdx)) <> "" Then

            xKamokuHeaderFlg = True
            If Not xBumonHeaderFlg and xBackOutputFlg = 1 Then%>
                    </table>
                    </div>
                    </td>
                </tr>
            </table>
        </td>
    </tr>
<%          End If
%>
    <tr>
        <td width="20%" class="cell_headerSub_2">
            <table>
            <tr><td class="tdInfoHeader" nowrap>科目コード</td></tr>
            <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx)) %></td></tr>
            </table>
        </td>
        <td width="80%" class="cell_headerSub_2">
            <table>
            <tr><td class="tdInfoHeader" nowrap>科目名称</td></tr>
            <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_KAMOKU_NAME, xIdx)) %></td></tr>
            </table>
        </td>
    </tr>
<%      End If

    '明細（発注コメント以外の明細）
    If xOutputFlg <> 0 then
        If xBackMeisaibi <> CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx)) _
           Or _
           xBackDenpyoNo <> CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx)) Then

            If Trim(CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))) = "" Then
                xMeisaibi = "&nbsp;"
            Else
                xMeisaibi = CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))
            End If
            
            If Not xBumonHeaderFlg _
               And _
               Not xKamokuHeaderFlg and xBackOutputFlg = 1 Then%>
                    </table>
                    </div>
                    </td>
                </tr>
            </table>
        </td>
    </tr>
<%          End If
%>
    <tr>
        <td class="cell_field" colspan="2">
            <table width="100%">
                <tr>
                    <td width="40px">
                        <button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
                        <span id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</span>
                        </button>
                    </td>
                    <td align="left">
                        <table align="left">
                        <tr><td class="tdInfoHeader" nowrap><%= afGetPdfHidukeReverseTitle() %></td></tr>
                        <tr><td class="tdInfoField"  nowrap><%= xMeisaibi %></td></tr>
                        </table>
                    </td>
                    <td align="right"><%= xStrHacchuKbnMark %></td>
                    <td align="right" width="65px">
                        <table align="left">
                        <tr><td class="tdInfoHeader" nowrap>伝票番号</td></tr>
                        <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx)) %></td></tr>
                        </table>
                    </td>
                </tr>
                <tr>
                    <td colspan="3">
                    <div id="divDenpyou_<%=xIdx%>" style="display:none;">
                    <table width="100%">
<%      End If%>
                        <tr>
                            <td><hr size="1"></td>
                        </tr>
                        <% If( Request("hidExistTohoTradeKigyoFlg") )Then %>
                            <% If( CStr(apArrMeisaiData(P_CON_DENPYO_SHUBETU, xIdx)) = 0 )Then %>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>伝票種別</td></tr>
                                    <tr><td class="tdInfoField"  nowrap>通常</td></tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>直送先名</td></tr>
                                    <tr><td class="tdInfoField"  nowrap>&nbsp;</td></tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>直送備考</td></tr>
                                    <tr><td class="tdInfoField"  nowrap>&nbsp;</td></tr>
                                    </table>
                                </td>
                            </tr>
                            <% Else %>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>伝票種別</td></tr>
                                    <tr><td class="tdInfoField"  nowrap>直送</td></tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>直送先名</td></tr>
                                    <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_CHOKUSOUSAKI_NAME, xIdx)) %></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table align="left">
                                    <tr><td class="tdInfoHeader" nowrap>直送備考</td></tr>
                                    <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_CHOKUSOU_BIKOU, xIdx)) %></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <% End If%>
                        <% End If%>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>食材コード</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>食材名称</td></tr>
                                <tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>規格</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= cfSetSpace(CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>入数</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_IRISUU, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>数量</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SUURYOU, xIdx))) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>単位</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_TANNI, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>配送パターン名</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_HAISO_NAME, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then %>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>ﾋﾟｯｷﾝｸﾞ日</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_PICKINGBI, xIdx)) %></td></tr>
                                </table>
                            </td>
                        </tr>
                        <%End If %>
                        <%'伝票起票判定
                        If Trim(CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))) = "" Then
                            If CStr(apArrMeisaiData(P_CON_UPDATE_FLG, xIdx)) = "0" Then
                                xDenpyoKihyo = "自社"
                           Else
                                xDenpyoKihyo = "企業"
                            End If
                        Else
                            xDenpyoKihyo = "&nbsp;"
                        End If %>
                        <tr>
                            <td>
                                <table align="left">
                                <tr><td class="tdInfoHeader" nowrap>伝票起票</td></tr>
                                <tr><td class="tdInfoField"  nowrap><%= xDenpyoKihyo %></td></tr>
                                </table>
                            </td>
                        </tr>

<%  end if

        xBackBumon    = CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) & CStr(apArrMeisaiData(P_CON_BUMON_CD, xIdx))
        xBackKamoku   = CStr(apArrMeisaiData(P_CON_KAMOKU_CD, xIdx))
        xBackMeisaibi = CStr(apArrMeisaiData(P_CON_MEISAIBI, xIdx))
        xBackDenpyoNo = CStr(apArrMeisaiData(P_CON_DENPYO_NO, xIdx))
        xBackOutputFlg = xOutputFlg
        xBackHCMeisaibi = xHCMeisaibi
        xBumonHeaderFlg  = False
        xKamokuHeaderFlg = False
    Next%>
                    </table>
                    </div>
                    </td>
                </tr>
            </table>
        </td>
    </tr>
</table>
<%End Select%>

<%'PDF出力 および ダウンロード使用項目
    Dim xChkSelect
    xChkSelect = Split(Request("SelectedKey"),",")
    For xIdx = 0 To Ubound(xChkSelect)%>
        <input type="hidden" name="chkSelect[]" value="<%= xChkSelect(xIdx) %>">
<%  Next%>
    <input type="hidden" id="hidJutyuKeyCSV" value="">


<%
End Sub
%>

<%
Sub asCreatePdfHtml_Meisai_Shokuzai()
'************************************************************************
'*  関数名　　: asCreatePdfHtml_Meisai_Shokuzai()
'*  機能概要　: PDF明細HTML生成(食材単位(店舗別))
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.15 新規作成 by 神田
'*	 　　　　 : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'************************************************************************
Dim xIdx
Dim xChkDenpyoText
Dim xShokuzaiInfo
Dim xKigyoCode
Dim xKigyoName
Dim xBackShokuzai
Dim xBackKigyoCd
Dim xTableClass
Dim xKigyouKei
Dim xPlusColCnt
Dim xPlusWidth

	Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		Case G_CON_DEVICE_PC
		    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    			'配送パターン集約OFFの場合
    			xTableClass = "tbl_ShokuzaiMeisai_2"
    			xPlusWidth = 25
    			xPlusColCnt = 1
    		Else
    			xTableClass = "tbl_ShokuzaiMeisai"
    			xPlusWidth = 0
    			xPlusColCnt = 0
    		End If
		Case Else
			xTableClass       = "tbl_ShokuzaiMeisai_Tablet"
		    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
    			'配送パターン集約OFFの場合
    			xPlusColCnt = 1
    		Else
    			xPlusColCnt = 0
    		End If
	End Select

    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        'ﾋﾟｯｷﾝｸﾞ日で検索
		xPlusWidth = xPlusWidth + 13
		xPlusColCnt = xPlusColCnt + 1
		If cfGetDeviceType() = G_CON_DEVICE_PC Then'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
		        '配送パターン集約OFFの場合
		        xTableClass = "tbl_ShokuzaiMeisai_2_1"
		    Else
		        xTableClass = "tbl_ShokuzaiMeisai_2"
		    End If
	    End If
    End If

	xChkDenpyoText = ""
	'納品日の場合、修正・追加伝票を含むor含まない
	Select Case Cint(Request("rdoHidukeSitei"))
	Case P_CON_HIDUKESITEI_JUTYUBI
		'修正・追加伝票を含まない
		xChkDenpyoText = "※修正・追加伝票を含まない。"
	Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
		If Not CStr(Request("chkDenpyo")) Then
		'修正・追加伝票を含まない
			xChkDenpyoText = "※修正・追加伝票を含まない。"
		Else
		'修正・追加伝票を含む
			xChkDenpyoText = "※修正・追加伝票を含む。"
		End If
	End Select


Select Case cfGetDeviceTypeWithoutOS
Case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET
'---------------------------------------
'  PC/タブレット
'---------------------------------------
%>

<%	If xChkDenpyoText <> "" Then%>
<table class="<%= xTableClass %>">
	<tr>
		<td class="cell_right forMessage"><%= xChkDenpyoText %></td>
	</tr>
</table>
<%	End If%>

<table class="<%= xTableClass %>">
<%	Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		Case G_CON_DEVICE_PC%>
	<colgroup>
		<col width="<%=110 + xPlusWidth %>px" nowrap><%'食材コード%>
		<col width="<%=320 + xPlusWidth %>px" nowrap><%'食材名%>
		<col width="<%=170 + xPlusWidth %>px" nowrap><%'規格%>
		<col width="<%=50 + xPlusWidth %>px"  nowrap><%'入数%>
		<col width="<%=100 + xPlusWidth %>px" nowrap><%'総合計%>
		<col width="<%=50 + xPlusWidth %>px"  nowrap><%'単位%>
	</colgroup>
<%		Case Else
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
	<colgroup>
		<col width="18%" nowrap><%'食材コード%>
		<col width="32%">		<%'食材名%>
		<col width="20%">		<%'規格%>
		<col width="10%" nowrap><%'入数%>
		<col width="10%" nowrap><%'総合計%>
		<col width="10%" nowrap><%'単位%>
	</colgroup>
	<tr>
		<td colspan="6" class="cell_searchtitle cell_center td_radius_TopLeft td_radius_TopRight">伝票明細</td>
	</tr>
<%			End If%>
<%	End Select%>
	<tr>
		<td class="cell_header cell_center">食材コード</td>
		<td class="cell_header cell_left"  >食材名</td>
		<td class="cell_header cell_left"  >規格</td>
		<td class="cell_header cell_center">入数</td>
		<td class="cell_header cell_center">総合計</td>
		<td class="cell_header cell_center">単位</td>
	</tr>
</table>
<table class="<%= xTableClass %>">
<%	Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
		Case G_CON_DEVICE_PC%>
	<colgroup>
		<col width="90px" nowrap><%'企業コード%>
		<col width="300px" nowrap><%'企業名%>
		<col width="90px" nowrap><%'店舗コード%>
		<col width="220px" nowrap><%'店舗名%>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<col width="150px" nowrap><%'配送パターン名%>
		<%End If%>
		<%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
		    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
		        <%'配送パターン集約OFFの場合%>
        		<col width="80px" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%Else%>
        		<col width="150px" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%End If%>
		<%End If%>
		<col width="100px" nowrap><%'数量%>
	</colgroup>
<%		Case Else
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
	<colgroup>
		<col width="8%" nowrap><%'企業コード%>
		<col width="26%" nowrap><%'企業名%>
		<col width="8%" nowrap><%'店舗コード%>
		<col width="26%" nowrap><%'店舗名%>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<col width="15%" nowrap><%'配送パターン名%>
		<%End If%>
		<%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
		    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
		        <%'配送パターン集約OFFの場合%>
        		<col width="8%" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%Else%>
        		<col width="15%" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%End If%>
		<%End If%>
		<col width="9%" nowrap><%'数量%>
	</colgroup>
<%			End If
	End Select%>
	<tr>
		<td class="cell_header cell_center">企業コード</td>
		<td class="cell_header cell_left"  >企業名</td>
		<td class="cell_header cell_center">店舗コード</td>
		<td class="cell_header cell_left"  >店舗名</td>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<td class="cell_header cell_left"  >配送パターン名</td>
		<%End If%>
		<%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
    		<td class="cell_header cell_center">ﾋﾟｯｷﾝｸﾞ日</td>
		<%End If%>
		<td class="cell_header cell_center">数量</td>
	</tr>
</table>
<%	xBackShokuzai = ""
	xBackKigyoCd  = ""
	xKigyouKei    = 0
	For xIdx = 0 To Ubound(apArrMeisaiData, 2)

		xShokuzaiInfo = ""
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_IRISUU, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_TANNI, xIdx))

		If xBackShokuzai = xShokuzaiInfo _
		   And _
		   xBackKigyoCd = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx)) Then
			xKigyoCode = "&nbsp;"
			xKigyoName = "&nbsp;"
		Else
			xKigyoCode = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx))
			xKigyoName = CStr(apArrMeisaiData(P_CON_KIGYO_NAME, xIdx))
			If xIdx <> 0 Then
'▼▼▼企業計▼▼▼%>
	<tr>
		<td class="cell_field cell_center" colspan="<%=4 + xPlusColCnt%>">企　業　計</td>
		<td class="cell_field cell_right"><%= afFormatPdfNumber(xKigyouKei) %></td>
	</tr>
<%				'企業計のリセット
				xKigyouKei = 0
			End If
		End If
'▲▲▲企業計▲▲▲

		If xBackShokuzai <> xShokuzaiInfo Then
			If xBackShokuzai <> "" Then
'▼▼▼食材情報▼▼▼%>
</table>			
<%			End If%>
<table class="<%= xTableClass %>">
<%
			Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
				Case G_CON_DEVICE_PC%>
	<colgroup>
		<col width="<%=110 + xPlusWidth %>px" nowrap><%'食材コード%>
		<col width="<%=320 + xPlusWidth %>px" nowrap><%'食材名%>
		<col width="<%=170 + xPlusWidth %>px" nowrap><%'規格%>
		<col width="<%=50 + xPlusWidth %>px"  nowrap><%'入数%>
		<col width="<%=100 + xPlusWidth %>px" nowrap><%'総合計%>
		<col width="<%=50 + xPlusWidth %>px"  nowrap><%'単位%>
	</colgroup>
<%				Case Else
					If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
	<colgroup>
		<col width="18%" nowrap><%'食材コード%>
		<col width="32%">		<%'食材名%>
		<col width="20%">		<%'規格%>
		<col width="10%" nowrap><%'入数%>
		<col width="10%" nowrap><%'総合計%>
		<col width="10%" nowrap><%'単位%>
	</colgroup>
<%					End If
			End Select%>
	<tr>
		<td class="cell_headerSub_1 cell_right" ><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx)) %></td>
		<td class="cell_headerSub_1 cell_left"  ><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx)) %></td>
		<td class="cell_headerSub_1 cell_left"  ><%= CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx)) %></td>
		<td class="cell_headerSub_1 cell_right" ><%= CStr(apArrMeisaiData(P_CON_IRISUU, xIdx)) %></td>
		<td class="cell_headerSub_1 cell_right" ><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SOUGOUKEI, xIdx))) %></td>
		<td class="cell_headerSub_1 cell_center"><%= CStr(apArrMeisaiData(P_CON_TANNI, xIdx)) %></td>
	</tr>
</table>
<table class="<%= xTableClass %>">
<%			Select Case cfGetDeviceType()'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_PC) Then」に書き換えること・書き換え後このコメントも消すこと
				Case G_CON_DEVICE_PC%>
	<colgroup>
		<col width="90px" nowrap><%'企業コード%>
		<col width="300px" nowrap><%'企業名%>
		<col width="90px" nowrap><%'店舗コード%>
		<col width="220px" nowrap><%'店舗名%>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<col width="150px" nowrap><%'配送パターン名%>
		<%End If%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
		    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
		        <%'配送パターン集約OFFの場合%>
        		<col width="80px" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%Else%>
        		<col width="150px" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%End If%>
		<%End If%>
		<col width="100px" nowrap><%'数量%>
	</colgroup>
<%				Case Else
					If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
	<colgroup>
		<col width="8%" nowrap><%'企業コード%>
		<col width="26%" nowrap><%'企業名%>
		<col width="8%" nowrap><%'店舗コード%>
		<col width="26%" nowrap><%'店舗名%>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<col width="15%" nowrap><%'配送パターン名%>
		<%End If%>
		<%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
		    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
		        <%'配送パターン集約OFFの場合%>
        		<col width="8%" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%Else%>
        		<col width="15%" nowrap><%'ﾋﾟｯｷﾝｸﾞ日%>
		    <%End If%>
		<%End If%>
		<col width="9%" nowrap><%'数量%>
	</colgroup>
<%					End If
			End Select
		End If
'▲▲▲食材情報▲▲▲

'▼▼▼企業・店舗情報▼▼▼%>
	<tr>
		<td class="cell_field cell_right"><%= xKigyoCode %></td>
		<td class="cell_field cell_left" ><%= xKigyoName %></td>
		<td class="cell_field cell_right"><%= CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) %></td>
		<td class="cell_field cell_left" ><%= CStr(apArrMeisaiData(P_CON_TENPO_NAME, xIdx)) %></td>
	    <%'配送パターン集約OFFの場合%>
	    <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
    		<td class="cell_field cell_left" ><%= CStr(apArrMeisaiData(P_CON_HAISO_NAME, xIdx)) %></td>
		<%End If%>
		<%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
    		<td class="cell_field cell_center" ><%= CStr(apArrMeisaiData(P_CON_PICKINGBI, xIdx)) %></td>
		<%End If%>
		<td class="cell_field cell_right"><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SUURYOU, xIdx))) %></td>
	</tr>
<%
'▲▲▲企業・店舗情報▲▲▲

		xBackShokuzai = ""
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_IRISUU, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_TANNI, xIdx))
		xBackKigyoCd = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx))
		'企業計の算出
		xKigyouKei = xKigyouKei + apArrMeisaiData(P_CON_SUURYOU, xIdx)

'▼▼▼企業計(最終行)▼▼▼
		If xIdx = Ubound(apArrMeisaiData, 2) Then%>
	<tr>
		<td class="cell_field cell_center td_radius_BottomLeft" colspan="<%=4 + xPlusColCnt%>">企　業　計</td>
		<td class="cell_field cell_right td_radius_BottomRight"><%= afFormatPdfNumber(xKigyouKei) %></td>
	</tr>
<%		End If
'▲▲▲企業計(最終行)▲▲▲

	Next%>
</table>



<%Case G_CON_DEVICE_SMARTPHONE
'---------------------------------------
'  スマートフォン
'---------------------------------------%>

<%	If xChkDenpyoText <> "" Then%>
<table  width="95%" align="center">
	<tr>
		<td class="cell_right forMessage"><%= xChkDenpyoText %></td>
	</tr>
</table>
<%	End If%>

<table class="tbl_radius tbl_shadow tbl_border" width="95%" align="center">
	<tr>
		<td colspan="3" class="cell_searchtitle cell_center">伝票明細</td>
	</tr>

<%	xBackShokuzai = ""
	xBackKigyoCd  = ""
	xKigyouKei    = 0
	For xIdx = 0 To Ubound(apArrMeisaiData, 2)

		xShokuzaiInfo = ""
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_IRISUU, xIdx))
		xShokuzaiInfo = xShokuzaiInfo & CStr(apArrMeisaiData(P_CON_TANNI, xIdx))

		If xBackShokuzai = xShokuzaiInfo _
		   And _
		   xBackKigyoCd = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx)) Then
			xKigyoCode = "&nbsp;"
			xKigyoName = "&nbsp;"
		Else
			xKigyoCode = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx))
			xKigyoName = CStr(apArrMeisaiData(P_CON_KIGYO_NAME, xIdx))
			If xIdx <> 0 Then
'▼▼▼企業計▼▼▼%>
	<tr>
		<td class="cell_field" colspan="3">
			<table align="right">
			<tr><td class="tdInfoHeader" nowrap>企業計</td></tr>
			<tr><td class="tdInfoField"  nowrap><%= afFormatPdfNumber(xKigyouKei) %></td></tr>
			</table>
		</td>
	</tr>
<%				'企業計のリセット
				xKigyouKei = 0
			End If
		End If
'▲▲▲企業計▲▲▲

		If xBackShokuzai <> xShokuzaiInfo Then
'▼▼▼食材情報▼▼▼%>
	<tr>
		<td class="tdSubHeaderColor_1" colspan="3">
			<table width="100%">
				<tr>
					<td width="40px">
						<button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
						<span id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</span>
						</button>
					</td>
					<td align="left">
						<table align="left">
						<tr><td class="tdInfoHeader" nowrap>食材名称</td></tr>
						<tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx)) %></td></tr>
						</table>
					</td>
					<td align="right">
						<table align="left">
						<tr><td class="tdInfoHeader" nowrap>総合計</td></tr>
						<tr><td class="tdInfoField"  nowrap><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SOUGOUKEI, xIdx))) %></td></tr>
						</table>
					</td>
				</tr>
				<tr>
					<td colspan="3">
					<div id="divDenpyou_<%=xIdx%>" style="display:none;">
					<table width="100%">
						<tr>
							<td><hr size="1"></td>
						</tr>
						<tr>
							<td>
								<table align="left">
								<tr><td class="tdInfoHeader" nowrap>食材コード</td></tr>
								<tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx)) %></td></tr>
								</table>
							</td>
						</tr>
						<tr>
							<td>
								<table align="left">
								<tr><td class="tdInfoHeader" nowrap>規格</td></tr>
								<tr><td class="tdInfoField"  ><%= cfSetSpace(CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))) %></td></tr>
								</table>
							</td>
						</tr>
						<tr>
							<td>
								<table align="left">
								<tr><td class="tdInfoHeader" nowrap>入数</td></tr>
								<tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_IRISUU, xIdx)) %></td></tr>
								</table>
							</td>
						</tr>
						<tr>
							<td>
								<table align="left">
								<tr><td class="tdInfoHeader" nowrap>単位</td></tr>
								<tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_TANNI, xIdx)) %></td></tr>
								</table>
							</td>
						</tr>
					</table>
					</div>
					</td>
				</tr>
			</table>
		</td>
	</tr>
<%		End If
'▲▲▲食材情報▲▲▲

		If xBackShokuzai <> xShokuzaiInfo _
		   Or _
		   xBackKigyoCd <> CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx)) Then
'▼▼▼企業情報▼▼▼%>
	<tr>
		<td class="cell_field" style="vertical-align:top; padding-top:5px;">
			<table align="left">
			<tr><td class="tdInfoHeader" nowrap>企業コード</td></tr>
			<tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx)) %></td></tr>
			</table>
		</td>
		<td class="cell_field" colspan="2" style="vertical-align:top; padding-top:5px;">
			<table align="left">
			<tr><td class="tdInfoHeader" nowrap>企業名称</td></tr>
			<tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_KIGYO_NAME, xIdx)) %></td></tr>
			</table>
		</td>
	</tr>
<%		End If
'▲▲▲企業情報▲▲▲

'▼▼▼店舗情報▼▼▼%>
	<tr>
		<td class="cell_field" style="vertical-align:top; padding-top:5px;">
			<table align="left">
			<tr><td class="tdInfoHeader" nowrap>店舗コード</td></tr>
			<tr><td class="tdInfoField"  nowrap><%= CStr(apArrMeisaiData(P_CON_TENPO_CD, xIdx)) %></td></tr>
			</table>
		</td>
		<td class="cell_field" style="vertical-align:top; padding-top:5px;">
			<table width="100%">
			<tr>
			<td>
			    <table align="left">
			    <tr><td class="tdInfoHeader" nowrap>店舗名称</td></tr>
			    <tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_TENPO_NAME, xIdx)) %></td></tr>
			    </table>
			</td>
			</tr>
	            <%'配送パターン集約OFFの場合%>
	            <%If Not CStr(Request("chkHaisoSyuyakuFlg")) Then%>
        			<tr>
        			<td>
			        <table align="left">
			        <tr><td class="tdInfoHeader" nowrap>配送パターン名</td></tr>
			        <tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_HAISO_NAME, xIdx)) %></td></tr>
			        </table>
        			</td>
        			</tr>
		        <%End If%>
		        <%'ﾋﾟｯｷﾝｸﾞ日で検索の場合%>
		        <%If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then%>
        			<tr>
        			<td>
			        <table align="left">
			        <tr><td class="tdInfoHeader" nowrap>ﾋﾟｯｷﾝｸﾞ日</td></tr>
			        <tr><td class="tdInfoField"  ><%= CStr(apArrMeisaiData(P_CON_PICKINGBI, xIdx)) %></td></tr>
			        </table>
        			</td>
        			</tr>
		        <%End If%>
		    </table>
		</td>
		<td class="cell_field" style="vertical-align:top; padding-top:5px;">
			<table align="left" valign="top">
			<tr><td class="tdInfoHeader" nowrap>数量</td></tr>
			<tr><td class="tdInfoField"  nowrap><%= afFormatPdfNumber(CStr(apArrMeisaiData(P_CON_SUURYOU, xIdx))) %></td></tr>
			</table>
		</td>
	</tr>
<%
'▲▲▲店舗情報▲▲▲

		xBackShokuzai = ""
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_SHOKUZAI_CD, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_SHOKUZAI_NAME, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_KIKAKU, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_IRISUU, xIdx))
		xBackShokuzai = xBackShokuzai & CStr(apArrMeisaiData(P_CON_TANNI, xIdx))
		xBackKigyoCd = CStr(apArrMeisaiData(P_CON_KIGYO_CD, xIdx))
		'企業計の算出
		xKigyouKei = xKigyouKei + apArrMeisaiData(P_CON_SUURYOU, xIdx)

'▼▼▼企業計(最終行)▼▼▼
		If xIdx = Ubound(apArrMeisaiData, 2) Then%>
	<tr>
		<td class="cell_field" colspan="3">
			<table align="right">
			<tr><td class="tdInfoHeader" nowrap>企業計</td></tr>
			<tr><td class="tdInfoField"  nowrap><%= afFormatPdfNumber(xKigyouKei) %></td></tr>
			</table>
		</td>
	</tr>
<%		End If
'▲▲▲企業計(最終行)▲▲▲

	Next%>
</table>
<%End Select%>


<%'PDF出力 および ダウンロード使用項目
	Dim xChkSelect
	xChkSelect = Split(Request("SelectedKey"),",")
	For xIdx = 0 To Ubound(xChkSelect)%>
		<input type="hidden" name="chkSelect[]" value="<%= xChkSelect(xIdx) %>">
<%	Next%>
	<input type="hidden" id="hidJutyuKeyCSV" value="">

<%
End Sub
%>
<%
Function afGetHidukeTitle()
'************************************************************************
'*  関数名		: afGetHidukeTitle
'*  機能概要	: 日付タイトルを返す
'*  引数		: 無し
'*  戻り値		: 日付タイトル[受注日/納品日]
'*  備考		:
'*  更新履歴	: Rev.11.12.1 新規作成 by 田坂
'*	 　　　　   : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'************************************************************************

	Select Case Cint(Request("rdoHidukeSitei"))
		Case P_CON_HIDUKESITEI_JUTYUBI
			afGetHidukeTitle = "受注日"
		Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
			afGetHidukeTitle = "納品日"
	End Select

End Function
%>
<%
Function afGetPdfHidukeTitle()
'************************************************************************
'*  関数名　　　: afGetPdfHidukeTitle
'*  機能概要　　: 日付タイトルを返す
'*  引数　　　　: 無し
'*  戻り値　　　: 日付タイトル[発注日/納品日]
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.6.15 新規作成 by 神田
'*	 　　　　   : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'************************************************************************

	Select Case Cint(Request("rdoHidukeSitei"))
		Case P_CON_HIDUKESITEI_JUTYUBI
			afGetPdfHidukeTitle = "発注日"
		Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
			afGetPdfHidukeTitle = "納品日"
	End Select

End Function
%>

<%
Function afGetPdfHidukeReverseTitle()
'************************************************************************
'*  関数名　　　: afGetPdfHidukeReverseTitle
'*  機能概要　　: 日付タイトルを返す(指定しているものの逆)
'*  引数　　　　: 無し
'*  戻り値　　　: 日付タイトル[発注日/納品日]
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.6.15 新規作成 by 神田
'*	 　　　　   : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'************************************************************************

	Select Case Cint(Request("rdoHidukeSitei"))
		Case P_CON_HIDUKESITEI_JUTYUBI
			afGetPdfHidukeReverseTitle = apstrLabelNohinbi
		Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
			afGetPdfHidukeReverseTitle = apstrLabelHacchubi
	End Select

End Function
%>

<%
Function afGetTanniTitle()
'************************************************************************
'*  関数名　　　: afGetTanniTitle
'*  機能概要　　: 単位タイトルを返す
'*  引数　　　　: 無し
'*  戻り値　　　: 単位タイトル[単価単位/発注単位
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.6.15 新規作成 by 神田
'************************************************************************

	Select Case Cint(Request("rdoShokuzaiTanni"))
		Case P_CON_SHOKUZAITANNI_TANKA
			afGetTanniTitle = "単価単位"
		Case P_CON_SHOKUZAITANNI_HACCHU
			afGetTanniTitle = "発注単位"
	End Select

End Function
%>



<%
Function afGetHacchuKbnTitle()
'************************************************************************
'*  関数名　　　: afGetHacchuKbnTitle
'*  機能概要　　: 発注区分対象タイトルを返す
'*  引数　　　　: 無し
'*  戻り値　　　: 発注区分対象タイトル[全て/通常発注分/通常締後の追加発注分のみ]
'*  備考　　　　: 
'*  更新履歴　　: Rev 14.12.4  発注区分対象追加対応 by 藤本
'************************************************************************

	Select Case Cint(Request("hidHacchuKbn"))
		Case P_CON_HATTYU_KBN_ALL
			afGetHacchuKbnTitle = "全て"
		Case P_CON_HATTYU_KBN_NORMAL
			afGetHacchuKbnTitle = "通常発注分"
		Case Else
			afGetHacchuKbnTitle = "通常締後の追加発注分のみ"
	End Select

End Function
%>

<%
Function afGetDenpyoShubetuTitle()
'************************************************************************
'*  関数名　　　: afGetDenpyoShubetuTitle
'*  機能概要　　: 伝票種別タイトルを返す
'*  引数　　　　: 無し
'*  戻り値　　　: 伝票種別タイトル[全て/通常伝票/直送伝票]
'*  備考　　　　: 
'*  更新履歴    : Rev 24.1.18  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） 新規作成 by 白水
'************************************************************************

	Select Case Cint(Request("hidDenpyoShubetu"))
		Case P_CON_DENPYO_SHUBETU_ALL
			afGetDenpyoShubetuTitle = "全て"
		Case P_CON_DENPYO_SHUBETU_NORMAL
			afGetDenpyoShubetuTitle = "通常"
		Case Else
			afGetDenpyoShubetuTitle = "お客様直送"
	End Select

End Function
%>

<%
Function afFormatNumber(ByVal vNumber)
'************************************************************************
'*  関数名		: afFormatNumber
'*  機能概要	: 数値を3桁区切りでフォーマット
'*  引数		: vNumber：数値
'*  戻り値		: 数値
'*  備考		:
'*  更新履歴	: Rev.11.11.21 新規作成 by 田坂
'************************************************************************

	afFormatNumber = FormatNumber(vNumber, 0, -1, 0, -1)

End Function
%>

<%
Function afFormatPdfNumber(ByVal vNumber)
'************************************************************************
'*  関数名		: afFormatPdfNumber
'*  機能概要	: 数値を3桁区切りでフォーマット & 表示単位により小数桁数をセット
'*  引数		: vNumber：数値
'*  戻り値		: 数値
'*  備考		: 単価単位:小数第3位まで表示
'*  　　　　　　: 発注単位:小数第1位まで表示
'*  更新履歴	: Rev.11.11.21 新規作成 by 田坂
'************************************************************************

	Select Case CInt(Request("rdoShokuzaiTanni"))
		Case P_CON_SHOKUZAITANNI_TANKA
			afFormatPdfNumber = FormatNumber(vNumber, 3, -1, 0, -1)
		Case P_CON_SHOKUZAITANNI_HACCHU
			afFormatPdfNumber = FormatNumber(vNumber, 1, -1, 0, -1)
	End Select

End Function
%>

<%
Function afInsertWorkPreview()
'************************************************************************
'*  関数名      : afInsertWorkPreview
'*  機能概要    : ワークデータの登録(帳票)
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev.11.11.24 新規作成 by 田坂
'*              : Rev.12.9.19  発注コメント機能追加 by tamura
'*              : Rev 13.12.5  複数便対応、伝票判別、ﾋﾟｯｷﾝｸﾞ日検索の追加 by 内田
'*              : Rev 14.12.4  発注区分対象追加対応 by 藤本
'*              : Rev 16.2.5   明細表示時（食材単位）の総合計の不具合修正 by 森川
'*              : Rev 19.6.11 【保守対応】食材の開始終了日の判断間違いを修正  by tamura
'*              : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
    Dim xSql
    Dim xDateFrom
    Dim xDateTo
    Dim xSuuryoSql

    Dim xObjSelectItem
    'サブクエリの準備
    Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
    xObjSelectItem.Select_KigyoItem = True
    xObjSelectItem.Select_ShiiresakiItem = True

On Error Resume Next

    afInsertWorkPreview = False

    objConn.commandTimeOut = 120
    
    xDateFrom = Request("DateFrom")
    Select Case Cint(Request("rdoDateKikan"))
        Case P_CON_HIDUKESITEI_TANJITU
            xDateTo = Request("DateFrom")
        Case P_CON_HIDUKESITEI_HANNI
            xDateTo = Request("DateTo")
    End Select

    '発注数量/出荷数量どちらを使用するか
    xSuuryoSql = ""
    If Not CStr(Request("chkDenpyo")) Then
        '修正・追加伝票を含まない
        '  数量の算出
        Select Case CInt(Request("rdoShokuzaiTanni"))
            Case P_CON_SHOKUZAITANNI_TANKA
                '発注数量 * 発注入数 [小数第4位四捨五入]
                xSuuryoSql = xSuuryoSql & " ROUND( "
                xSuuryoSql = xSuuryoSql & "         S_入出荷予定伝票MF.発注数量 * COALESCE(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, 発注入数, 1) "
                xSuuryoSql = xSuuryoSql & "      , 3 ) "
            Case P_CON_SHOKUZAITANNI_HACCHU
                '[小数第2位四捨五入]
                xSuuryoSql = xSuuryoSql & " ROUND( S_入出荷予定伝票MF.発注数量 , 1) "
        End  Select
    Else
        '修正・追加伝票を含む
        '  数量の算出
        Select Case CInt(Request("rdoShokuzaiTanni"))
            Case P_CON_SHOKUZAITANNI_TANKA
                '[小数第4位四捨五入]
                xSuuryoSql = xSuuryoSql & " ROUND( S_入出荷予定伝票MF.出荷数量 , 3) "
            Case P_CON_SHOKUZAITANNI_HACCHU
                '発注数量 / 発注入数 [小数第2位四捨五入]
                xSuuryoSql = xSuuryoSql & " ROUND( "
                xSuuryoSql = xSuuryoSql & "        S_入出荷予定伝票MF.出荷数量 / COALESCE(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, 発注入数, 1) "
                xSuuryoSql = xSuuryoSql & "      , 1 ) "
        End  Select
    End If

    'SQL作成
    xSql = ""
    xSql = xSql & "INSERT INTO SVJ_受注照会"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 伝票番号"
    xSql = xSql & "     , 行番号"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名"
    xSql = xSql & "     , 指定日"
    xSql = xSql & "     , 明細日"
    xSql = xSql & "     , 食材CD"
    xSql = xSql & "     , 食材名"
    xSql = xSql & "     , 規格"
    xSql = xSql & "     , 入数"
    xSql = xSql & "     , 数量"
    xSql = xSql & "     , 単位"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , 部門名称"
    xSql = xSql & "     , 科目CD"
    xSql = xSql & "     , 科目名称"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 企業名"
    xSql = xSql & "     , 更新フラグ"
    xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日"
    xSql = xSql & "     , 発注区分対象 "
    xSql = xSql & "     , 伝票種別 "
    xSql = xSql & "     , 直送先名 "
    xSql = xSql & "     , 直送備考 "
    xSql = xSql & "     , 伝票備考 "
    xSql = xSql & "     , 帳票表示備考 "
    xSql = xSql & "     ) "
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            '**** SELECT ************************
            xSql = xSql & " SELECT "
            xSql = xSql & "        SESSIONID "
            xSql = xSql & "      , 作成日時 "
            xSql = xSql & "      , 企業伝票番号 "
            xSql = xSql & "      , 行番号 "
            xSql = xSql & "      , 店舗CD "
            xSql = xSql & "      , 店舗名称 "
            xSql = xSql & "      , 指定日 "
            xSql = xSql & "      , '' AS 明細日 "
            xSql = xSql & "      , 業者食材CD "
            xSql = xSql & "      , 業者食材名称 "
            xSql = xSql & "      , 規格 "
            xSql = xSql & "      , 発注入数 "
            xSql = xSql & "      , SUM(数量) AS 数量 "
            xSql = xSql & "      , 発注単位 "
            xSql = xSql & "      , 部門CD "
            xSql = xSql & "      , 部門名称 "
            xSql = xSql & "      , 科目CD "
            xSql = xSql & "      , 科目名称 "
            xSql = xSql & "      , 企業CD "
            xSql = xSql & "      , 企業略称 "
            xSql = xSql & "      , 更新ﾌﾗｸﾞ "
            xSql = xSql & "      , 配送ﾊﾟﾀｰﾝCD"
            xSql = xSql & "      , 配送ﾊﾟﾀｰﾝ名称"
            xSql = xSql & "      , ﾋﾟｯｷﾝｸﾞ日"
            xSql = xSql & "      , 発注区分対象 "
            xSql = xSql & "      , 伝票種別 "
            xSql = xSql & "      , 直送先名 "
            xSql = xSql & "      , 直送備考 "
            xSql = xSql & "      , 伝票備考 "
            xSql = xSql & "      , 帳票表示備考 "
            xSql = xSql & "   FROM ( "
    End Select
    '**** SELECT ************************
    xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID "
    xSql = xSql & "     , '" & apstrSysDate & "' AS 作成日時 "
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & "     , S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & "     , S_入出荷予定伝票MF.行番号"
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "     , 0 AS 企業伝票番号"
            xSql = xSql & "     , 0 AS 行番号"
    End Select
    xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD"
    'トーホー様企業と取引のある仕入先が存在フラグかつ受注内容出力単位：食材単位のプレビュー押下時
    If CStr(Request("hidExistTohoTradeKigyoFlg")) And (Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Or Cint(Request("Phase")) = P_CON_PHASE_SELECTPDF) And CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_SHOKUZAI Then
        xSql = xSql & "     , CASE WHEN DATALENGTH(M_店舗.店舗名称) <= " & P_CON_CHOHYO_TENPONANE_MAXLENGTH & " "
        xSql = xSql & "            THEN M_店舗.店舗名称 "
        xSql = xSql & "            WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考,'') <> '' "
        xSql = xSql & "            THEN CONVERT(VARCHAR("& P_CON_CHOHYO_TENPONANE_MAXLENGTH & "),M_店舗.店舗名称) + '...'"
        xSql = xSql & "            WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 1 AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称,'') <> '' "
        xSql = xSql & "            THEN CONVERT(VARCHAR("& P_CON_CHOHYO_TENPONANE_MAXLENGTH & "),M_店舗.店舗名称) + '...'"
        xSql = xSql & "            ELSE M_店舗.店舗名称 " 
        xSql = xSql & "       END AS 店舗名称 "
    Else
        xSql = xSql & "     , M_店舗.店舗名称 "
    End If
    '出力単位
    Select Case Cint(Request("rdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
            xSql = xSql & "     , S_入出荷予定伝票HF.発注日 AS 指定日 "
            xSql = xSql & "     , S_入出荷予定伝票HF.仕入日 AS 明細日 "
        Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
            xSql = xSql & "     , S_入出荷予定伝票HF.仕入日 AS 指定日 "
            xSql = xSql & "     , S_入出荷予定伝票HF.発注日 AS 明細日 "
    End Select
    xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD"
    xSql = xSql & "     , ISNULL( 業者食材名称, '') AS 業者食材名称"
    xSql = xSql & "     , ISNULL( 規格, '') AS 規格"
    xSql = xSql & "     , COALESCE(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, 発注入数, 0) AS 発注入数"
    '数量
    xSql = xSql & "     , ISNULL( CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 "
    xSql = xSql & "                    THEN -1 * " & xSuuryoSql
    xSql = xSql & "                    ELSE " & xSuuryoSql
    xSql = xSql & "               END ,0) AS 数量 "
    Select Case CInt(Request("rdoShokuzaiTanni"))
        Case P_CON_SHOKUZAITANNI_TANKA
            xSql = xSql & "     , ISNULL( M_単位.単位名称, '') AS 発注単位"
        Case P_CON_SHOKUZAITANNI_HACCHU
            xSql = xSql & "     , COALESCE(RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)), M_単位.単位名称, '') AS 発注単位"
    End Select
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & "     , ISNULL(S_入出荷予定伝票HF.部門CD,0) AS 部門CD "
            xSql = xSql & "     , ISNULL(M_部門.部門名称,'') AS 部門名称 "
            '出力条件
            If Request("chkShuturyokuJouken") Then
                xSql = xSql & "     , S_入出荷予定伝票HF.科目CD"
                xSql = xSql & "     , M_科目.科目名称"
            Else
                xSql = xSql & "     , 0 科目CD"
                xSql = xSql & "     , '' 科目名称"
            End If
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "     , 0 AS 部門CD"
            xSql = xSql & "     , '' AS 部門名称"
            xSql = xSql & "     , 0 AS 科目CD"
            xSql = xSql & "     , '' AS 科目名称"
    End Select
    xSql = xSql & "     , S_入出荷予定伝票HF.企業CD"
    xSql = xSql & "     , M_企業.企業略称"
    xSql = xSql & "     , S_入出荷予定伝票HF.更新ﾌﾗｸﾞ"
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
        '配送パターン集約OFFの場合
        xSql = xSql & "     , ISNULL(S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, -999) AS 配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "     , CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0"
        xSql = xSql & "         THEN '基本配送'"
        xSql = xSql & "         ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '')"
        xSql = xSql & "         END AS 配送ﾊﾟﾀｰﾝ名称"
    Else
        xSql = xSql & "     , -999 AS 配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "     , '' AS 配送ﾊﾟﾀｰﾝ名称"
    End If
    If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
        xSql = xSql & "     , ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') AS ﾋﾟｯｷﾝｸﾞ日"
    Else
        xSql = xSql & "     , '' AS ﾋﾟｯｷﾝｸﾞ日"
    End If
    
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & "     , ISNULL(追加配送区分,0) AS 発注区分対象 "
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "     , 0 AS 発注区分対象 "
    End Select

    'トーホー様企業と取引のある仕入先の場合、S_ﾄｰﾎｰ発注伝票付加情報HFを取得
    '直送先情報
    If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        xSql = xSql & "     , ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) AS 伝票種別 "
        xSql = xSql & "     , ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称,'') AS 直送先名 "
    Else
        xSql = xSql & "     , 0 AS 伝票種別 "
        xSql = xSql & "     , '' AS 直送先名 "
    End If
    '直送備考、伝票備考
    If CStr(Request("hidExistTohoTradeKigyoFlg")) _
    And Not (Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Or Cint(Request("Phase")) = P_CON_PHASE_SELECTPDF) _
    And CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO Then
        xSql = xSql & "     , ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送備考,'') AS 直送備考 "
        xSql = xSql & "     , ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考,'') AS 伝票備考 "
    Else
        xSql = xSql & "     , '' AS 直送備考 "
        xSql = xSql & "     , '' AS 伝票備考 "
    End If
    '帳票表示備考
    If CStr(Request("hidExistTohoTradeKigyoFlg")) _
    And (Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Or Cint(Request("Phase")) = P_CON_PHASE_SELECTPDF) Then
        Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
            Case P_CON_SHUTURYOKUTANNI_DENPYO
                xSql = xSql & "     , CASE WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 THEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考,'') "
                xSql = xSql & "            WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 1 THEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送備考,'') "
                xSql = xSql & "            ELSE '' " 
                xSql = xSql & "       END AS 帳票表示備考 "
            Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
                xSql = xSql & "     , CASE WHEN DATALENGTH(ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称,'')) > " & P_CON_CHOHYO_CHOKUSOUSAKI_MAXLENGTH
                xSql = xSql & "            THEN CONVERT(VARCHAR(" & P_CON_CHOHYO_CHOKUSOUSAKI_MAXLENGTH & "),ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称,'')) + '...' "
                xSql = xSql & "            ELSE CONVERT(VARCHAR(" & P_CON_CHOHYO_CHOKUSOUSAKI_MAXLENGTH & "),ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称,'')) + ' ' " 
                xSql = xSql & "       END + "
                xSql = xSql & "       CASE WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考,'') <> '' THEN '(備考有)' "
                xSql = xSql & "            WHEN ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 1 AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.直送備考,'') <> '' THEN '(備考有)' "
                xSql = xSql & "            ELSE '' " 
                xSql = xSql & "       END AS 帳票表示備考 "
            Case Else
                xSql = xSql & "     , '' AS 帳票表示備考 "
        End Select
    Else
        xSql = xSql & "     , '' AS 帳票表示備考 "
    End If
    
    '**** FROM ************************
    xSql = xSql & "  FROM S_入出荷予定伝票HF"
    '**** JOIN ************************
    xSql = xSql & "  INNER JOIN"
    xSql = xSql & "       S_入出荷予定伝票MF"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
    If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        xSql = xSql & "  LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF "
        xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
        xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
    end if
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       S_入出荷予定伝票ｻﾌﾞHF"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先配送ﾊﾟﾀｰﾝ"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
    xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & "  LEFT JOIN ("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSql = xSql & "       ) AS VM_企業店舗食材" 
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD" 
    xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD" 
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD"
    '企業CD
    If Request("SKigyoSelector") Then
        xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD IN (" & Request("SKigyoSelector") & ")"
    End If
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= VM_企業店舗食材.開始日 "
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.終了日 "

    xSql = xSql & " INNER JOIN"
    xSql = xSql & "      (SELECT 企業CD,仕入先CD,ﾄｰﾎｰ発注グループ利用フラグ FROM M_企業仕入先 WHERE M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
        '企業CD
        If Request("SKigyoSelector") Then
            xSql = xSql & "       AND 企業CD IN (" & Request("SKigyoSelector") & ")"
        End If
    xSql = xSql & "       ) AS M_企業仕入先"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD" 
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD" 
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT * FROM M_店舗仕入先選択 WHERE 仕入先CD=" & Session("wk_ComCD")
    xSql = xSql & "         AND 取引終了日 >= '" & Format(Now(), "yyyy/mm/dd") & "'"
    xSql = xSql & "       ) AS M_店舗仕入先選択"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_店舗仕入先選択.企業CD" 
    xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = M_店舗仕入先選択.店舗CD" 
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = M_店舗仕入先選択.仕入先CD" 
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_科目"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_科目.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.科目CD = M_科目.科目CD"
    Select Case CInt(Request("rdoShokuzaiTanni"))
        Case P_CON_SHOKUZAITANNI_TANKA
            xSql = xSql & "  LEFT JOIN M_単位"
            xSql = xSql & "    ON VM_企業店舗食材.単価単位 = M_単位.単位CD"
        Case P_CON_SHOKUZAITANNI_HACCHU
            xSql = xSql & "  LEFT JOIN M_単位"
            xSql = xSql & "    ON VM_企業店舗食材.発注単位 = M_単位.単位CD"
    End Select
    xSql = xSql & "  LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報MF"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報MF.企業伝票番号"
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報MF.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票MF.行番号 = S_ﾄｰﾎｰ発注伝票付加情報MF.行番号"
    xSql = xSql & "   AND RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)) <> '' "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_部門"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_部門.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = M_部門.店舗CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.部門CD = M_部門.部門CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_企業.企業CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先"
    xSql = xSql & "    ON M_仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD"
    If (Request("EigyoshoSelector") = "") And (apintSelectEigyoshoCD <> 9999) Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,0 as chk_Cd FROM M_仕入先営業所設定 WHERE 仕入先CD =" & Session("wk_ComCD")
        xSql = xSql & "            UNION"
        xSql = xSql & "        SELECT S_入出荷予定伝票HF.企業CD,S_入出荷予定伝票HF.店舗CD,S_入出荷予定伝票HF.仕入先CD,仕入先営業所CD as 営業所CD,1 as chk_Cd "
        xSql = xSql & "          FROM S_入出荷予定伝票HF ,M_仕入先営業所設定"
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            xSql = xSql & "             , S_入出荷予定伝票ｻﾌﾞHF"
        End If
        xSql = xSql & "         WHERE S_入出荷予定伝票HF.仕入先CD =" & Session("wk_ComCD")
        Select Case Cint(Request("rdoHidukeSitei"))
            Case P_CON_HIDUKESITEI_JUTYUBI
            '受注日
                If Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Then
                    xSql = xSql & "       AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
                End If

            Case P_CON_HIDUKESITEI_NOUHINBI
            '納品日
                If Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Then
                    xSql = xSql & "       AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
                End If
                If Not CStr(Request("chkDenpyo")) Then
                    xSql = xSql & "       AND 発注日 <> '' AND 発注日 IS NOT NULL"
                End If
            Case P_CON_HIDUKESITEI_PICKINGBI
            'ﾋﾟｯｷﾝｸﾞ日
                If Cint(Request("Phase")) = P_CON_PHASE_PREVIEW Then
                    xSql = xSql & "       AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
                End If
                If Not CStr(Request("chkDenpyo")) Then
                    xSql = xSql & "       AND 発注日 <> '' AND 発注日 IS NOT NULL"
                End If
        End Select
        xSql = xSql & "           AND 仕入先営業所CD =" & apintSelectEigyoshoCD
        xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD = M_仕入先営業所設定.企業CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.店舗CD = M_仕入先営業所設定.店舗CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所設定.仕入先CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD <> M_仕入先営業所設定.営業所CD"
        If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
            xSql = xSql & "             AND S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
            xSql = xSql & "             AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
        End If
        xSql = xSql & "       ) TMP_営業所"
        xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = TMP_営業所.企業CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = TMP_営業所.店舗CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = TMP_営業所.仕入先CD"
    End If
    '**** WHERE ************************
    xSql = xSql & " WHERE S_入出荷予定伝票HF.仕入先CD = " & Session("wk_ComCd")
    
    '営業所セレクトによる絞り込み
    Select Case apintSelectEigyoshoCD
        Case 9999
            '営業所セレクトで"全ての営業所"を選択の場合
            '　ログオン営業所のほか、トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
            xSql = xSql & " AND (   [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
            xSql = xSql & "      OR S_入出荷予定伝票HF.仕入先営業所CD = " & apintLogonEigyoshoCd
            If CInt(apintLogonEigyoshoCd) = 0 Then
                '営業所なしユーザの場合
                '　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
                xSql = xSql & "      OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
            End If
            xSql = xSql & ")"
        Case 0
            '営業所セレクトで"営業所無し"を選択の場合
            xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD =" & apintSelectEigyoshoCD
            If (Request("EigyoshoSelector") = "") Then
                xSql = xSql & " AND (TMP_営業所.営業所CD IS NULL OR TMP_営業所.CHK_CD = 1)"
            End If
            If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
                'ログオン営業所と営業所セレクト選択が異なる場合
                '　発注グループ利用企業仕入先のみを表示可とする
                xSql = xSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
            End If
        Case Else
            '営業所セレクトで営業所選択が有る場合
            xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD =" & apintSelectEigyoshoCD
            If (Request("EigyoshoSelector") = "") Then
                xSql = xSql & " AND (TMP_営業所.営業所CD = " & apintSelectEigyoshoCD & " OR TMP_営業所.CHK_CD = 1)"
            End If
            If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
                'ログオン営業所と営業所セレクト選択が異なる場合
                '　発注グループ利用企業仕入先のみを表示可とする
                xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
                If CInt(apintLogonEigyoshoCd) = 0 Then
                    '営業所無しユーザの場合
                    '　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
                    xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
                End If
                xSql = xSql & ")"
            End If
    End Select
    
    
    If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
        xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
    End If
    If CStr(Trim(Request("Date"))) = "" Then
    'プレビューボタン・検索ボタン押下時・明細単位で検索後のプレビュー
        '企業CD
        If Request("SKigyoSelector") Then
            xSql = xSql & "       AND S_入出荷予定伝票HF.企業CD IN (" & Request("SKigyoSelector") & ")"
        End If
        '出力単位
        Select Case Cint(Request("rdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
            xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        Case P_CON_HIDUKESITEI_NOUHINBI
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("chkDenpyo")) Then
                xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 <> ''"
            End If
        Case P_CON_HIDUKESITEI_PICKINGBI
            xSql = xSql & "   AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日,  S_入出荷予定伝票HF.仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("chkDenpyo")) Then
                xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 <> ''"
            End If
        End Select
    Else
    '選択データ出力ボタン・受注明細表示ボタン押下時
        '企業CDと日付で繰り返し
        xSql = xSql & "                     AND ("
        Dim xArrDate
        Dim xArrKigyouCD
        Dim xArrSelectedKey
        Dim xKigyouCD
        Dim xTenpoCD
        Dim xIdx
        Dim xArrHaisoCD
        Dim xHaisoCD
        Dim xArrPickingBi
        Dim xPickingBi
        
        xArrDate = Split(Request.Form("Date"),",")
        xArrKigyouCD = Split(Request.Form("KigyouCD"),",")
        xArrSelectedKey = Split(Request.Form("SelectedKey"),",")
        xArrHaisoCD = Split(Request.Form("HaisoCD"),",")
        xArrPickingBi = Split(Request.Form("PickingBi"),",")
        
        For xIdx = 0 To Ubound(xArrDate)
            If Instr(xArrSelectedKey(xIdx),"_") = 0 Then
                '出力区分：企業単位の場合
                xKigyouCD = xArrKigyouCD(xIdx)
                xHaisoCD = xArrHaisoCD(xIdx)
                xPickingBi = xArrPickingBi(xIdx)
            Else
                '出力区分：店舗単位の場合
                xKigyouCD = Left(xArrKigyouCD(xIdx),InStrRev(xArrKigyouCD(xIdx),"_") - 1)
                xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_") + 1)
                xHaisoCD = xArrHaisoCD(xIdx)
                xPickingBi = xArrPickingBi(xIdx)
            End If

            'ﾋﾟｯｷﾝｸﾞ日の設定がない場合
            If xPickingBi = "0000/00/00" Then
                xPickingBi = ""
            End If

            If xIdx <> 0 Then
                xSql = xSql & "                         OR"
            End If
            '出力単位
            Select Case Cint(Request("rdoHidukeSitei"))
            Case P_CON_HIDUKESITEI_JUTYUBI
                xSql = xSql & "                         (S_入出荷予定伝票HF.発注日 = '" & xArrDate(xIdx) & "'"
            Case P_CON_HIDUKESITEI_NOUHINBI
                xSql = xSql & "                         (S_入出荷予定伝票HF.仕入日 = '" & xArrDate(xIdx) & "'"
            Case P_CON_HIDUKESITEI_PICKINGBI
                xSql = xSql & "                         (S_入出荷予定伝票HF.仕入日 = '" & xArrDate(xIdx) & "'"
                xSql = xSql & "                         AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') = '" & xPickingBi & "'"
            End Select
            xSql = xSql & "                          AND S_入出荷予定伝票HF.企業CD = " & xKigyouCD
            If Instr(xArrSelectedKey(xIdx),"_") <> 0 Then
                '出力区分：店舗単位の場合
                xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_")+1)
                xSql = xSql & "                          AND S_入出荷予定伝票HF.店舗CD = " & xTenpoCD
            End If
            If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                '配送パターン集約OFFの場合
                xSql = xSql & "                          AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, -999) = " & xHaisoCD
            End If
            xSql = xSql & "                          )"
        Next
        xSql = xSql & "                     )"

        '出力単位
        Select Case Cint(Request("rdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
            If Not CStr(Request("chkDenpyo")) Then
                xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 <> ''"
            End If
        End Select
    End If
    '科目CD
    If Request("SKamokuSelector") <> "" And Request("SKamokuSelector") <> "0" Then
        xSql = xSql & "       AND S_入出荷予定伝票HF.科目CD IN (" & Request("SKamokuSelector") & ")"
    End If
    
    '発注区分対象 絞り込み
    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_NYUUSYUKKA_SUB)

    '伝票種別 絞り込み
    If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        Select Case Cint(Request("hidDenpyoShubetu"))
            Case P_CON_DENPYO_SHUBETU_NORMAL
                xSql = xSql & "   AND ISNULL(S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別,0) = 0 "
            Case P_CON_DENPYO_SHUBETU_CHOKUSOU
                xSql = xSql & "   AND S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別 IN (1,2) "
        End Select
    End If
    
     ' 参照可能店舗が存在しない企業を省く
    xSql = xSql & afCreateSqlFromWhere_ReferenceableTenpo()
   
    '**** GROUP BY ************************
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & " ) WK_TABLE "
            xSql = xSql & " GROUP BY "
            xSql = xSql & "          SESSIONID "
            xSql = xSql & "        , 作成日時 "
            xSql = xSql & "        , 企業伝票番号 "
            xSql = xSql & "        , 行番号 "
            xSql = xSql & "        , 店舗CD "
            xSql = xSql & "        , 店舗名称 "
            xSql = xSql & "        , 指定日 "
            xSql = xSql & "        , 業者食材CD "
            xSql = xSql & "        , 業者食材名称 "
            xSql = xSql & "        , 規格 "
            xSql = xSql & "        , 発注入数 "
            xSql = xSql & "        , 発注単位 "
            xSql = xSql & "        , 部門CD "
            xSql = xSql & "        , 部門名称 "
            xSql = xSql & "        , 科目CD "
            xSql = xSql & "        , 科目名称 "
            xSql = xSql & "        , 企業CD "
            xSql = xSql & "        , 企業略称 "
            xSql = xSql & "        , 更新フラグ "
            xSql = xSql & "        , 配送ﾊﾟﾀｰﾝCD "
            xSql = xSql & "        , 配送ﾊﾟﾀｰﾝ名称 "
            xSql = xSql & "        , ﾋﾟｯｷﾝｸﾞ日 "
            xSql = xSql & "        , 発注区分対象 "
            xSql = xSql & "        , 伝票種別 "
            xSql = xSql & "        , 直送先名 "
            xSql = xSql & "        , 直送備考 "
            xSql = xSql & "        , 伝票備考 "
            xSql = xSql & "        , 帳票表示備考 "
    End Select

    'アクションログ作成
    Call asPutActionLog("プレビュー：ワーク登録",xSql)

    'SQL実行
    objConn.execute xSql
    If Err <> 0 Then
        Call asOutputLogTxt("afInsertWorkPreview","ajax.asp",xSql,"")
        Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
        Exit Function
    End If


    '総合計の算出
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = ""
            xSql = xSql & " UPDATE SVJ_受注照会 "
            xSql = xSql & "    SET 総合計 = TBL_SUM.総合計 "
            xSql = xSql & " FROM SVJ_受注照会"
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "      SELECT SESSIONID "
            xSql = xSql & "           , 作成日時 "
            xSql = xSql & "           , 指定日 "
            xSql = xSql & "           , 食材CD "
            xSql = xSql & "           , 食材名 "
            xSql = xSql & "           , 規格 "
            xSql = xSql & "           , 入数 "
            xSql = xSql & "           , 単位 "
            xSql = xSql & "           , SUM(数量) AS 総合計 "
            xSql = xSql & "       FROM SVJ_受注照会 "
            xSql = xSql & "        WHERE SESSIONID = '" & Session.SessionID & "'"
            xSql = xSql & "          AND 作成日時  = '" & apstrSysDate & "'"
            xSql = xSql & "       GROUP BY SESSIONID "
            xSql = xSql & "              , 作成日時 "
            xSql = xSql & "              , 指定日 "
            xSql = xSql & "              , 食材CD "
            xSql = xSql & "              , 食材名 "
            xSql = xSql & "              , 規格 "
            xSql = xSql & "              , 入数 "
            xSql = xSql & "              , 単位"
            xSql = xSql & "  ) AS TBL_SUM "
            xSql = xSql & "   ON SVJ_受注照会.SESSIONID = TBL_SUM.SESSIONID "
            xSql = xSql & "   AND SVJ_受注照会.作成日時  = TBL_SUM.作成日時 "
            xSql = xSql & "   AND SVJ_受注照会.指定日  = TBL_SUM.指定日 "
            xSql = xSql & "   AND SVJ_受注照会.食材CD  = TBL_SUM.食材CD "
            xSql = xSql & "   AND SVJ_受注照会.食材名  = TBL_SUM.食材名 "
            xSql = xSql & "   AND SVJ_受注照会.規格  = TBL_SUM.規格 "
            xSql = xSql & "   AND SVJ_受注照会.入数  = TBL_SUM.入数 "
            xSql = xSql & "   AND SVJ_受注照会.単位  = TBL_SUM.単位 "
            xSql = xSql & "  WHERE SVJ_受注照会.SESSIONID = '" & Session.SessionID & "'"
            xSql = xSql & "    AND SVJ_受注照会.作成日時  = '" & apstrSysDate & "'"
            xSql = xSql & "   AND SVJ_受注照会.指定日  = TBL_SUM.指定日 "
            xSql = xSql & "   AND SVJ_受注照会.食材CD  = TBL_SUM.食材CD "
            xSql = xSql & "   AND SVJ_受注照会.食材名  = TBL_SUM.食材名 "
            xSql = xSql & "   AND SVJ_受注照会.規格  = TBL_SUM.規格 "
            xSql = xSql & "   AND SVJ_受注照会.入数  = TBL_SUM.入数 "
            xSql = xSql & "   AND SVJ_受注照会.単位  = TBL_SUM.単位 "

            'アクションログ作成
            Call asPutActionLog("プレビュー：ワーク登録(総合計)",xSql)

            'SQL実行
            objConn.execute xSql
            If Err <> 0 Then
                Call asOutputLogTxt("afInsertWorkPreview","ajax.asp",xSql,"")
                Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
                Exit Function
            End If
    End Select

    Set xObjSelectItem = Nothing

    '正常終了
    afInsertWorkPreview = True

End Function
%>

<%
Function afInsertWorkHattyuComment()
'************************************************************************
'*  関数名      : afInsertWorkHattyuComment
'*  機能概要    : 発注コメントワークデータの登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev.12.9.19 新規作成 by tamura
'*              : Rev 13.12.5 複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*              : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
    Dim xSql
    Dim xDateFrom
    Dim xDateTo
    Dim xSuuryoSql

On Error Resume Next

    afInsertWorkHattyuComment = False

    objConn.commandTimeOut = 120
    
    xDateFrom = Request("DateFrom")
    Select Case Cint(Request("rdoDateKikan"))
        Case P_CON_HIDUKESITEI_TANJITU
            xDateTo = Request("DateFrom")
        Case P_CON_HIDUKESITEI_HANNI
            xDateTo = Request("DateTo")
    End Select

    'SQL作成
    xSql = ""
    xSql = xSql & "INSERT INTO SVJ_受注照会"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 伝票番号"
    xSql = xSql & "     , 行番号"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名"
    xSql = xSql & "     , 指定日"
    xSql = xSql & "     , 明細日"
    xSql = xSql & "     , 食材CD"
    xSql = xSql & "     , 食材名"
    xSql = xSql & "     , 規格"
    xSql = xSql & "     , 入数"
    xSql = xSql & "     , 数量"
    xSql = xSql & "     , 単位"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , 部門名称"
    xSql = xSql & "     , 科目CD"
    xSql = xSql & "     , 科目名称"
    xSql = xSql & "     , 企業CD "
    xSql = xSql & "     , 企業名 "
    xSql = xSql & "     , 発注コメントID"
    xSql = xSql & "     , 発注コメント日付"
    xSql = xSql & "     , 発注コメント"
    xSql = xSql & "     , 発注コメント配送パターンCD"
    xSql = xSql & "     , 発注コメント当日フラグ"
    xSql = xSql & "     , 出力内容フラグ"
    xSql = xSql & "     , 発注区分対象 "
    xSql = xSql & "     , 伝票種別 "
    xSql = xSql & "     , 直送先名 "
    xSql = xSql & "     , 直送備考 "
    xSql = xSql & "     , 伝票備考 "
    xSql = xSql & "     , 帳票表示備考 "
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & Session.SessionID & "'"
    xSql = xSql & "     , '" & apstrSysDate & "'"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , H_発注コメントF.店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , H_発注コメントF." & afGetPdfHidukeTitle() & " AS 指定日 "  '出力単位
    xSql = xSql & "     ,'' AS 明細日 "
    xSql = xSql & "     , '' AS 業者食材CD"
    xSql = xSql & "     , '' AS 業者食材名称"
    xSql = xSql & "     , '' AS 規格"
    xSql = xSql & "     , 0 AS 発注入数"
    xSql = xSql & "     , 0 AS 発注数量"
    xSql = xSql & "     , '' AS 単位名称"
    xSql = xSql & "     , H_発注コメントF.部門CD"
    xSql = xSql & "     , isnull(M_部門.部門名称,'')"
    xSql = xSql & "     , 0 AS 科目CD"
    xSql = xSql & "     , '' AS 科目名称"
    xSql = xSql & "     , H_発注コメントF.企業CD "
    xSql = xSql & "     , 企業略称 "
    xSql = xSql & "     , ID"
    Select Case Cint(Request("rdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
        xSql = xSql & " , RIGHT(H_発注コメントF.納品日,5) + ' (' + left(datename(weekday,H_発注コメントF.納品日),1) + ')' AS 発注コメント日付" 
        Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
        xSql = xSql & " , RIGHT(H_発注コメントF.発注日,5) + ' (' + left(datename(weekday,H_発注コメントF.発注日),1) + ')' AS 発注コメント日付" 
    End Select
    xSql = xSql & "     , 発注コメント + '(' + (CASE WHEN H_発注コメントF.配送パターンCD = 0 THEN '基本配送' ELSE 配送パターン名称 END) + (CASE WHEN 当日フラグ = 1 THEN '(当日配送)' ELSE '' END) + ')'"
    xSql = xSql & "     , H_発注コメントF.配送パターンCD"
    xSql = xSql & "     , H_発注コメントF.当日フラグ"
    xSql = xSql & "     , 0 "
    xSql = xSql & "     , 0 "
    xSql = xSql & "     , 0 "
    xSql = xSql & "     , '' "
    xSql = xSql & "     , '' "
    xSql = xSql & "     , '' "
    xSql = xSql & "     , '' "
    xSql = xSql & "  FROM H_発注コメントF"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業"
    xSql = xSql & "    ON H_発注コメントF.企業CD = M_企業.企業CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
    xSql = xSql & "   ON H_発注コメントF.企業CD = M_店舗.企業CD"
    xSql = xSql & "   AND H_発注コメントF.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_部門"
    xSql = xSql & "    ON H_発注コメントF.企業CD = M_部門.企業CD"
    xSql = xSql & "   AND H_発注コメントF.店舗CD = M_部門.店舗CD"
    xSql = xSql & "   AND H_発注コメントF.部門CD = M_部門.部門CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先配送パターン"
    xSql = xSql & "    ON H_発注コメントF.企業CD = M_仕入先配送パターン.企業CD"
    xSql = xSql & "   AND H_発注コメントF.仕入先CD = M_仕入先配送パターン.仕入先CD"
    xSql = xSql & "   AND H_発注コメントF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送パターン.配送ﾊﾟﾀｰﾝCD"

    xSql = xSql & "   WHERE H_発注コメントF.仕入先CD = " & Session("wk_ComCd")
    If apintSelectEigyoshoCD <> 9999 Then
        xSql = xSql & "   AND H_発注コメントF.営業所CD = " & apintSelectEigyoshoCD
    End if
    xSql = xSql & "   AND H_発注コメントF.締フラグ = 1"
    If CStr(Request("SHaisoPatternSelector")) <> "-999" Then
        xSql = xSql & "   AND H_発注コメントF.配送ﾊﾟﾀｰﾝCD IN (" & Request("SHaisoPatternSelector") & ")"
    End If
    If CStr(Trim(Request("Date"))) = "" Then
    'プレビューボタン・検索ボタン押下時・明細単位で検索後のプレビュー
        '企業CD
        If Request("SKigyoSelector") Then
            xSql = xSql & "       AND H_発注コメントF.企業CD IN (" & Request("SKigyoSelector") & ")"
        End If
        '日付指定
        xSql = xSql & "       AND H_発注コメントF." & afGetPdfHidukeTitle() & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
    Else
    '選択データ出力ボタン・受注明細表示ボタン押下時
        '企業CDと日付で繰り返し
        xSql = xSql & "                     AND ("
        Dim xArrDate
        Dim xArrKigyouCD
        Dim xArrSelectedKey
        Dim xKigyouCD
        Dim xTenpoCD
        Dim xIdx
        xArrDate = Split(Request.Form("Date"),",")
        xArrKigyouCD = Split(Request.Form("KigyouCD"),",")
        xArrSelectedKey = Split(Request.Form("SelectedKey"),",")
        For xIdx = 0 To Ubound(xArrDate)
            If Instr(xArrSelectedKey(xIdx),"_") = 0 Then
                '出力区分：企業単位の場合
                xKigyouCD = xArrKigyouCD(xIdx)
            Else
                '出力区分：店舗単位の場合
                xKigyouCD = Left(xArrKigyouCD(xIdx),InStrRev(xArrKigyouCD(xIdx),"_") - 1)
                xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_") + 1)
            End If

            If xIdx <> 0 Then
                xSql = xSql & "                         OR"
            End If
            '出力単位
            xSql = xSql & "                         (H_発注コメントF." & afGetPdfHidukeTitle() & " = '" & xArrDate(xIdx) & "'"
            xSql = xSql & "                          AND H_発注コメントF.企業CD = " & xKigyouCD
            If Instr(xArrSelectedKey(xIdx),"_") <> 0 Then
                '出力区分：店舗単位の場合
                xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_")+1)
                xSql = xSql & "                          AND H_発注コメントF.店舗CD = " & xTenpoCD
            End If
            xSql = xSql & "                          )"
        Next
        xSql = xSql & "                     )"
    end if
    
        '発注区分対象 絞り込み
    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_HACCHU_COMMENT)

     ' 参照可能店舗が存在しない企業を省く
    xSql = xSql & "     AND NOT EXISTS ("
    xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
    xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = H_発注コメントF.企業CD"
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, H_発注コメントF.店舗CD)"
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = " & Session("wk_ComCD")
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = '" & Session("LogonID") & "'"
    xSql = xSql & " )"

    'アクションログ作成
    Call asPutActionLog("プレビュー：ワーク登録(発注コメント)",xSql)

    'SQL実行
    objConn.execute xSql
    If Err <> 0 Then
        Call asOutputLogTxt("afInsertWorkHattyuComment","ajax.asp",xSql,"")
        Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
        Exit Function
    End If


    '正常終了
    afInsertWorkHattyuComment = True

End Function
%>
<%
Function afGetPdfMeisaiData()
'************************************************************************
'*  関数名      : afGetPdfMeisaiData
'*  機能概要    : PDF明細データ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 11.11.21 新規作成 by 田坂
'*              : Rev.12.9.19  発注コメント機能追加 by tamura
'*              : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
Dim xSql
Dim xSql_Key
Dim xIdx

    afGetPdfMeisaiData = False

    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            '改ページ:店舗別
            xSql_Key = " RIGHT ('0000000' + CONVERT(VARCHAR, 企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, 店舗CD), 4) "
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            '改ページ:指定日
            xSql_Key = " 指定日 "
    End Select

    If Cint(Request("Phase")) = P_CON_PHASE_PAGE_MOVE Then
    'ページ遷移時
        apstrSysDate = CStr(Request("hidPdfSysDate"))
    End If

    '●改ページキー配列を取得する
    xSql = ""
    xSql = xSql & " SELECT 指定日"
    xSql = xSql & "      , " & xSql_Key & " AS 改ページキー "
    xSql = xSql & "  FROM SVJ_受注照会"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " GROUP BY "
    xSql = xSql & "       指定日 "
    If xSql_Key <> " 指定日 " Then
        xSql = xSql & "     , " & xSql_Key
    End If
    xSql = xSql & " ORDER BY "
    xSql = xSql & "       指定日"
    If xSql_Key <> " 指定日 " Then
        xSql = xSql & "     , " & xSql_Key
    End If
    'SQL実行
    Select Case cfMkArraySearchData(xSql, aplngPdfMeisaiKey, apstrPdfMeisaiKey, False)
        Case SQL_NG
            Call asOutputLogTxt("afGetPdfMeisaiData", "ajax.asp", xSql, "")
            asErrorHTML(P_CON_ERR_DATABASE_ERROR)
            Exit Function
        Case SQL_DATA_NONE,SQL_DATA_DEL
            asErrorHTML(P_CON_ERR_NODATA)
            '操作監視履歴(検索終了)
            If PG_KANSHI="ON" Then
                Call cfSrchWriteEndLog(False, apstrSysDate)
            End If
            Exit Function
    End Select

    '●表示するキー項目の設定
    If CStr(Request("hidPageBreak_Date")) = "" Or CStr(Request("hidPageBreak_Key")) = "" Then
    '引継キー項目が存在しない場合(受注内容表示ボタン押下時)
        apstrBreakDate = apstrPdfMeisaiKey(0, 0)
        apstrBreakKey  = apstrPdfMeisaiKey(1, 0)
    Else
    '引継キー項目が存在(次へ or 前へ の場合)
        apstrBreakDate = CStr(Request("hidPageBreak_Date"))
        apstrBreakKey  = CStr(Request("hidPageBreak_Key"))
    End If

    '●表示するデータを取得
    xSql = ""
    xSql = xSql & " SELECT 指定日 "
    xSql = xSql & "      , 企業CD "
    xSql = xSql & "      , 企業名 "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & "      , 店舗名 "
    xSql = xSql & "      , 部門CD "
    xSql = xSql & "      , 部門名称 "
    xSql = xSql & "      , 科目CD "
    xSql = xSql & "      , 科目名称 "
    xSql = xSql & "      , 明細日 "
    xSql = xSql & "      , 伝票番号 "
    xSql = xSql & "      , 食材CD "
    xSql = xSql & "      , 食材名 "
    xSql = xSql & "      , 規格 "
    xSql = xSql & "      , 入数 "
    xSql = xSql & "      , 数量 "
    xSql = xSql & "      , 単位 "
    xSql = xSql & "      , 総合計 "
    xSql = xSql & "      , 更新フラグ "
    xSql = xSql & "      , 配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "      , ﾋﾟｯｷﾝｸﾞ日 "
    '発注コメント表示チェック時
    if CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO and _
    CStr(Request("chkHattyuComment")) Then
        xSql = xSql & " ,発注コメント日付 "
        xSql = xSql & " ,発注コメント "
        xSql = xSql & " ,出力内容フラグ "
    Else
        xSql = xSql & " ,'' AS 発注コメント日付 "
        xSql = xSql & " ,'' AS 発注コメント "
        xSql = xSql & " ,0  AS 出力内容フラグ "
    end if
    xSql = xSql & "      , 発注区分対象 "
    xSql = xSql & "      , 伝票種別 "
    xSql = xSql & "      , 直送先名 "
    xSql = xSql & "      , 直送備考 "
    xSql = xSql & "      , 伝票備考 "
    xSql = xSql & "   FROM SVJ_受注照会"
    xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "    AND 指定日 = '" & apstrBreakDate & "'"
    If xSql_Key <> " 指定日 " Then
        xSql = xSql & "    AND " & xSql_Key & " = '" & apstrBreakKey & "'"
    End If
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & "  ORDER BY"
            xSql = xSql & "        指定日"
            xSql = xSql & "      , 企業CD"
            xSql = xSql & "      , 店舗CD"
            xSql = xSql & "      , 伝票種別 "
            xSql = xSql & "      , 直送先名 "
            xSql = xSql & "      , 部門CD"
            xSql = xSql & "      , 科目CD"
            xSql = xSql & "      , 伝票番号"
            xSql = xSql & "      , 行番号"
            xSql = xSql & "      , 食材CD"
            '発注コメント表示チェック時
            If CStr(Request("chkHattyuComment")) Then
                xSql = xSql & " ,出力内容フラグ,発注コメント日付,発注コメント配送パターンCD,発注コメント当日フラグ desc,発注コメントID"
            end if
            xSql = xSql & "      , 発注区分対象 "
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "  ORDER BY"
            xSql = xSql & "        指定日"
            xSql = xSql & "      , 食材CD"
            xSql = xSql & "      , 食材名"
            xSql = xSql & "      , 規格"
            xSql = xSql & "      , 入数"
            xSql = xSql & "      , 単位"
            xSql = xSql & "      , 企業CD"
            xSql = xSql & "      , 店舗CD"
            xSql = xSql & "      , 伝票種別 "
            xSql = xSql & "      , 直送先名 "
    End Select

    'アクションログ作成
    Call asPutActionLog("受注内容表示：データ抽出",xSql)

    '【20220530保守調査用ここから】
    If Session("wk_ComCD") = "5100511" Or Session("wk_ComCD") = "15104141" Or Session("wk_ComCD") = "13102275" Or Session("wk_ComCD") = "20104953" Then
        Call csOutputLogTxt(-1, "【調査用】" & xSql, "Error", "tjf010調査用")
    End If
    '【20220530保守調査用ここまで】

    'SQL実行
    Select Case cfMkArraySearchData(xSql, apLngMeisaiDataCount, apArrMeisaiData, False)
        Case SQL_NG
            Call asOutputLogTxt("afGetPdfMeisaiData", "ajax.asp", xSql, "")
            asErrorHTML(P_CON_ERR_DATABASE_ERROR)
            Exit Function
        Case SQL_DATA_NONE,SQL_DATA_DEL
            asErrorHTML(P_CON_ERR_NODATA)
            Exit Function
    End Select

    '正常終了
    afGetPdfMeisaiData = True

End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名    : afOpenRpt
'*  機能概要  : レポート表示
'*  引数      : 無し
'*  戻り値    : true : 成功  false : 失敗
'*  備考      :
'*  更新履歴  : Rev11.11.17 新規作成 by 田坂
'*            : Rev 12.9.19  発注コメント機能追加 by tamura
'*            : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
    Dim xobjSvf '帳票エンジン
    Dim fName
    Dim bRunSuccess

    afOpenRpt = False

    xSql = ""
    xSql = xSql & "SELECT *"
    If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
        '配送パターン集約OFFの場合
        xSql = xSql & " , 0 AS 配送集約ﾌﾗｸﾞ"
    Else
        xSql = xSql & " , 1 AS 配送集約ﾌﾗｸﾞ"
    End If
    xSql = xSql & " , " & Cint(Request("rdoHidukeSitei")) & " AS 日付指定ﾌﾗｸﾞ"
    xSql = xSql & " , " & Cint(apintHacchuKbnFlg) & " AS 発注区分対象ﾌﾗｸﾞ "
    '改ページ
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            If Cint(Request("rdoKaiPage")) = P_CON_KAIPAGE_NASI Then
            '改ページ:なし
                xSql = xSql & ", 指定日 + CONVERT(VARCHAR, 企業CD)  AS 改ページキー"
            Else
            '改ページ:店舗別
                xSql = xSql & ", 指定日 + RIGHT ('0000000' + CONVERT(VARCHAR, 企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, 店舗CD), 4)  AS 改ページキー"
            End If

        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            '改ページ:指定日
            xSql = xSql & ", 指定日"
            If Not CStr(Request("chkHaisoSyuyakuFlg")) Then
                '配送パターン集約OFFの場合、改ページキーに配送ﾊﾟﾀｰﾝCDを追加
                xSql = xSql & " + CONVERT(VARCHAR, 配送ﾊﾟﾀｰﾝCD)"
            End If
            If Cint(Request("rdoHidukeSitei")) = P_CON_HIDUKESITEI_PICKINGBI Then
                'ﾋﾟｯｷﾝｸﾞ日検索の場合、改ページキーにﾋﾟｯｷﾝｸﾞ日を追加
                xSql = xSql & " + CONVERT(VARCHAR, ﾋﾟｯｷﾝｸﾞ日)"
            End If
            xSql = xSql & " AS 改ページキー"
    End Select
    If Request("hidExistTohoTradeKigyoFlg") Then
        'TOHO取引有無フラグがONの場合
        xSql = xSql & " , 1 AS TOHO取引有無フラグ"
    Else
        xSql = xSql & " , 0 AS TOHO取引有無フラグ"
    End If

    xSql = xSql & "  FROM SVJ_受注照会"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & "  ORDER BY"
            xSql = xSql & "        指定日"
            xSql = xSql & "      , 企業CD"
            xSql = xSql & "      , 店舗CD"
            xSql = xSql & "      , 部門CD"
            xSql = xSql & "      , 科目CD"
            xSql = xSql & "      , 伝票種別 "
            xSql = xSql & "      , 直送先名 "
            xSql = xSql & "      , 伝票番号"
            xSql = xSql & "      , 行番号"
            xSql = xSql & "      , 食材CD"
            '発注コメント表示チェック時
            if CInt(Request("rdoJuchuShuturyokuTanni")) = P_CON_SHUTURYOKUTANNI_DENPYO and _
                CStr(Request("chkHattyuComment")) Then
                xSql = xSql & " ,出力内容フラグ,発注コメント日付,発注コメント配送パターンCD,発注コメント当日フラグ desc,発注コメントID"
            end if
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "  ORDER BY"
            xSql = xSql & "        指定日"
            xSql = xSql & "      , 食材CD"
            xSql = xSql & "      , 食材名"
            xSql = xSql & "      , 規格"
            xSql = xSql & "      , 入数"
            xSql = xSql & "      , 単位"
            xSql = xSql & "      , 企業CD"
            xSql = xSql & "      , 店舗CD"
            xSql = xSql & "      , 伝票種別 "
            xSql = xSql & "      , 直送先名 "
    End Select

    'アクションログ作成
    Call asPutActionLog("プレビュー：データ抽出",xSql)

    '帳票データの存在チェック
    Select Case csIsReportDataExist(xSql, False)
        Case SQL_NG
            Call asOutputLogTxt("afOpenRpt","ajax.asp",xSql,"")
            Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
            Exit Function
        Case SQL_DATA_NONE
            '操作監視履歴(検索終了)
            If PG_KANSHI="ON" Then
                Call cfSrchWriteEndLog(False, apstrSysDate)
            End If
            Call asErrorHTML(P_CON_ERR_NODATA)
            Exit Function
    End Select

    '帳票エンジンのオブジェクト生成
    Set xobjSvf = New SvfAccessor
    
    'レイアウトファイル名
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            '発注コメント表示チェック時
            If CStr(Request("chkHattyuComment")) Then
                xobjSvf.pLayoutFileName = P_CON_PROGRAM_ID & "_2.xml"
            else
                xobjSvf.pLayoutFileName = P_CON_PROGRAM_ID & ".xml"
            end if
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xobjSvf.pLayoutFileName = P_CON_PROGRAM_ID & "_1.xml"
    End Select
    'データ抽出SQL
    xobjSvf.pSql = xSql
    '出力形式(ページ,日付,時間)
    xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    '直接設定
    Select Case CInt(Request("rdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            Select Case Cint(Request("rdoHidukeSitei"))
                Case P_CON_HIDUKESITEI_JUTYUBI
                    xobjSvf.AddItemAssign "Text指定日", apstrLabelHacchubi
                    xobjSvf.AddItemAssign "Text明細日", apstrLabelNohinbi
                Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                    xobjSvf.AddItemAssign "Text指定日", apstrLabelNohinbi
                    xobjSvf.AddItemAssign "Text明細日", apstrLabelHacchubi
            End Select
        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            '日付名称
            Select Case Cint(Request("rdoHidukeSitei"))
                Case P_CON_HIDUKESITEI_JUTYUBI
                    xobjSvf.AddItemAssign "Text日付", apstrLabelHacchubi
                Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                    xobjSvf.AddItemAssign "Text日付", apstrLabelNohinbi
            End Select
    End Select
    '表示単位
    xobjSvf.AddItemAssign "表示単位", CStr(Request("rdoShokuzaiTanni"))
    '修正追加伝票
    If CStr(Request("chkDenpyo")) Then
        '含む
        xobjSvf.AddItemAssign "伝票ﾌﾗｸﾞ", "1"
    Else
        '含まない
        xobjSvf.AddItemAssign "伝票ﾌﾗｸﾞ", "0"
    End If
    '科目CD
    xobjSvf.AddItemAssign "科目ﾌﾗｸﾞ", CStr(Request("SKamokuSelector"))
    
    '帳票出力処理実行
    fName = xobjSvf.Execute()
    bRunSuccess = (fName <> "")
'    iWhichRpt = CInt(Request.QueryString("cboReport"))
    
    'オブジェクトの破棄
    Set xobjSvf = Nothing
    
    '操作監視履歴(検索終了)
    If (bRunSuccess And PG_KANSHI="ON") Then
        Call cfSrchWriteEndLog(False, apstrSysDate)
    End If


    '帳票表示HTMLの生成
    If bRunSuccess Then
        'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
        <script type="text/javascript">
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
            SubPdfWin = window.open('../<%=P_CON_PROGRAM_ID%>/pop_pdf.asp?hidPdfName=<%=fName%>&rdoJuchuShuturyokuTanni=<%=Request("rdoJuchuShuturyokuTanni")%>', '', jOption)
        //-->
        </script>
<%  Else
        '出力ｴﾗｰ
        Response.Write MSG_ERR055
    End If
    
    afOpenRpt = True

End Function
%>

<%
Function afDownLoad()
'************************************************************************
'*  関数名    : afDownLoad
'*  機能概要  : ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*  引数      : 無し
'*  戻り値    : true : 成功  false : 失敗
'*  備考      : 
'*  更新履歴  : Rev 11.11.21 新規作成 by 田坂
'*            : Rev.13.2.4   納品先追加対応(広島駅弁当) by 渡邉
'*            : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*            : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 19.4.4  【保守対応】ダウンロード時タイムアウト対応(LOOP JOIN 追加)  by tamura
'*            : Rev 19.4.11 【保守対応】ダウンロード時タイムアウト対応(OPTION(RECOMPILE) 追加)  by tamura
'*            : Rev 19.6.11 【保守対応】ダウンロード時タイムアウト対応(VJ_受注データDL2廃止 食材共通関数使用)  by tamura
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.3.21  V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 鶴丸
'*            : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xGyoshabetuSelect
    Dim xTempCnt
    Dim xTempCnt_csvOutPut
    Dim xFieldArray()
    Dim xFieldArray_csvOutPut()
    Dim xDataArray()
    Dim xGroup
    Dim xSuuryou
    Dim xDateFrom
    Dim xDateTo
    Dim xSubQueryGyoshaSetteiSql
    Dim xSubQueryCSVOutPutKoumoku
    Dim xSqlTemp
    Dim xParameterList


    Dim xObjSelectItem
    'サブクエリの準備
    Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
    xObjSelectItem.Select_KigyoItem = True
    xObjSelectItem.Select_ShiiresakiItem = True

    afDownLoad = False

    '日付の設定
    xDateFrom = Request("hidDateFrom")
    Select Case Cint(Request("hidrdoDateKikan"))
    Case P_CON_HIDUKESITEI_TANJITU
        xDateTo = xDateFrom
    Case P_CON_HIDUKESITEI_HANNI
        xDateTo = Request("hidDateTo")
    End Select
    
    '発注基本データ取得
    '    If Not afGetHKihonDate() Then
    '        Call asErrorHTML(99)
    '        Exit Function
    '    End If
        
    ' 自社管理コード使用フラグ = 1 の企業の数を取得
    if selectExistZisyaKanriCodeShiyouFlg()  = false then
       Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
       Exit Function
    end if
    
    'ﾌｨｰﾙﾄﾞ名取得(CSV出力分/ﾍｯﾀﾞ文字格納用として使用)
    xSubQueryGyoshaSetteiSql = "SELECT * FROM M_受注照会DL項目設定 WHERE 業者CD = " & Session("WK_ComCD")
    '****************************************
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   ﾍｯﾀﾞ項目名 "
    xSql = xSql & "   , 項目型 "
    xSql = xSql & "   , MNT_受注照会DL項目.項目ID "
    xSql = xSql & "   , CASE "
    xSql = xSql & "     WHEN EXISTS ( " & xSubQueryGyoshaSetteiSql & ")"
    xSql = xSql & "     THEN M_受注照会DL項目設定.項目順 "
    xSql = xSql & "     ELSE MNT_受注照会DL項目.項目順 "
    xSql = xSql & "     END AS 項目順 "
    xSql = xSql & " FROM"
    xSql = xSql & "   MNT_受注照会DL項目 "
    xSql = xSql & "   LEFT JOIN M_受注照会DL項目設定 "
    xSql = xSql & "     ON MNT_受注照会DL項目.項目ID = M_受注照会DL項目設定.項目ID "
    xSql = xSql & "     AND M_受注照会DL項目設定.業者CD = " & Session("WK_ComCD")
    xSql = xSql & " WHERE"
    xSql = xSql & "   ("
    xSql = xSql & "     CASE"
    xSql = xSql & "     WHEN EXISTS ( " & xSubQueryGyoshaSetteiSql & ")"
    xSql = xSql & "       THEN M_受注照会DL項目設定.項目ID"
    If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        xSql = xSql & "       ELSE CASE WHEN 標準項目区分 IN (1,2) THEN 1 ELSE 0 END"
    Else
        xSql = xSql & "       ELSE 標準項目区分"
    End If    
    xSql = xSql & "       END"
    xSql = xSql & "   ) = ("
    xSql = xSql & "     CASE"
    xSql = xSql & "       WHEN EXISTS ( " & xSubQueryGyoshaSetteiSql & ")"
    xSql = xSql & "       THEN MNT_受注照会DL項目.項目ID"
    xSql = xSql & "       ELSE 1"
    xSql = xSql & "       END"
    xSql = xSql & "   )"
    'M_取引設定.自社管理コード使用フラグ = 1 の企業が一件も存在しない場合
    If apZisyaKanriCodeFlg_Setting = 0 Then
        xSql = xSql & "       AND MNT_受注照会DL項目.項目ID <> " & P_CON_SHIIRESAKIZISYAKANRICODE
    End If

    'ここまでで、CSV出力する項目をとってくるSQLが出来るので、変数へ保存
    xSubQueryCSVOutPutKoumoku = xSql
    
    xSql = xSql & " ORDER BY"
    xSql = xSql & "  CASE"
    xSql = xSql & "    WHEN EXISTS ( " & xSubQueryGyoshaSetteiSql & ")"
    xSql = xSql & "    THEN M_受注照会DL項目設定.項目順 "
    xSql = xSql & "    ELSE MNT_受注照会DL項目.項目順 "
    xSql = xSql & "    END "

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt_csvOutPut, xFieldArray_csvOutPut, False)
        Case SQL_NG
            Call asOutputLogTxt("afDownLoad","ajax.asp",xSql,"")
            Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
            Exit Function
        Case SQL_DATA_NONE
            Call asErrorHTML(P_CON_ERR_INIT_PROC)
            Exit Function
    End Select
    
    'ﾍｯﾀﾞの特別文字置換
'    For xIdx = 0 to UBound(xFieldArray_csvOutPut,2)
'        If( xFieldArray_csvOutPut(0,xIdx) = "納品日" )Then
'            xFieldArray_csvOutPut(0,xIdx) = apstrLabelNohinbi
'        End If
'    Next


    '****************************************


    'ﾌｨｰﾙﾄﾞ名取得(全出力分{出力フラグ付き}/実データのグルーピング・ソートで使用)
    '****************************************    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  MNT_受注照会DL項目.項目名 "
    xSql = xSql & "  , MNT_受注照会DL項目.項目型 "
    xSql = xSql & "  , CASE "
    xSql = xSql & "    WHEN CSV出力項目.項目ID IS NULL "
    xSql = xSql & "    THEN 0 "
    xSql = xSql & "    ELSE 1 "
    xSql = xSql & "    END AS CSV出力ﾌﾗｸﾞ "
    xSql = xSql & " FROM"
    xSql = xSql & "  MNT_受注照会DL項目 "
    xSql = xSql & "  LEFT JOIN ( " & xSubQueryCSVOutPutKoumoku & " ) CSV出力項目"
    xSql = xSql & "    ON MNT_受注照会DL項目.項目ID = CSV出力項目.項目ID"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "  CASE"
    xSql = xSql & "    WHEN EXISTS ( " & xSubQueryGyoshaSetteiSql & ")"
    xSql = xSql & "    THEN CSV出力項目.項目順 "
    xSql = xSql & "    ELSE MNT_受注照会DL項目.項目順 "
    xSql = xSql & "    END "

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xFieldArray, False)
        Case SQL_NG
            Call asOutputLogTxt("afDownLoad","ajax.asp",xSql,"")
            Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
            Exit Function
        Case SQL_DATA_NONE
            Call asErrorHTML(P_CON_ERR_INIT_PROC)
            Exit Function
    End Select
    '****************************************
    
    Set xParameterList = New ParameterList
    
    '食材情報の絞り込み
    '****************************************
    xSqlTemp = "SET NOCOUNT ON SELECT DISTINCT VM_企業店舗食材.* INTO #temp_tjf010_Work FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    xSqlTemp = xSqlTemp & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
    xSqlTemp = xSqlTemp & " ON S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票ｻﾌﾞHF.企業CD "
    xSqlTemp = xSqlTemp & " AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
    xSqlTemp = xSqlTemp & " LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    xSqlTemp = xSqlTemp & " ON S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD "
    xSqlTemp = xSqlTemp & " AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号 "
    xSqlTemp = xSqlTemp & "  LEFT JOIN ("
    xSqlTemp = xSqlTemp & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSqlTemp = xSqlTemp & "       ) AS VM_企業店舗食材" 
    xSqlTemp = xSqlTemp & "         ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD  "
    xSqlTemp = xSqlTemp & "         AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD  "
    xSqlTemp = xSqlTemp & "         AND S_入出荷予定伝票HF.仕入先CD = VM_企業店舗食材.仕入先CD  "
    xSqlTemp = xSqlTemp & "         AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD  "
    xSqlTemp = xSqlTemp & "         AND S_入出荷予定伝票HF.仕入日 >= VM_企業店舗食材.開始日 "
    xSqlTemp = xSqlTemp & "         AND S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.終了日 "

    '**** レスポンス対応で、条件の絞り込みのため JOIN追加(始) **********************
    'M_企業仕入先、M_店舗仕入先選択は、終了日を設定する対応で、削除はしない運用となっているため。実績があるとM_店舗仕入先選択を削除できないようになっている。
    xSqlTemp = xSqlTemp & " INNER JOIN"
    xSqlTemp = xSqlTemp & "      (SELECT 企業CD,仕入先CD FROM M_企業仕入先 WITH(NOLOCK) WHERE M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
    '企業CD
    If Request("SKigyoSelector") Then
        xSqlTemp = xSqlTemp & "       AND 企業CD IN (" & Request("SKigyoSelector") & ")"
    End If
    xSqlTemp = xSqlTemp & "       ) AS M_企業仕入先"
    xSqlTemp = xSqlTemp & "    ON S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD" 
    xSqlTemp = xSqlTemp & "   AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
    xSqlTemp = xSqlTemp & " INNER JOIN"
    xSqlTemp = xSqlTemp & "       (SELECT * FROM M_店舗仕入先選択 WITH(NOLOCK) WHERE 仕入先CD=" & Session("wk_ComCD")
    '企業CD
    If Request("SKigyoSelector") Then
        xSqlTemp = xSqlTemp & "       AND 企業CD IN (" & Request("SKigyoSelector") & ")"
    End If
    xSqlTemp = xSqlTemp & "       ) AS M_店舗仕入先選択"
    xSqlTemp = xSqlTemp & "    ON S_入出荷予定伝票HF.企業CD = M_店舗仕入先選択.企業CD" 
    xSqlTemp = xSqlTemp & "   AND S_入出荷予定伝票HF.店舗CD = M_店舗仕入先選択.店舗CD" 
    xSqlTemp = xSqlTemp & "   AND S_入出荷予定伝票HF.仕入先CD = M_店舗仕入先選択.仕入先CD" 
    '**** レスポンス対応で、条件の絞り込みのため JOIN追加(終) **********************

    '**** WHERE **********************
    xSqlTemp = xSqlTemp & " WHERE S_入出荷予定伝票HF.仕入先CD = " & CLng(Session("WK_ComCD"))
    If apintSelectEigyoshoCD <> 9999 Then
        xSqlTemp = xSqlTemp & "   AND S_入出荷予定伝票HF.仕入先営業所CD = " & apintSelectEigyoshoCD
    End If
    If CStr(Trim(Request("Date"))) = "" Then
        If Request("hidSKigyoSelector") <> "0" Then
            xSqlTemp = xSqlTemp & "       AND S_入出荷予定伝票HF.企業CD IN (" & Request("hidSKigyoSelector") & ")"
        End If
        '受注日or納品日(⇒仕入日)
        '出力単位
        Select Case Cint(Request("hidrdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
            xSqlTemp = xSqlTemp & "   AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        Case P_CON_HIDUKESITEI_NOUHINBI
            xSqlTemp = xSqlTemp & "   AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("hidchkDenpyo")) Then
                xSqlTemp = xSqlTemp & "   AND 発注日 <> ''"
            End If
        Case P_CON_HIDUKESITEI_PICKINGBI
            xSqlTemp = xSqlTemp & "   AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 仕入日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("hidchkDenpyo")) Then
                xSqlTemp = xSqlTemp & "   AND 発注日 <> ''"
            End If
        End Select
    Else
        '選択データ出力ボタン押下時
        '企業CDと日付で繰り返し
            xSqlTemp = xSqlTemp & "                     AND ("
            Dim xArrDate
            Dim xArrKigyouCD
            Dim xArrSelectedKey
            Dim xKigyouCD
            Dim xTenpoCD
            Dim xArrHaisoCD
            Dim xHaisoCD
            Dim xArrPickingBi
            Dim xPickingBi

            xArrDate = Split(Request.Form("Date"),",")
            xArrKigyouCD = Split(Request.Form("KigyouCD"),",")
            xArrSelectedKey = Split(Request.Form("SelectedKey"),",")
            xArrHaisoCD = Split(Request.Form("HaisoCD"),",")
            xArrPickingBi = Split(Request.Form("PickingBi"),",")

            For xIdx = 0 To Ubound(xArrDate)
                If Instr(xArrSelectedKey(xIdx),"_") = 0 Then
                    '出力区分：企業単位の場合
                    xKigyouCD = xArrKigyouCD(xIdx)
                    xHaisoCD = xArrHaisoCD(xIdx)
                    xPickingBi = xArrPickingBi(xIdx)
                Else
                    '出力区分：店舗単位の場合
                    xKigyouCD = Left(xArrKigyouCD(xIdx),InStrRev(xArrKigyouCD(xIdx),"_") - 1)
                    xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_") + 1)
                    xHaisoCD = xArrHaisoCD(xIdx)
                    xPickingBi = xArrPickingBi(xIdx)
                End If

                'ﾋﾟｯｷﾝｸﾞ日の設定がない場合
                If xPickingBi = "0000/00/00" Then
                    xPickingBi = ""
                End If

                If xIdx <> 0 Then
                    xSqlTemp = xSqlTemp & "                         OR"
                End If
                '出力単位
                Select Case Cint(Request("hidrdoHidukeSitei"))
                Case P_CON_HIDUKESITEI_JUTYUBI
                    xSqlTemp = xSqlTemp & "                         (発注日 = '" & xArrDate(xIdx) & "'"
                Case P_CON_HIDUKESITEI_NOUHINBI
                    xSqlTemp = xSqlTemp & "                         (仕入日 = '" & xArrDate(xIdx) & "'"
                Case P_CON_HIDUKESITEI_PICKINGBI
                    xSqlTemp = xSqlTemp & "                         (仕入日 = '" & xArrDate(xIdx) & "'"
                    xSqlTemp = xSqlTemp & "                         AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, '') = '" & xPickingBi & "'"
                End Select
                xSqlTemp = xSqlTemp & "                          AND S_入出荷予定伝票HF.企業CD = " & xKigyouCD
                If Instr(xArrSelectedKey(xIdx),"_") <> 0 Then
                     '出力区分：店舗単位の場合
                    xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_")+1)
                    xSqlTemp = xSqlTemp & "                          AND S_入出荷予定伝票HF.店舗CD = " & xTenpoCD
                End If
                xSqlTemp = xSqlTemp & "                          )"
            Next
            xSqlTemp = xSqlTemp & "                     )"

            '出力単位
            Select Case Cint(Request("hidrdoHidukeSitei"))
            Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                If Not CStr(Request("hidchkDenpyo")) Then
                    xSqlTemp = xSqlTemp & "   AND 発注日 <> ''"
                End If
            End Select
    End If
    xSqlTemp = xSqlTemp & ";"
    '**********************************


    'SQL文作成
    '**** SELECT **********************
    xIdx = 0
    xSql   = "SELECT "
    xGyoshabetuSelect = "SELECT "
    xGroup = "GROUP BY "
    Select Case CInt(Request("hidrdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            Do Until xIdx > xTempCnt - 1
                If xSql <> "SELECT " Then
                    xSql   = xSql & ","
                    xGroup = xGroup & ","
                End If

                Select Case CStr(xFieldArray(0,xIdx))
                    Case "発注ロット数", "数量", "原価金額"
                        xSuuryou = ""
                        xSuuryou = xSuuryou & " CASE WHEN 伝票区分 = 1 "
                        xSuuryou = xSuuryou & "      THEN -1 * " & xFieldArray(0,xIdx)
                        xSuuryou = xSuuryou & "      ELSE " & xFieldArray(0,xIdx)
                        xSuuryou = xSuuryou & " END "
                        xSql   = xSql & xSuuryou & " AS " & xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & xSuuryou & " AS " & xFieldArray(0,xIdx)
                        End If
                        xGroup = xGroup & xSuuryou
                    Case "発注区分対象"
                        xSql   = xSql & " ISNULL(" & xFieldArray(0,xIdx) & ",0) " & " AS " & xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & " ISNULL(" & xFieldArray(0,xIdx) & ",0) " & " AS " & xFieldArray(0,xIdx)
                        End If
                        xGroup = xGroup & " ISNULL(" & xFieldArray(0,xIdx) & ",0)"
                    Case Else
                        xSql   = xSql & xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & xFieldArray(0,xIdx)
                        End If
                        xGroup = xGroup & xFieldArray(0,xIdx)
                End Select
                xIdx = xIdx + 1
            Loop

        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            Do Until xIdx > xTempCnt - 1
                If xSql <> "SELECT " Then
                    xSql   = xSql & ","
                End If
                Select Case CStr(xFieldArray(0,xIdx))
                    Case "伝票番号", "部門コード", "伝票区分", "科目コード", "行番号", "発注区分対象"
                        xSql = xSql & " 0 AS " &  xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & " 0 AS " &  xFieldArray(0,xIdx)
                        End If
                    Case "発注ロット数", "数量", "原価金額"
                        xSuuryou = ""
                        xSuuryou = xSuuryou & " CASE WHEN 伝票区分 = 1 "
                        xSuuryou = xSuuryou & "      THEN -1 * " & xFieldArray(0,xIdx)
                        xSuuryou = xSuuryou & "      ELSE " & xFieldArray(0,xIdx)
                        xSuuryou = xSuuryou & " END "
                        xSql = xSql & "SUM(" & xSuuryou & ") AS " & xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & "SUM(" & xSuuryou & ") AS " & xFieldArray(0,xIdx)
                        End If
                    Case "発注日"
                        Select Case Cint(Request("hidrdoHidukeSitei"))
                        Case P_CON_HIDUKESITEI_JUTYUBI
                            If xGroup <> "GROUP BY " Then
                                xGroup = xGroup & ","
                            End If
                            xSql   = xSql & xFieldArray(0,xIdx)
                            if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                                If( xGyoshabetuSelect <> "SELECT " )Then
                                    xGyoshabetuSelect   = xGyoshabetuSelect & ","
                                End If
                                xGyoshabetuSelect   = xGyoshabetuSelect & xFieldArray(0,xIdx)
                            End If
                            xGroup = xGroup & xFieldArray(0,xIdx)
                        Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                            xSql = xSql & " '' AS 発注日 "
                            if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                                If( xGyoshabetuSelect <> "SELECT " )Then
                                    xGyoshabetuSelect   = xGyoshabetuSelect & ","
                                End If
                                xGyoshabetuSelect   = xGyoshabetuSelect & " '' AS 発注日 "
                            End If
                        End Select
                    Case "納品日"
                        Select Case Cint(Request("hidrdoHidukeSitei"))
                        Case P_CON_HIDUKESITEI_JUTYUBI
                            xSql = xSql & " '' AS 納品日 "
                            if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                                If( xGyoshabetuSelect <> "SELECT " )Then
                                    xGyoshabetuSelect   = xGyoshabetuSelect & ","
                                End If
                                xGyoshabetuSelect   = xGyoshabetuSelect & " '' AS 納品日 "
                            End If
                        Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                            If xGroup <> "GROUP BY " Then
                                xGroup = xGroup & ","
                            End If
                            xSql   = xSql & xFieldArray(0,xIdx)
                            if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                                If( xGyoshabetuSelect <> "SELECT " )Then
                                    xGyoshabetuSelect   = xGyoshabetuSelect & ","
                                End If
                                xGyoshabetuSelect   = xGyoshabetuSelect & xFieldArray(0,xIdx)
                            End If
                            xGroup = xGroup & xFieldArray(0,xIdx)
                        End Select
                    Case Else
                        If xGroup <> "GROUP BY " Then
                            xGroup = xGroup & ","
                        End If
                        xSql   = xSql & xFieldArray(0,xIdx)
                        if( CStr(xFieldArray(2,xIdx)) = "1" )Then
                            If( xGyoshabetuSelect <> "SELECT " )Then
                                xGyoshabetuSelect   = xGyoshabetuSelect & ","
                            End If
                            xGyoshabetuSelect   = xGyoshabetuSelect & xFieldArray(0,xIdx)
                        End If
                        xGroup = xGroup & xFieldArray(0,xIdx)
                End Select

                xIdx = xIdx + 1
            Loop
    End Select
    '**** FROM **********************
    xSql = xSql & " FROM ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "     S_入出荷予定伝票HF.企業伝票番号 AS 伝票番号 "
    xSql = xSql & "     , S_入出荷予定伝票HF.企業CD AS 発注企業コード "
    xSql = xSql & "     , M_企業.企業名称 AS 発注企業名 "
    xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD AS 店舗コード "
    xSql = xSql & "     , M_店舗.店舗名称 AS 店舗名称 "
    xSql = xSql & "     , S_入出荷予定伝票HF.部門CD AS 部門コード "
    xSql = xSql & "     , S_入出荷予定伝票HF.伝票区分 AS 伝票区分 "
    xSql = xSql & "     , S_入出荷予定伝票HF.発注日 AS 発注日 "
    xSql = xSql & "     , S_入出荷予定伝票HF.仕入日 AS 納品日 "
    xSql = xSql & "     , S_入出荷予定伝票HF.仕入先CD AS 受注企業コード "
    xSql = xSql & "     , M_仕入先.仕入先略称 AS 受注企業名 "
    xSql = xSql & "     , M_仕入先.営業所無しユーザ全営業所操作フラグ "
    xSql = xSql & "     , M_企業仕入先.ﾄｰﾎｰ発注グループ利用フラグ "
    xSql = xSql & "     , S_入出荷予定伝票HF.仕入先営業所CD AS 受注企業営業所コード "
    xSql = xSql & "     , VM_企業店舗食材.発注区分 AS 発注区分 "
    xSql = xSql & "     , S_入出荷予定伝票HF.科目CD AS 科目コード "
    xSql = xSql & "     , S_入出荷予定伝票MF.行番号 "
    xSql = xSql & "     , S_入出荷予定伝票MF.企業食材CD AS 企業商品コード "
    xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD AS 仕入先商品コード "
    xSql = xSql & "     , 業者食材名称 AS 商品名 "
    xSql = xSql & "     , 規格 "
    xSql = xSql & "     , IsNull(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数,発注入数) AS 発注単位数 "
    xSql = xSql & "     , S_入出荷予定伝票MF.発注数量 AS 発注ロット数 "
    xSql = xSql & "     , IsNull(RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)), W_発注単位.単位名称) AS 発注単位 "
    xSql = xSql & "     , S_入出荷予定伝票MF.出荷数量 AS 数量 "
    xSql = xSql & "     , S_入出荷予定伝票MF.仕入単価 AS 原単価 "
    xSql = xSql & "     , S_入出荷予定伝票MF.仕入金額 AS 原価金額  "
    xSql = xSql & "     , VM_企業店舗食材.自社管理項目 AS 自社管理項目  "
    xSql = xSql & "     , IsNull(自社管理_部門単位.自社管理CD, IsNull(自社管理_店舗単位.自社管理CD, 自社管理_企業単位.自社管理CD)) AS 仕入先自社管理コード  "
    xSql = xSql & "     , M_納品先.納品先CD AS 納品先CD  "
    xSql = xSql & "     , M_納品先.納品先名称 AS 納品先名称  "
    xSql = xSql & "     , M_納品先.納品先住所 AS 納品先住所  "
    xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD IS NULL "
    xSql = xSql & "         THEN -999 "
    xSql = xSql & "         ELSE S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "         END AS 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0 "
    xSql = xSql & "         THEN '基本配送'  "
    xSql = xSql & "         ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') "
    xSql = xSql & "         END AS 配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 AS ﾋﾟｯｷﾝｸﾞ日 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞHF.追加配送区分 AS 発注区分対象 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 AS 発注書兼納品書番号 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.実施日 AS 実施日 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.食種名 AS 食種名 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.提供時間CD AS 提供時間CD "
    xSql = xSql & "     , MNT_提供時間.提供時間名称 AS 提供時間名称 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.料理名 AS 料理名 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.発注者 AS 発注者 "
    xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.責任者 AS 責任者 "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.伝票種別 AS 伝票種別  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.直送先名称 AS 直送先名称  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.直送先郵便番号 AS 直送先郵便番号  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.直送先住所 AS 直送先住所  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.直送先電話番号 AS 直送先電話番号  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.直送備考 AS 直送備考  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.発注NO AS 発注NO  "
    xSql = xSql & "     , S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考 AS 伝票備考  "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_企業 WITH(NOLOCK) "
    xSql = xSql & "     LEFT JOIN S_入出荷予定伝票HF WITH(NOLOCK)  "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = M_企業.企業CD  "
    xSql = xSql & "     LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
    xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
    xSql = xSql & "     LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
    xSql = xSql & "     LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK)   "
    xSql = xSql & "         ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD  "
    xSql = xSql & "         AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号  "
    xSql = xSql & "     LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK)  "
    xSql = xSql & "         ON S_入出荷予定伝票ｻﾌﾞMF.企業CD = S_入出荷予定伝票MF.企業CD "
    xSql = xSql & "         AND S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号  "
    xSql = xSql & "         AND S_入出荷予定伝票ｻﾌﾞMF.行番号 = S_入出荷予定伝票MF.行番号 "
    xSql = xSql & "     LEFT JOIN M_仕入先  WITH(NOLOCK) "
    xSql = xSql & "         ON S_入出荷予定伝票HF.仕入先CD = M_仕入先.仕入先CD  "
    xSql = xSql & "     LEFT JOIN M_企業仕入先  WITH(NOLOCK) "
    xSql = xSql & "         ON M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD  "
    xSql = xSql & "         AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD  "
    xSql = xSql & "     LEFT JOIN M_店舗  WITH(NOLOCK) "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD  "
    xSql = xSql & "         AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "     LEFT JOIN M_納品先部門関連付け  WITH(NOLOCK) "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = M_納品先部門関連付け.企業CD  "
    xSql = xSql & "         AND S_入出荷予定伝票HF.店舗CD = M_納品先部門関連付け.店舗CD  "
    xSql = xSql & "         AND S_入出荷予定伝票HF.部門CD = M_納品先部門関連付け.部門CD  "
    xSql = xSql & "     LEFT JOIN M_納品先  WITH(NOLOCK) "
    xSql = xSql & "         ON M_納品先部門関連付け.企業CD = M_納品先.企業CD  "
    xSql = xSql & "         AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD  "
    xSql = xSql & "     LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
    xSql = xSql & "         AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
    xSql = xSql & "         AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "     LEFT JOIN MNT_提供時間 WITH(NOLOCK) "
    xSql = xSql & "         ON MNT_提供時間.企業CD = S_入出荷予定伝票MF.企業CD "
    xSql = xSql & "         AND MNT_提供時間.提供時間CD = S_入出荷予定伝票ｻﾌﾞMF.提供時間CD "
    xSql = xSql & "     LEFT JOIN #temp_tjf010_Work AS VM_企業店舗食材" 
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD  "
    xSql = xSql & "         AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD  "
    xSql = xSql & "         AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD  "
    xSql = xSql & "         AND S_入出荷予定伝票HF.仕入日 >= VM_企業店舗食材.開始日 "
    xSql = xSql & "         AND S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.終了日 "
    xSql = xSql & "     LEFT JOIN M_単位 W_発注単位  WITH(NOLOCK) "
    xSql = xSql & "         ON VM_企業店舗食材.発注単位 = W_発注単位.単位CD  "
    xSql = xSql & "     LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報MF"
    xSql = xSql & "         ON S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報MF.企業伝票番号"
    xSql = xSql & "        AND S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報MF.企業CD"
    xSql = xSql & "        AND S_入出荷予定伝票MF.行番号 = S_ﾄｰﾎｰ発注伝票付加情報MF.行番号"
    xSql = xSql & "        AND RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)) <> '' "
    xSql = xSql & "     LEFT JOIN M_仕入先自社管理コード 自社管理_企業単位 "
    xSql = xSql & "        ON S_入出荷予定伝票HF.企業CD = 自社管理_企業単位.企業CD "
    xSql = xSql & "        AND 自社管理_企業単位.店舗CD = 0 "
    xSql = xSql & "        AND 自社管理_企業単位.部門CD = 0 "
    xSql = xSql & "     LEFT JOIN M_仕入先自社管理コード 自社管理_店舗単位 "
    xSql = xSql & "        ON S_入出荷予定伝票HF.企業CD = 自社管理_店舗単位.企業CD "
    xSql = xSql & "        AND S_入出荷予定伝票HF.店舗CD = 自社管理_店舗単位.店舗CD "
    xSql = xSql & "        AND 自社管理_店舗単位.部門CD = 0 "
    xSql = xSql & "     LEFT JOIN M_仕入先自社管理コード 自社管理_部門単位 "
    xSql = xSql & "        ON S_入出荷予定伝票HF.企業CD = 自社管理_部門単位.企業CD "
    xSql = xSql & "        AND S_入出荷予定伝票HF.店舗CD = 自社管理_部門単位.店舗CD "
    xSql = xSql & "        AND S_入出荷予定伝票HF.部門CD = 自社管理_部門単位.部門CD "
    xSql = xSql & " ) AS VJ_受注データDL2 "
    
    '**** JOIN **********************
    If (Request("EigyoshoSelector") = "") And (apintSelectEigyoshoCD <> 9999) Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,0 as chk_Cd FROM M_仕入先営業所設定 WITH(NOLOCK) WHERE 仕入先CD =" & Session("wk_ComCD")
        xSql = xSql & "            UNION"
        xSql = xSql & "        SELECT S_入出荷予定伝票HF.企業CD,S_入出荷予定伝票HF.店舗CD,S_入出荷予定伝票HF.仕入先CD,仕入先営業所CD AS 営業所CD,1 AS chk_Cd "
        xSql = xSql & "          FROM S_入出荷予定伝票HF WITH(NOLOCK) ,M_仕入先営業所設定 WITH(NOLOCK)"
        xSql = xSql & "         WHERE S_入出荷予定伝票HF.仕入先CD =" & Session("wk_ComCD")
        Select Case Cint(Request("hidrdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
            Select Case Cint(Request("Phase"))
            Case P_CON_PHASE_PREVIEW
                xSql = xSql & "       AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            End Select
        Case P_CON_HIDUKESITEI_NOUHINBI
            Select Case Cint(Request("Phase"))
            Case P_CON_PHASE_PREVIEW
                xSql = xSql & "       AND 仕入日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            End Select
            If Not CStr(Request("hidchkDenpyo")) Then
                xSql = xSql & "   AND 発注日 <> ''"
            End If
        End Select
        xSql = xSql & "           AND 仕入先営業所CD =" & apintSelectEigyoshoCD
        xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD = M_仕入先営業所設定.企業CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.店舗CD = M_仕入先営業所設定.店舗CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所設定.仕入先CD"
        xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD <> M_仕入先営業所設定.営業所CD"
        xSql = xSql & "       ) TMP_営業所"
        xSql = xSql & "    ON VJ_受注データDL2.発注企業コード = TMP_営業所.企業CD"
        xSql = xSql & "   AND VJ_受注データDL2.店舗コード = TMP_営業所.店舗CD"
        xSql = xSql & "   AND VJ_受注データDL2.受注企業コード = TMP_営業所.仕入先CD"
    End If
    '**** WHERE **********************
    xSql = xSql & " WHERE 受注企業コード = " & CLng(Session("WK_ComCD"))
    
    '営業所セレクトによる絞り込み
    Select Case apintSelectEigyoshoCD
        Case 9999
            '営業所セレクトで"全ての営業所"を選択の場合
            '　ログオン営業所のほか、トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
            xSql = xSql & " AND (   [ﾄｰﾎｰ発注グループ利用フラグ] = 1"
            xSql = xSql & "      OR 受注企業営業所コード = " & apintLogonEigyoshoCd
            If CInt(apintLogonEigyoshoCd) = 0 Then
                '営業所なしユーザの場合
                '　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
                xSql = xSql & "      OR [営業所無しユーザ全営業所操作フラグ] = 1"
            End If
            xSql = xSql & ")"
        Case 0
            '営業所セレクトで"営業所無し"を選択の場合
            xSql = xSql & " AND 受注企業営業所コード = " & apintSelectEigyoshoCD
            If Request("EigyoshoSelector") = "" Then
                xSql = xSql & " AND (TMP_営業所.営業所CD IS NULL OR TMP_営業所.CHK_CD = 1)"
            End If
            If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
                'ログオン営業所と営業所セレクト選択が異なる場合
                '　発注グループ利用企業仕入先のみを表示可とする
                xSql = xSql & " AND [ﾄｰﾎｰ発注グループ利用フラグ] = 1"
            End If
        Case Else
            '営業所セレクトで営業所選択が有る場合
            xSql = xSql & " AND 受注企業営業所コード = " & apintSelectEigyoshoCD
            If Request("EigyoshoSelector") = "" Then
                xSql = xSql & " AND (TMP_営業所.営業所CD = " & apintSelectEigyoshoCD & " OR TMP_営業所.CHK_CD = 1)"
            End If
            If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
                'ログオン営業所と営業所セレクト選択が異なる場合
                '　発注グループ利用企業仕入先のみを表示可とする
                xSql = xSql & " AND ([ﾄｰﾎｰ発注グループ利用フラグ] = 1"
                If CInt(apintLogonEigyoshoCd) = 0 Then
                    '営業所無しユーザの場合
                    '　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
                    xSql = xSql & " OR [営業所無しユーザ全営業所操作フラグ] = 1"
                End If
                xSql = xSql & ")"
            End If
    End Select

    '科目
    If Request("hidSKamokuSelector") <> "0" Then
        xSql = xSql & "       AND 科目コード IN (" & Request("hidSKamokuSelector") & ")"
    End If
    If CStr(Request("hidSHaisoPatternSelector")) <> "-999" Then
        xSql = xSql & " AND VJ_受注データDL2.配送ﾊﾟﾀｰﾝCD IN (" & Request("hidSHaisoPatternSelector") & ")"
    End If
    If CStr(Trim(Request("Date"))) = "" Then
        If Request("hidSKigyoSelector") <> "0" Then
            xSql = xSql & "       AND 発注企業コード IN (" & Request("hidSKigyoSelector") & ")"
        End If
        '受注日or納品日
        '出力単位
        Select Case Cint(Request("hidrdoHidukeSitei"))
        Case P_CON_HIDUKESITEI_JUTYUBI
            xSql = xSql & "   AND 発注日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        Case P_CON_HIDUKESITEI_NOUHINBI
            xSql = xSql & "   AND 納品日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("hidchkDenpyo")) Then
                xSql = xSql & "   AND 発注日 <> ''"
            End If
        Case P_CON_HIDUKESITEI_PICKINGBI
            xSql = xSql & "   AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, 納品日) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
            If Not CStr(Request("hidchkDenpyo")) Then
                xSql = xSql & "   AND 発注日 <> ''"
            End If
        End Select
    Else
        '選択データ出力ボタン押下時
        '企業CDと日付で繰り返し
            xSql = xSql & "                     AND ("

            xArrDate = Split(Request.Form("Date"),",")
            xArrKigyouCD = Split(Request.Form("KigyouCD"),",")
            xArrSelectedKey = Split(Request.Form("SelectedKey"),",")
            xArrHaisoCD = Split(Request.Form("HaisoCD"),",")
            xArrPickingBi = Split(Request.Form("PickingBi"),",")

            For xIdx = 0 To Ubound(xArrDate)
                If Instr(xArrSelectedKey(xIdx),"_") = 0 Then
                    '出力区分：企業単位の場合
                    xKigyouCD = xArrKigyouCD(xIdx)
                    xHaisoCD = xArrHaisoCD(xIdx)
                    xPickingBi = xArrPickingBi(xIdx)
                Else
                    '出力区分：店舗単位の場合
                    xKigyouCD = Left(xArrKigyouCD(xIdx),InStrRev(xArrKigyouCD(xIdx),"_") - 1)
                    xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_") + 1)
                    xHaisoCD = xArrHaisoCD(xIdx)
                    xPickingBi = xArrPickingBi(xIdx)
                End If

                'ﾋﾟｯｷﾝｸﾞ日の設定がない場合
                If xPickingBi = "0000/00/00" Then
                    xPickingBi = ""
                End If

                If xIdx <> 0 Then
                    xSql = xSql & "                         OR"
                End If
                '出力単位
                Select Case Cint(Request("hidrdoHidukeSitei"))
                Case P_CON_HIDUKESITEI_JUTYUBI
                    xSql = xSql & "                         (発注日 = '" & xArrDate(xIdx) & "'"
                Case P_CON_HIDUKESITEI_NOUHINBI
                    xSql = xSql & "                         (納品日 = '" & xArrDate(xIdx) & "'"
                Case P_CON_HIDUKESITEI_PICKINGBI
                    xSql = xSql & "                         (納品日 = '" & xArrDate(xIdx) & "'"
                    xSql = xSql & "                         AND ISNULL(ﾋﾟｯｷﾝｸﾞ日, '') = '" & xPickingBi & "'"
                End Select
                xSql = xSql & "                          AND 発注企業コード = " & xKigyouCD
                If Instr(xArrSelectedKey(xIdx),"_") <> 0 Then
                     '出力区分：店舗単位の場合
                    xTenpoCD = Mid(xArrSelectedKey(xIdx),InStrRev(xArrSelectedKey(xIdx),"_")+1)
                    xSql = xSql & "                          AND 店舗コード = " & xTenpoCD
                End If
                If Not CStr(Request("hidHaisoSyuyakuChkFlg")) Then
                    '配送パターン集約OFFの場合
                    xSql = xSql & "                          AND ISNULL(VJ_受注データDL2.配送ﾊﾟﾀｰﾝCD, -999) = " & xHaisoCD
                End If
                xSql = xSql & "                          )"
            Next
            xSql = xSql & "                     )"

            '出力単位
            Select Case Cint(Request("hidrdoHidukeSitei"))
            Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                If Not CStr(Request("hidchkDenpyo")) Then
                    xSql = xSql & "   AND 発注日 <> ''"
                End If
            End Select
    End If

    '発注区分対象 絞り込み
    xSql = xSql & asStrJyokenHacchuKbnTaisho(P_CON_TABLE_JUCHU_DL_VIEW)
    
    '伝票種別 絞り込み
    If CStr(Request("hidExistTohoTradeKigyoFlg")) Then
        Select Case Cint(Request("hidDenpyoShubetu"))
            Case P_CON_DENPYO_SHUBETU_NORMAL
                xSql = xSql & "   AND ISNULL(VJ_受注データDL2.伝票種別,0) = 0 "
            Case P_CON_DENPYO_SHUBETU_CHOKUSOU
                xSql = xSql & "   AND VJ_受注データDL2.伝票種別 IN (1,2) "
        End Select
    End If

    ' 参照可能店舗が存在しない企業を省く
    xSql = xSql & "     AND NOT EXISTS ("
    xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
    xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = VJ_受注データDL2.発注企業コード"
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, VJ_受注データDL2.店舗コード)"
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = " & Session("wk_ComCD")
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = '" & Session("LogonID") & "'"
    xSql = xSql & " )"

    xSql = xSqlTemp & " SET NOCOUNT OFF " & xGyoshabetuSelect & " FROM ( " & xSql & xGroup & " ) 明細データ " 


    
    '**** GROUP BY **********************
    xSql = xSql & " " & xGroup
    '**** ORDER BY **********************
    Select Case CInt(Request("hidrdoJuchuShuturyokuTanni"))
        Case P_CON_SHUTURYOKUTANNI_DENPYO
            xSql = xSql & " ORDER BY 発注企業コード,伝票番号,行番号"

        Case P_CON_SHUTURYOKUTANNI_SHOKUZAI
            xSql = xSql & "  ORDER BY "
            Select Case Cint(Request("hidrdoHidukeSitei"))
            Case P_CON_HIDUKESITEI_JUTYUBI
                xSql = xSql & "        発注日 "
            Case P_CON_HIDUKESITEI_NOUHINBI, P_CON_HIDUKESITEI_PICKINGBI
                xSql = xSql & "        納品日 "
            End Select
            xSql = xSql & "      , 仕入先商品コード "
            xSql = xSql & "      , 商品名 "
            xSql = xSql & "      , 規格 "
            xSql = xSql & "      , 発注単位数 "
            xSql = xSql & "      , 発注単位 "
            xSql = xSql & "      , 発注企業コード "
            xSql = xSql & "      , 店舗コード "
    End Select
    xSql = xSql & " OPTION(RECOMPILE)  "
    'アクションログ作成
    Select Case Cint(Request("Phase"))
    Case P_CON_PHASE_DOWNLOAD1,P_CON_PHASE_SELECTCSV1
        Call asPutActionLog("ダウンロード：データ確認",xSql)
    Case P_CON_PHASE_DOWNLOAD2,P_CON_PHASE_SELECTCSV2
        Call asPutActionLog("ダウンロード：CSV出力",xSql)
    End Select

    '検索データの取得
    Select Case cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xDataArray,"afDownLoad",P_CON_PROGRAM_ID, False)
    Case SQL_NG
        Call asOutputLogTxt("afDownLoad","ajax.asp",xSql,"")
        Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
        Exit Function
    Case SQL_DATA_NONE
        Call asErrorHTML(P_CON_ERR_NODATA)
        Exit Function
    End Select

    Set xParameterList = Nothing

    Select Case Cint(Request("Phase"))
    Case P_CON_PHASE_DOWNLOAD2,P_CON_PHASE_SELECTCSV2
        'ダウンロード
        Call csDownLoad(xFieldArray_csvOutPut, xDataArray, "S_Jyucyu", False, False)
    End Select
    
    '正常終了
    afDownLoad = True

End Function
%>

<%
Function afGetKamokuName(vKigyoCd, vKamokuCd)
'************************************************************************
'*  関数名　　　: afGetKamokuName
'*  機能概要　　: 科目タイトルを返す
'*  引数　　　　: vKigyoCd  : 企業CD
'*  　　　　　　: vKamokuCd : 科目CD
'*  戻り値　　　: 科目名称
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.6.15 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xReturn

	xSql = ""
	xSql = xSql & " SELECT 科目名称"
	xSql = xSql & "   FROM M_科目 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "    AND 科目CD = " & vKamokuCd
	Select Case cfGetSearchData(xSql, xReturn, False)
	Case SQL_NG
		Call asOutputLogTxt("afGetKamokuName","ajax.asp",xSql,"")
		xReturn = ""
	Case SQL_DATA_NONE
		xReturn = ""
	End Select

	afGetKamokuName = xReturn

End Function

%>

<%
Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  　　　　　　: Rev.13.2.4   納品先追加対応(広島駅弁当) by 渡邉
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult()
	
	afGetHKihonDate = False
	
	'M_発注基本
	xSql = ""
	xSql = xSql & " SELECT	ISNULL(MAX(食材特殊フォーマット使用フラグ),0) as 食材特殊フォーマット使用フラグ,"
	xSql = xSql & "			ISNULL(MAX(納品先使用フラグ),0) as 納品先使用フラグ"
	xSql = xSql & " FROM	M_発注基本 with(NOLOCK)"
	xSql = xSql & " WHERE	企業CD IN ("
	xSql = xSql & " SELECT	企業CD"							
	xSql = xSql & " FROM	M_企業仕入先"									
	xSql = xSql & " WHERE	仕入先CD = " & SESSION("WK_ComCD") 
	If Request("hidSKigyoSelector") Then
		xSql = xSql & " AND 企業CD IN (" & Request("hidSKigyoSelector") & ")"
	End If
	xSql = xSql & " )"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xResult, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintTokusyuFlg = 0
			apintNouhinFlg  = 0
		Case SQL_SUCCESS
			apintTokusyuFlg = Cint(xResult(0,0))
			apintNouhinFlg  = Cint(xResult(1,0))
	End Select	
	
	
	'正常終了
	afGetHKihonDate = True
	
End Function
%>

<%
Function afGetHaisoPatternName(vKigyoCd, vFlg)
'************************************************************************
'*  関数名　　　: afGetHaisoPatternName
'*  機能概要　　: 配送パターン名を返す
'*  引数　　　　: vKigyoCd  : 企業CD
'*              : vFlg      : 出力内容判定ﾌﾗｸﾞ 0:CD+名称,1:CD,2:名称
'*  戻り値　　　: 配送パターン名
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.12.5 新規作成 by 内田
'************************************************************************
    Dim xSql
	Dim xCnt
	Dim xResult()

    If CStr(Request("SHaisoPatternSelector")) = "-999" Then
    	afGetHaisoPatternName = "選択無し"
        Exit Function
    End If

	xSql = ""
    If afIsExistSelect(CStr(Request("SHaisoPatternSelector"))) <> 1 Then
        '基本配送が含まれている場合
	    xSql = xSql & " SELECT 0 AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & "       ,'基本配送' AS 配送ﾊﾟﾀｰﾝ名称"
	    xSql = xSql & "   FROM M_仕入先配送ﾊﾟﾀｰﾝ "
	    xSql = xSql & " UNION "
    End If
	xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "       ,配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "   FROM M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "    AND 仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & "    AND 配送ﾊﾟﾀｰﾝCD IN (" & CStr(Request("SHaisoPatternSelector")) & ")"
	xSql = xSql & "  ORDER BY 配送ﾊﾟﾀｰﾝCD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xResult, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHaisoPatternName(ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afGetHaisoPatternName = ""
		Case SQL_SUCCESS
            If xCnt = 1 Then
                '1件の場合、配送パターンCD + 配送パターン名
                If vFlg = 0 Then
                    afGetHaisoPatternName = xResult(0, 0) & "　" & xResult(1, 0)
                ElseIf vFlg = 1 Then
                    afGetHaisoPatternName = xResult(0, 0)
                Else
                    afGetHaisoPatternName = xResult(1, 0)
                End If
            Else
                '複数件の場合、配送パターンCD + 配送パターン名 + 他xx件
                If vFlg = 0 Then
                    afGetHaisoPatternName = xResult(0, 0) & "　" & xResult(1, 0) & "  他" & xCnt - 1 & "件"
                ElseIf vFlg = 1 Then
                    afGetHaisoPatternName = xResult(0, 0)
                Else
                    afGetHaisoPatternName = xResult(1, 0) & "  他" & xCnt - 1 & "件"
                End If
                
            End If
	End Select	

End Function

Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 基本配送有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"基本配送"の選択時、1:"基本配送"以外の選択時
'*  備考        :
'*  更新履歴    : Rev 13.12.5 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function



Function asStrJyokenHacchuKbnTaisho(TableNameFlg)
'************************************************************************
'*	関数名		: asStrJyokenHacchuKbnTaisho(TableNameFlg)
'*	機能概要	: 発注区分対象の絞り込み条件を返す
'*	引数		: TableNameFlg : 2:H_発注コメントF , 3:VJ_受注データDL2 ,  1:S_入出荷予定伝票ｻﾌﾞHF
'*	備考		: 
'*  更新履歴    : Rev 14.12.2  新規作成 by 藤本
'************************************************************************
	Dim xSql
	xSql = ""
	If( apintHacchuKbnFlg = 1 )Then
		Select Case TableNameFlg
		Case P_CON_TABLE_HACCHU_COMMENT
			Select Case CDbl(Request("hidHacchuKbn"))
			Case P_CON_HATTYU_KBN_ADD
				xSql = xSql & " AND ISNULL(H_発注ｺﾒﾝﾄF.追加配送区分,0) = 1"
			Case P_CON_HATTYU_KBN_NORMAL
				xSql = xSql & " AND ISNULL(H_発注ｺﾒﾝﾄF.追加配送区分,0) <> 1"
			Case Else
			End Select
		Case P_CON_TABLE_JUCHU_DL_VIEW
			Select Case CDbl(Request("hidHacchuKbn"))
			Case P_CON_HATTYU_KBN_ADD
				xSql = xSql & " AND ISNULL(VJ_受注データDL2.発注区分対象,0) = 1"
			Case P_CON_HATTYU_KBN_NORMAL
				xSql = xSql & " AND ISNULL(VJ_受注データDL2.発注区分対象,0) <> 1"
			Case Else
			End Select
		Case Else
			Select Case CDbl(Request("hidHacchuKbn"))
			Case P_CON_HATTYU_KBN_ADD
				xSql = xSql & " AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) = 1"
			Case P_CON_HATTYU_KBN_NORMAL
				xSql = xSql & " AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) <> 1"
			Case Else
			End Select
		End Select
	End If
		
	asStrJyokenHacchuKbnTaisho = xSql
End Function

Function afCreateSqlFromWhere_ReferenceableTenpo()
'************************************************************************
'*	関数名		: afCreateSqlFromWhere_ReferenceableTenpo(TableNameFlg)
'*	機能概要	: 参照可能店舗設定を考慮したWHERE句作成処理
'*  引数        : 
'*	備考		: 
'*  更新履歴    : Rev 24.1.18  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） 新規作成 by 白水
'************************************************************************
	Dim xSql
	xSql = ""
	' 参照可能店舗が存在しない企業を省く
	xSql = xSql & "     AND NOT EXISTS ("
	xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
	xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = M_企業仕入先.企業CD"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, M_店舗仕入先選択.店舗CD)"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = " & Session("wk_ComCD")
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = '" & Session("LogonID") & "'"
	xSql = xSql & " )"

	afCreateSqlFromWhere_ReferenceableTenpo = xSql
End Function

Function selectExistZisyaKanriCodeShiyouFlg()
'************************************************************************
'*  関数名      : Function selectExistZisyaKanriCodeShiyouFlg
'*  機能概要    : M_取引設定.自社管理コード使用フラグ = 1 の企業の数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.3.21  V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 鶴丸
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xSystemDate
    xSystemDate = LEFT(cfSetDatetime(),10)
    
    selectExistZisyaKanriCodeShiyouFlg = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = "SELECT COUNT(*) FROM [M_取引設定] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_取引設定].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)			'仕入先CD:Numeric(8, 0)
    xSql = xSql & " AND [M_取引設定].[自社管理コード使用フラグ] = 1"
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apZisyaKanriCodeFlg_Setting, "selectExistZisyaKanriCodeShiyouFlg(ajax.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_NG
	     Call asOutputLogTxt(err.number, "selectExistZisyaKanriCodeShiyouFlg(ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		 Exit Function
    Case Else
		'SQL_SUCCESS
        apZisyaKanriCodeFlg_Setting = CLng(apZisyaKanriCodeFlg_Setting) 
	End Select
	Set xParameterList = Nothing
    
    selectExistZisyaKanriCodeShiyouFlg = True
    
End Function  

%>
