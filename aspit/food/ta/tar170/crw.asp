<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　　　  : 2011/06/21 Rev 11.6.17 新規作成 by 池松
'*  　　　　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 15.6.4 <colgroup>廃止 by 田中
'*                  : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
%>

<%
Response.Buffer = TRUE

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->		
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar170/common_vbscript.asp"-->
<%
'ｾｯｼｮﾝ・ｼｽﾃﾑ項目
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apintFcKbn              'FC区分
Dim apstrPGID               'ﾌﾟﾛｸﾞﾗﾑID
Dim apstrKigyoKbn			'企業区分
Dim apintTenpoKbn           '店舗区分

Dim apstrTenpoData			'店舗選択
Dim apstrFcOwnerData		'直営/FC選択
Dim apstrSelFcMeisai		'選択直営/FC企業(←apstrSelMeisaiより["":選択無し/0:直営/999999998:設定なし]に変換したもの)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrDateF				'明細対象期間FROM
Dim apstrDateT				'明細対象期間TO
Dim apstrDateF_F			'明細対象期間FROM(日付)
Dim apstrDateT_T			'明細対象期間TO(日付)
Dim apGokeiFlg				'総合計表示ﾌﾗｸﾞ(0:ﾁｪｯｸOK/1:日付違い/2:ﾗﾝｸ違い)
Dim apRankA					'Aランク
Dim apRankB					'Bランク
Dim apGyotai				'業態CD
Dim apFcKigyoKeyCd			'登録処理時のｷｰCD(FCｵｰﾅｰ企業CD)
Dim apstrKigyoCd			'企業CD
Dim apstrTenpoCd			'店舗CD
Dim apintDispMode           '明細表示ﾓｰﾄﾞ(1:画面上, 2:PDF)
Dim apintHeaderDisp         '検索ﾃﾞｰﾀなしｴﾗｰ時の検索情報部表示判定ﾌﾗｸﾞ
Dim apblTotalFlg            '総合計表示フラグ
Dim apblDataExistFlg        '明細表示時、取得ﾃﾞｰﾀ存在判定ﾌﾗｸﾞ(ﾗﾝｸを条件に含む)
Dim aplngWkRecCount			'ワーク登録件数


'明細用ﾃﾞｰﾀ配列・変数
Dim apstrHeader				'対象期間ヘッダ
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ
Dim apstrMeisaiData()       '明細表示用データ
Dim apstrLinkURL            'ﾘﾝｸ遷移先
Dim apstrDispKigyoNm        '表示企業名(ｼﾞｰ･ｻﾞｰのみ)
Dim apstrMeisaiHeader       '明細部対象企業表示用

'検索条件
Dim apintJyoken				'検索条件(年月日)
Dim apintKikan				'対象期間範囲【1:単日/2:範囲】
Dim apintSort				'ｿｰﾄ順
Dim apSelRank				'選択ﾗﾝｸ
Dim apstrSelectTenpoCd      '明細表示対象店舗CD
Dim apintYearF				'対象年FROM
Dim apintMonthF				'対象月FROM
Dim apintDateF				'対象日FROM
Dim apintYearT				'対象年TO
Dim apintMonthT				'対象月TO
Dim apintDateT				'対象日TO
Dim apDataFlg				'データ有無
Dim apstrSelectSysDate		'Wk作成日付
Dim apintWkCreate           'Wk作成ﾌﾗｸﾞ
Dim apintAddTenpoCd         '抽出条件追加(店舗CD)
Dim apstrKiten              '基点日
Dim apstrSql                'ﾃﾞｰﾀ抽出SQL
Dim apMeisaiTenpoCd         '店舗CD(引数)
Dim apMeisaiKigyoCd			'企業CD(引数)
Dim apstrTenpoIndex			'選択直営/FC企業の店舗INDEX(詳細分析の引渡し用)
Dim apstrDmyTenpoCd         '選択直営/FC企業選択時店舗CD(選択直営/FC企業のTOP1)

Dim apstrFcChokuei			'出力区分(1:直営/FC別 2:店舗別)
Dim apintSyuturyoku         '出力内容(出力区分:店舗別の場合→0:店/1:総合/2:店+総合、直営/FC別の場合→0:店舗/1:合計)

Dim apintErrorCd			'総合計出力ﾁｪｯｸ用

'明細ﾃﾞｰﾀ取得用
Const P_CON_COL_MENUCD = 10 'ﾒﾆｭｰCD 
Const P_CON_COL_MENUNM = 11 'ﾒﾆｭｰ名
Const P_CON_COL_SURYO  = 12 '数量
Const P_CON_COL_URIAGE = 13 '売価金額
Const P_CON_COL_GENKIN = 14 '原価金額
Const P_CON_COL_ARARI  = 15 '粗利
Const P_CON_COL_RANK_A = 18 'ﾗﾝｸA
Const P_CON_COL_RANK_B = 19 'ﾗﾝｸB
Const P_CON_COL_JYUNI  = 23 '順位
Const P_CON_COL_RANK   = 22 'ﾗﾝｸ

Const P_CON_PAGE_TAF100       = "../../ta/taf100/default.asp"  '売上入力
Const P_CON_PAGE_TITLE_TAF100 = "売上入力"
Const P_CON_PAGE_TAF130       = "../../ta/taf130/default.asp"  '売上ﾒﾆｭｰ別入力
Const P_CON_PAGE_TITLE_TAF130 = "売上メニュー別入力"

Const P_CON_MEISAI = "1"	'明細表示(画面)
Const P_CON_PDF    = "2"	'明細表示(PDF)
Const P_CON_TOTALSUM_CD = "9999999999999" '総合計時の企業CD+店舗CD

'=== 直営/FC判別用変数のセット =========================
Const P_CON_FC_CHOKUEI = 0
Const P_CON_FC_NONE    = 999999997
Const P_CON_FC_ALL     = 999999998
Const P_CON_FC_DEFAULT = 999999999	'出力区分:店舗別の場合に登録するFC企業CD
Dim apstrCommonFcSql
	apstrCommonFcSql = " CASE WHEN M_店舗.真FC区分 = 0 " & _
                       "      THEN " & P_CON_FC_CHOKUEI & _
                       "      ELSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0 " & _
                       "                THEN M_店舗.FCｵｰﾅｰ企業CD " & _
                       "                ELSE CASE WHEN M_店舗.FCｻﾞｰ企業CD <> 0 " & _
                       "                          THEN " & P_CON_FC_CHOKUEI & _
                       "                          ELSE " & P_CON_FC_NONE & " " & _
                       "                     END " & _
                       "           END " & _
                       " END "
'=======================================================

Dim apstrSanshoNendo            '参照年度
Dim apstrSanshoGatudo           '参照月度
Dim apstrSanshoDay              '参照日付
Dim apintOutKbn                 '出力区分(0:企業/3:店舗)
Dim aparrKigyoCd()              '企業ｺｰﾄﾞ
Dim aplngSelCdList              'ｾﾚｸﾄﾎﾞｯｸｽ選択値(企業/店舗)
Dim apintResult                 '処理結果
Dim apstrSanshoSysDate          '参照年度と比較するためのSYS年度


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*            : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'Wkﾃﾞｰﾀ存在ﾌﾗｸﾞ初期値設定
	If CLng(apintWkCreate) = 1 Then
		apDataFlg = False
	Else
		'wk未作成時は、Requestパラメータより判定
		If request("wkDataExist") = "1" Then
			apDataFlg = True
		Else
			apDataFlg = False
		End If
	End If
	
	'----------------------------------------------
	'　セッション値　取得
	'----------------------------------------------
	apstrKigyoCd	 = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分
	apintFcKbn       = CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrPGID		 = SESSION("PROCID")					'PGID
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	'FROM
	apintYearF       = Request("selFromYear")	'年
	apintMonthF      = Request("selFromMonth")	'月
	apintDateF       = Request("selFromDay")	'日
	'TO
	apintYearT       = Request("selToYear")		'年
	apintMonthT      = Request("selToMonth")	'月
	apintDateT       = Request("selToDay")		'日

	apstrSelKigyoCd  = Request("selKigyoList")	'企業CD
	apintSort        = Request("rdoSort")		'ｿｰﾄ順
	apSelRank        = Request("selRankList")	'選択ﾗﾝｸ
	apintJyoken      = Request("rdoJyoken")		'検索条件
	apstrTenpoData   = Request("selTenpoList")	'選択店舗ｾｯﾄ
	apstrFcOwnerData = Request("selFcOwnerList")'選択直営/FCｾｯﾄ
	apintKikan       = Request("rdoKikan")		'対象期間【1:単日/2:範囲】
	apstrFcChokuei   = Request("rdoFcChokuei")	'出力区分【1:直営/FC別 2:店舗別】
	apintSyuturyoku  = Request("shuturyokuKbn")	'出力内容【0:店舗/1:総合計/2:店舗+総合計】

	If CStr(apstrFcChokuei) = "" Then
		'値がない場合は、店舗別とみなす
		apstrFcChokuei = "2"
	End If

	apMeisaiKigyoCd  = Request("searchKigyoCd")
	apMeisaiTenpoCd  = Request("searchTenpoCd")
	If apMeisaiKigyoCd <> "" And apMeisaiTenpoCd <> "" Then	'検索対象店舗CD(明細HTML表示時のみ)
		apstrSelectTenpoCd = CStr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     CStr(Right("00000" & apMeisaiTenpoCd, 5))
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'出力区分:直営/FC別 And 出力内容:合計のみ
			apstrSelectTenpoCd = CStr(Request("searchFcKigyoCd"))
		End If
	Else
		apstrSelectTenpoCd = ""
	End If
	apintTenpoKbn = 1						   '店舗区分【1:本部/0:店舗】
	If apstrKigyoKbn = "4" Then
		'Wk_ComType = "4" 時は店舗
		apintTenpoKbn = 0
	End If

	apintDispMode   = Request("dispMode")		'明細表示ﾓｰﾄﾞ【1:明細/2:PDF】
	apintWkCreate   = Request("wkCreateFlg")	'ﾜｰｸ作成ﾌﾗｸﾞ【0:作成しない/1:作成する】
	apintAddTenpoCd = Request("addJyokenTenpo")	'店舗CD条件追加【0:追加しない/1:追加する】
	
	If apstrTenpoData = "0" Or apstrFcOwnerData = "0" Or apintTenpoKbn = 0 Then
		'店舗選択なし時 または 直営/FC選択なし時 または 店舗ﾛｸﾞｲﾝ時は基点日はなにも渡さない
		apstrKiten        = ""
	Else
		'店舗選択あり時は基点日を設定する
		apstrKiten         = Request("kitenbi")              '基点日
	End If

	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別の場合、選択店舗CDをリセットする
		'←選択企業CDで絞込みをするため
		apstrTenpoData = "0"
	End If

	apstrSelectSysDate = CStr(Request("wkCreateDate"))   'Wk作成日付
	If CStr(apstrSelectSysDate) = "" Then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSystemDate
	End If
	apintHeaderDisp = 0								   'ｴﾗｰ発生時、検索条件部非表示
	
	apGokeiFlg = 0
	apblDataExistFlg = True
	apstrMeisaiHeader = ""

	'引継選択直営/FCコードよりSQL取得用値に変換
	apstrSelFcMeisai = ""
	If apstrFcOwnerData <> "0" Then
		apstrSelFcMeisai = apstrFcOwnerData
		apstrSelFcMeisai = Replace(apstrSelFcMeisai, "999999990", P_CON_FC_CHOKUEI)
		apstrSelFcMeisai = Replace(apstrSelFcMeisai, "999999999", P_CON_FC_NONE)
	End If

	'ｴﾗｰｺｰﾄﾞ初期化
	If Request("totalDataChkError") = "" Then
		apintErrorCd = 0
	Else
		apintErrorCd = CLng(Request("totalDataChkError"))
	End If

	'----------------------------------------------
	'参照期間対象ﾁｪｯｸ(管理者以外)
	'----------------------------------------------
    If Trim(Session("ComType")) <> CON_ASPIT Then
        If CLng(apintFcKbn) = SYS_PORTAL_ID_LOGIN_KBN_NORMAL Then
            '本部・店舗
            aplngSelCdList = apstrKigyoCd
            apintOutKbn = 0                 '本部・店舗は企業固定
        Else
            If apstrSelKigyoCd = "0" Then
                aplngSelCdList = apstrTenpoData
                apintOutKbn = 3
            Else
                aplngSelCdList = apstrSelKigyoCd
                apintOutKbn = 0
            End If
        End If

        '参照日付を取得する企業を検索
        apintResult = afGetSanshoKigyo(apintOutKbn, aplngSelCdList, apstrKiten, apstrPGID, True, aparrKigyoCd)

        If apintResult = SQL_SUCCESS Then
            '企業ごとに参照日付を比較し、最も最近の参照日付を取得
            apintResult = afCompareSanshoKikan(aparrKigyoCd, apstrPGID, True, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoDay, apstrSanshoSysDate)
            Select Case apintResult
            Case SQL_SUCCESS
                If Not (afValidateTaishoKikan) Then
                    Call asErrorHTML(6)
                    Exit Sub
                End If
            Case SQL_DATA_NONE
            Case SQL_NG
                Call asErrorHTML(SQL_NG)
                Exit Sub
            End Select
        End If
    End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub


	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSystemDate)
	End If
	
	'----------------------------------------------
	'対象期間日付設定・Wk作成
	'----------------------------------------------
	If Not (afWkCreateExecute) Then
		Exit Sub
	End If


	'明細表示の場合、検索部用店舗ﾃﾞｰﾀを取得
	If CStr(apintDispMode) = P_CON_MEISAI Then
		If Not(afGetTenpoData) Then
			Exit Sub
		End If

		'店舗関係なく、取得ﾃﾞｰﾀが存在するかをﾁｪｯｸする(総合計時以外)
		If Not ( CStr(apstrFcChokuei) <> "1" And CLng(apintSyuturyoku) = 1 ) Then
			If Not(afChkMeisaiDataExist()) Then
				Exit Sub
			End If
		End If

		'ﾘﾝｸ表示設定
		Call asSetLinkURL()
	End If


	'明細用ﾃﾞｰﾀ取得(PDF/明細共通)
	If Not(afGetMeisaiData()) Then
		Exit Sub
	End If


	'処理分岐(ﾌﾟﾚﾋﾞｭｰ:帳票表示 / 検索:明細表示)
	If CStr(apintDispMode) = P_CON_MEISAI Then

		'詳細分析への遷移用の店舗INDEX・店舗CD取得
		'(出力区分:直営/FC別 And 出力内容:合計のみ)
		apstrTenpoIndex = ""
		apstrDmyTenpoCd = ""
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			If Not afGetTenpoIndex() Then
				Exit Sub
			End If
			If Not afGetDummyTenpoCd() Then
				Exit Sub
			End If
		End If

		'明細作成
		Call asMakeMeisaiHTML()
	Else
		'帳票出力処理(SVF)
		If Not(afOpenReportHTML) Then
			Exit Sub
		End If
	End If

End Sub
%>

<%
Function afWkCreateExecute()
'************************************************************************
'*  関数名　　: Function afWkCreateExecute() 
'*  機能概要　: ﾜｰｸﾃﾞｰﾀを作成する
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xTaisyoKigyo()	'表示対象企業
Dim xCnt			'INDEX
Dim xIdx			'INDEX
Dim xResult			'検索結果
Dim xSql			'SQL
Dim xItemSql		'項目SQL
Dim xChkSql			'ﾁｪｯｸ用SQL
Dim xHikakuFlag		'比較チェックするかのフラグ

Dim xWk_DateF_F
Dim xWk_DateT_T
Dim xWk_RankA
Dim xWk_RankB
	
	'初期化
	afWkCreateExecute = False
	
	'出力内容 = 店舗明細のみの場合、総合計は出力しない
	If CLng(apintSyuturyoku) = 0 Then
		apblTotalFlg = False
	Else
		apblTotalFlg = True
	End If
	
	Dim xKigyoCd
	If CStr(apintWkCreate) = "0" Then
		If apMeisaiKigyoCd <> "" And apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
			'企業が特定されている場合、その企業(総合計時除く)
			xKigyoCd = apMeisaiKigyoCd
		Else
			'企業未特定時は、検索条件で選択された企業
			xKigyoCd = apstrSelKigyoCd
		End If
	Else
		'Wk作成時は検索条件で指定された企業
		xKigyoCd = apstrSelKigyoCd
	End If
	

	'---------------------------------------------
	'  企業マスタ・売上基本マスタ取得用のSQL作成
	'---------------------------------------------
	xSql = " SELECT M_企業.企業CD "
	xSql = xSql & ",決算日 "
	xSql = xSql & ",決算月 "
	xSql = xSql & ",月度ﾌﾗｸﾞ "
	xSql = xSql & ",年度ﾌﾗｸﾞ "
	xSql = xSql & ",企業略称 "
	If CStr(apintWkCreate) = "1" Then
		'Wk作成時
		xSql = xSql & ",IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) AS Aﾗﾝｸ "
		xSql = xSql & ",IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) AS Bﾗﾝｸ "
	Else
		'Wk未作成時
		xSql = xSql & ",0 AS Aﾗﾝｸ "
		xSql = xSql & ",0 AS Bﾗﾝｸ "
	End If
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'直営／ＦＣ別 で 合計のみ選択時
		xSql = xSql & ", 0 AS 業態CD "
		xSql = xSql & ", " & apstrCommonFcSql & " AS KeyCD "
	Else
		xSql = xSql & ",M_店舗.業態CD "
	End If
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &               cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrTenpoData)
	xSql = xSql & "            ) WK_選択店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	If CStr(apintWkCreate) = "1" Then
		'Wk作成時
		xSql = xSql & " INNER JOIN M_売上基本 "
		xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
		xSql = xSql & "  LEFT JOIN M_売上業態基本 "
		xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
	Else
		'Wk未作成時は、売上基本、業態基本ﾏｽﾀからの情報を取得しない(対象期間作成用の項目のみを取得)
	End If
	If CStr(apstrFcChokuei) = "1" Then
		'直営／ＦＣ別
		If apstrSelFcMeisai <> "" Then
			xSql = xSql & " WHERE " & apstrCommonFcSql & " IN (" & apstrSelFcMeisai & ") "
		End If
	End If
	xSql = xSql & " GROUP BY M_企業.企業CD "
	xSql = xSql & "        , 決算日 "
	xSql = xSql & "        , 決算月 "
	xSql = xSql & "        , 月度ﾌﾗｸﾞ "
	xSql = xSql & "        , 年度ﾌﾗｸﾞ "
	xSql = xSql & "        , 企業略称 "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'直営／ＦＣ別 で 合計のみ選択時
		xSql = xSql & "    , " & apstrCommonFcSql
	Else
		xSql = xSql & "    , M_店舗.業態CD "
	End If
	If CStr(apintWkCreate) = "1" Then
		'Wk作成時
		xSql = xSql & "    , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
		xSql = xSql & "    , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
	End If


	'---------------------------------------------
	'  直営/FC別の場合、ランク設定重複チェック
	'  ⇒直営店内で設定重複していないかのチェック)
	'---------------------------------------------
	If CStr(apintWkCreate) = "1" Then
		'Wk作成時
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			'直営／ＦＣ別 で 合計のみ選択時
			'直営／ＦＣごとで、業態が重複になっていないかチェック

			xChkSql = " SELECT 企業CD, KeyCD, COUNT(Aﾗﾝｸ), COUNT(Bﾗﾝｸ)"
			xChkSql = xChkSql & "   FROM (" & xSql & ")WK_対象 "
			xChkSql = xChkSql & "  GROUP BY 企業CD, KeyCD"
			xChkSql = xChkSql & " HAVING COUNT(Aﾗﾝｸ) > 1 OR COUNT(Bﾗﾝｸ) > 1 "
			'SQL実行
			xResult = cfMkArraySearchData(xChkSql, xCnt, xTaisyoKigyo, False)
			Select Case xResult
				Case SQL_DATA_NONE,SQL_DATA_DEL
				'データ無し処理
				Case SQL_NG
				'Dbエラー時処理
					Call asErrorHTML(99)
					Call csOutputLogTxt(err.number, "afWkCreateExecute(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
					Exit Function
				Case Else
					'別ﾗﾝｸの設定がある場合、ｴﾗｰ
					Call asErrorHTML(5)
					Exit Function
			End Select
		End If
	End If


	'---------------------------------------------
	'  企業マスタ・売上基本マスタ情報の取得
	'---------------------------------------------
	'取得順だけを追加
	xSql = xSql & " ORDER BY M_企業.企業CD "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'直営／ＦＣ別 で 合計のみ選択時
		xSql = xSql & "    , " & apstrCommonFcSql
	Else
		xSql = xSql & "    , M_店舗.業態CD "
	End If
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,False)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			If CStr(apintWkCreate) = "1" Then
				'売上基本マスタが存在しない
				Call asErrorHTML(3)
			Else
				'Wk未作成時(企業マスタのデータが存在しない)
				Call asErrorHTML(SQL_DATA_NONE)
			End If
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(err.number, "afWkCreateExecute(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Call asErrorHTML(99)
			Exit Function
	End Select
	

	'対象企業分ループ
	For xIdx = 0 To xCnt-1

		'◆ メイン処理 ◆
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)			'企業CD
		apstrKessanD    = CLng(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM    = CLng(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg   = CLng(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg  = CLng(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apRankA         = xTaisyoKigyo(6,xIdx)			'Aランク
		apRankB         = xTaisyoKigyo(7,xIdx)			'Bランク
		apGyotai        = xTaisyoKigyo(8,xIdx)			'業態CD
		'ｷｰCD(FC企業CD)
		apFcKigyoKeyCd  = ""
		If CStr(apstrFcChokuei) = "1" Then
			'出力区分:直営/FC別
			apFcKigyoKeyCd = apstrSelFcMeisai
			If Ubound(xTaisyoKigyo, 1) = 9 Then
				'FC企業CDを取得している場合(出力内容:合計のみの場合)
				apFcKigyoKeyCd = xTaisyoKigyo(9,xIdx)
			End If
		End If

		
		'対象日付・累積日付を取得
		If Not(afGetHiduke()) Then Exit Function
		
		'明細表示用対象日付の保存
		If apstrMeisaiHeader = "" Then
			apstrMeisaiHeader = apstrHeader
		End If
		
		'ｻﾞｰ・SVRの場合、自企業と同じ企業日付を設定(存在すれば)
		If CLng(apintFcKbn) = 2 Or CLng(apintFcKbn) = 3 Then
			If CStr(apstrSelKigyoCd) = CStr(apstrKigyoCd) Then
				apstrMeisaiHeader = apstrHeader
			End If
		End If
		
		'企業が特定されている場合は、その企業の対象日
		If apMeisaiKigyoCd <> "" And CStr(apMeisaiKigyoCd) = CStr(Right("00000000" & apstrSelKigyoCd, 8)) Then
			apstrMeisaiHeader = apstrHeader
		End If
		
		'Wk未作成時は、対象期間文言を作成し、抜ける
		If CStr(apintWkCreate) = "0" Then
			afWkCreateExecute = True
			Exit Function
		End If


		'WK作成
		If Not(asWkCreate()) Then
			Exit Function
		End If


		'比較チェックするかどうか判断
		xHikakuFlag = False
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'出力区分:直営/FC別 And 出力内容:合計のみ
			If CStr(apFcKigyoKeyCd) <> "0" And aplngWkRecCount > 0 Then
			'登録したデータがFC店 And 登録データあり の場合
				'チェックを行う
				xHikakuFlag = True
			Else
			'上記以外の場合は、チェックしない
			End If
		Else
			'チェックを行う
			xHikakuFlag = True
		End If


		'対象範囲比較
		If xHikakuFlag Then
			If xWk_DateF_F<>apstrDateF_F And xWk_DateF_F<>"" Then
				apGokeIflg=1
			End If
			If xWk_DateT_T<>apstrDateT_T And xWk_DateT_T<>"" Then
				apGokeIflg=1
			End If
		
			If xWk_RankA<>CStr(apRankA) And xWk_RankA<>"" Then
				apGokeIflg=2
			End If
			If xWk_RankB<>CStr(apRankB) And xWk_RankB<>"" Then
				apGokeIflg=2
			End If
		End If

		
		'期間・ﾗﾝｸﾁｪｯｸ(範囲が異なっている場合、ｴﾗｰ) - 総合計出力時のみﾁｪｯｸする
		If CLng(apintSyuturyoku) <> 0 Then
			Select Case apGokeIflg
				Case 1  '対象期間ﾁｪｯｸｴﾗｰ
					apintErrorCd = 4
				Case 2  'ﾗﾝｸﾁｪｯｸｴﾗｰ
					apintErrorCd = 5
			End Select
		End If


		'-----------------------------
		'　比較用値をセット
		'-----------------------------
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'出力区分:直営/FC別 And 出力内容:合計のみ
			If CStr(apFcKigyoKeyCd) = "0" Then
			'登録したデータが直営店 の場合
				'比較対象ではないので、値をリセット
				xWk_DateF_F = ""
				xWk_DateT_T = ""
				xWk_RankA   = ""
				xWk_RankB   = ""
				'合計作成フラグをリセット
				apblTotalFlg = False
			ElseIf aplngWkRecCount > 0 Then
			'登録したデータがFC店 And 登録データあり の場合
				'比較対象なので、値をセット
				xWk_DateF_F = apstrDateF_F
				xWk_DateT_T = apstrDateT_T
				xWk_RankA   = CStr(apRankA)
				xWk_RankB   = CStr(apRankB)
				'合計作成フラグをセット
				apblTotalFlg = True
			Else
			'上記以外の場合は、前回設定値を保持させておく
			End If
		Else
			xWk_DateF_F = apstrDateF_F
			xWk_DateT_T = apstrDateT_T
			xWk_RankA   = CStr(apRankA)
			xWk_RankB   = CStr(apRankB)
		End If
	Next
	
	'総合計出力判定(総合計のみ 選択時)
	'総合計出力NGの場合、ｴﾗｰﾒｯｾｰｼﾞを出して終了
	If CStr(apstrFcChokuei) <> "1" And CLng(apintSyuturyoku) = 1 And apintErrorCd <> 0 Then
		Call asErrorHTML(apintErrorCd)
		Exit Function
	End If

	'総合計 or FC店計を作成
	If (apblTotalFlg) And apGokeIflg = 0 Then
		If Not(afTotalSQL) Then
			Exit Function
		End If
	End If
	
	'明細表示以外でINSERT対象データが無い場合は、「ﾃﾞｰﾀがありません」
	If Not(apDataFlg) And CStr(apintDispMode) <> P_CON_MEISAI Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	'Wkが作成された場合、ABCD分析用Wkを作成する
	If apDataFlg = True Then
		If Not(afCreateABCD) Then
			Exit Function
		End If

		'全データの順位設定
		If Not(afUpdateABCD) Then
			Exit Function
		End If
	End If
	
	afWkCreateExecute = True
	
End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 対象日付ｹﾞｯﾄ
'*  引数　　　: なし
'*  戻り値　　: 成功:True / 失敗:False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************
Dim xDateF_F			'明細対象期間FROM(日付)
Dim xDateF_T			'明細対象期間FROM_To(日付)
Dim xDateT_F			'明細対象期間TO_From(日付)
Dim xDateT_T			'明細対象期間TO(日付)

	afGetHiduke = false		'戻り値初期化
	
	'◇ 対象期間を設定する ◇
	select case apintJyoken
	case 1
	'----- 年度指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF
		call csChangeNendo(apstrDateF,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO(期間条件=範囲の場合のみ実施)
		if cstr(apintKikan) = "1" then
			'単日の場合、FROMとTOの日付は同じ
			apstrDateT = apstrDateF
			xDateT_F = xDateF_F
			xDateT_T = xDateF_T
		else
			apstrDateT = apintYearT
			call csChangeNendo(apstrDateT,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg),xDateT_F,xDateT_T)
		end if
		
		'対象期間ヘッダ。明細の場合は「対象年：」を表示しない
		apstrHeader = ""
		if cstr(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = "対象年   ： "
		end if
		
		'FROMとTOが同じ年の場合、"～"を表示しない(明細出力時のみ)
		apstrHeader = apstrHeader & Left(apstrDateF,4) & "年度"
		if apstrDateF <> apstrDateT or cstr(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = apstrHeader & " ～ " & Left(apstrDateT,4) & "年度" 
		end if
		
		'明細表示の場合、～年～月～日を付与
		if cstr(apintDispMode) = P_CON_MEISAI then 
			apstrHeader = apstrHeader & "  " _
									  & Format(xDateF_F, "yyyy年mm月dd日") & "～" _
									  & Format(xDateT_T, "yyyy年mm月dd日")
		end if
		
	case 2
	'----- 月度指定 ------
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF
		call csGetGetudoDate(apstrDateF,CLng(apstrKessanD),CLng(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO(期間条件=範囲の場合のみ実施)
		if cstr(apintKikan) = "1" then
			'単日の場合、FROMとTOの日付は同じ
			apstrDateT = apstrDateF
			xDateT_F = xDateF_F
			xDateT_T = xDateF_T
		else
			apstrDateT = apintYearT & "/" & apintMonthT
			call csGetGetudoDate(apstrDateT,CLng(apstrKessanD),CLng(apintGetudoFlg),xDateT_F,xDateT_T)
		end if
		
		'対象期間ヘッダ。明細の場合は「対象年：」を表示しない
		apstrHeader = ""
		if cstr(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = "対象月   ： "
		end if

		apstrHeader = apstrHeader & Left(apstrDateF,4) & "年" & Mid(apstrDateF,6,2) & "月度"
		
		'FROMとTOが同じ年の場合、"～"を表示しない		  
		if apstrDateF <> apstrDateT or cstr(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = apstrHeader & " ～ " & Left(apstrDateT,4) & "年" & Mid(apstrDateT,6,2) & "月度"				  
		end if
		
		'明細表示の場合、～年～月～日を付与
		if cstr(apintDispMode) = P_CON_MEISAI then 
			apstrHeader = apstrHeader & "  " _
									  & Format(xDateF_F, "yyyy年mm月dd日") & "～" _
									  & Format(xDateT_T, "yyyy年mm月dd日")
		end if
					   			  
	case 3
	'----- 日指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'②明細対象期間TO(期間条件=範囲の場合のみ実施)
		if cstr(apintKikan) = "1" then
			'単日の場合、FROMとTOの日付は同じ
			apstrDateT = apstrDateF
		else
			apstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT
		end if
		
		'対象期間ヘッダ。明細の場合は「対象日：」を表示しない
		apstrHeader = ""
		if cstr(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = "対象日   ： "
		end if
		
		'FROM～TOが同じ日は、曜日も表示する
		if apstrDateF = apstrDateT then
			apstrHeader = apstrHeader & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(apstrDateF)
		else
			apstrHeader = apstrHeader & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(apstrDateT,4) & "年" & _
						  Mid(apstrDateT,6,2) & "月" & _
						  Right(apstrDateT,2) & "日"
		end if
	end select
	
	'比較用に対象期間開始～終了日をグローバル変数にｾｯﾄ
	If CLng(apintKikan) <> 1 Then
		'範囲指定の場合
		apstrDateF_F = xDateF_F
		apstrDateT_T = xDateT_T
	Else
		'単日指定の場合･･･FROMと同じ値をセット
		apstrDateF_F = xDateF_F
		apstrDateT_T = xDateF_F
	End If

	afGetHiduke = true		'戻り値初期化

end function
%>


<%
Function asWkCreate()
'************************************************************************
'*  関数名　　: Function asWkCreate()
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/21 Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql				'SQL
Dim xTblNm				'ﾃｰﾌﾞﾙ名(日別 or 月別)
Dim xWhereDate
Dim xTenpoMSQL			'対象店舗絞込みｻﾌﾞｸｴﾘ
Dim xstrJoinSql			'帳票表示設定取得用:結合SQL
Dim xstritemKigyoCD_L	'帳票表示設定取得用:企業CDL
Dim xstritemKigyoNM_L	'帳票表示設定取得用:企業名称L
Dim xstrItemKigyoDisp_R	'帳票表示設定取得用:企業R
Dim xstrItemTenpoNM		'帳票表示設定取得用:店舗名称

On Error Resume Next

	asWkCreate = False

	aplngWkRecCount = 0

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPGID)
		Call asErrorHTML(99)
		Exit Function
	End If
	

'一時データ保管としてSVA_ABC分析を使用

	'検索条件によって使用ﾌｧｲﾙを変更する
	If CLng(apintJyoken) = 3 Then
		xTblNm = "A_日別ﾒﾆｭｰF"
		xWhereDate ="売上日"
	Else
		xTblNm = "A_月別ﾒﾆｭｰF"
		If CLng(apintJyoken)=1 Then
			xWhereDate ="売上年度"
		Else
			xWhereDate ="売上年月"
		End If
	End If


	'----------------------------------------------
	'　店舗絞込み(ｻﾌﾞｸｴﾘ)
	'----------------------------------------------
	xTenpoMSQL = " (SELECT M_店舗.* "
	xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoCD_L   & " AS 企業CDL"
	xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoNM_L   & " AS 企業名称L"
	xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoDisp_R & " AS 企業名称R"
	xTenpoMSQL = xTenpoMSQL & "," & xstrItemTenpoNM     & " AS 店舗名称WK "
	xTenpoMSQL = xTenpoMSQL & "  FROM M_店舗 "
	xTenpoMSQL = xTenpoMSQL & " INNER JOIN ("
	xTenpoMSQL = xTenpoMSQL &               cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrTenpoData)
	xTenpoMSQL = xTenpoMSQL & "            ) WK_選択店舗 "
	xTenpoMSQL = xTenpoMSQL & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
	xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xTenpoMSQL = xTenpoMSQL & xstrJoinSql
	xTenpoMSQL = xTenpoMSQL & " WHERE 1 = 1 "
	If CStr(apGyotai) <> "0" Then
		xTenpoMSQL = xTenpoMSQL & " AND M_店舗.業態CD = " & apGyotai
	End If
	If apFcKigyoKeyCd <> "" Then
		xTenpoMSQL = xTenpoMSQL & " AND " & apstrCommonFcSql & " IN ( " & apFcKigyoKeyCd & " ) "
	End If
	xTenpoMSQL = xTenpoMSQL & ") WK_店舗 "


	'----------------------------------------------
	'　登録SQL
	'----------------------------------------------
	xSql = "INSERT INTO SVA_ABC分析"
	xSql = xSql & " ( " & afGetWkItem_ABCWork() & " ) "
	'SELECT
	xSql = xSql & " SELECT '" & apstrSessionID & "' "
	xSql = xSql & "      , '" & apstrSystemDate & "'"
	xSql = xSql & "      , WK_ﾒﾆｭｰ.企業CD "
	xSql = xSql & "      , WK_ﾒﾆｭｰ.企業CDL "
	xSql = xSql & "      , WK_ﾒﾆｭｰ.企業名称L "
	xSql = xSql & "      , WK_ﾒﾆｭｰ.店舗CD"
	xSql = xSql & "      , WK_ﾒﾆｭｰ.店舗名称"
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "  , WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD AS 地区業態CD "
		xSql = xSql & "  , CASE WHEN WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD = " & P_CON_FC_CHOKUEI & " THEN '直営店' "
		xSql = xSql & "         WHEN WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD = " & P_CON_FC_NONE & " THEN '企業設定なし' "
		xSql = xSql & "         ELSE M_企業.企業略称 "
		xSql = xSql & "    END "
		If CLng(apintSyuturyoku) = 1 Then
			xSql = xSql & " + '計' "
		End If
		xSql = xSql & "    AS 地区業態名称 "
	Else
		'出力区分:店舗別
		xSql = xSql & "   , " & P_CON_FC_DEFAULT	'地区業態CD
		xSql = xSql & "   , '' "					'地区業態名称
	End If
	If CLng(apintJyoken) = 3 And apstrDateF = apstrDateT Then
		xSql = xSql & "   , WK_天候.天候 "
	Else
		xSql = xSql & "   , 0 天候 "
	End If
	xSql = xSql & "       , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
	xSql = xSql & "       , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称 "
	xSql = xSql & "       , WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key "
	xSql = xSql & "       , ﾒﾆｭｰCD "
	xSql = xSql & "       , ﾒﾆｭｰ名称 "
	xSql = xSql & "       , 数量 "
	xSql = xSql & "       , 売価金額 "
	xSql = xSql & "       , 原価金額 "
	xSql = xSql & "       , 粗利 "
	xSql = xSql & "       , WK_合計.数量計 "
	xSql = xSql & "       , WK_合計.売価計 "
	xSql = xSql & "       , WK_合計.原価計 "
	xSql = xSql & "       , WK_合計.粗利計 "
	xSql = xSql & "       , 0 "	'総合計数量
	xSql = xSql & "       , 0 "	'総合計金額
	xSql = xSql & "       , 0 "	'総合計原価
	xSql = xSql & "       , 0 "	'総合計粗利
	xSql = xSql & "       , " & apRankA
	xSql = xSql & "       , " & apRankB
	xSql = xSql & "       , '" & apstrDateF_F & "'"
	xSql = xSql & "       , '" & apstrDateT_T & "'"
	xSql = xSql & "       , 0 "	'売価
	xSql = xSql & "       , 0 "	'原価
	xSql = xSql & "       , 0 "	'原価率
	xSql = xSql & "       , 0 "	'構成比
	xSql = xSql & "       , 0 "	'累計費
	xSql = xSql & "       , '' "	'ランク
	xSql = xSql & "      , WK_ﾒﾆｭｰ.企業名称R "
	xSql = xSql & "       , 0 "	'順位
	'FROM(WK_ﾒﾆｭｰ)
	xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT WK_店舗.企業CD "
	xSql = xSql & "        , WK_店舗.企業CDL "
	xSql = xSql & "        , WK_店舗.企業名称L "
	xSql = xSql & "        , WK_店舗.企業名称R "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
	'出力区分:直営/FC別 And 出力内容:合計のみ
		xSql = xSql & "    , 0  AS 店舗CD "
		xSql = xSql & "    , '' AS 店舗名称 "
	Else
		xSql = xSql & "    , WK_店舗.店舗CD "
		xSql = xSql & "    , WK_店舗.店舗名称WK AS 店舗名称 "
	End If
	xSql = xSql & "        , SUM(数量) 数量 "
	xSql = xSql & "        , SUM(売価金額) 売価金額 "
	xSql = xSql & "        , SUM(原価金額) 原価金額 "
	xSql = xSql & "        , SUM(売価金額)-SUM(原価金額) 粗利 "
	xSql = xSql & "        , ﾒﾆｭｰCD "
	xSql = xSql & "        , ﾒﾆｭｰ名称 "
	xSql = xSql & "        , ﾒﾆｭｰ部門CD "
	xSql = xSql & "        , '' ﾒﾆｭｰ部門名称 "
	xSql = xSql & "        , '0' ﾒﾆｭｰ部門Key "
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "    , " & Replace(apstrCommonFcSql, "M_店舗.", "") & " AS FCｵｰﾅｰ企業CD "
	End If
	'　　　　　　　　　過去実績の参照に対応
	xSql = xSql & "     FROM "
	xSql = xSql &            cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
	xSql = xSql & "    INNER JOIN " & xTenpoMSQL
	xSql = xSql & "       ON " & xTblNm & ".企業CD = WK_店舗.企業CD "
	xSql = xSql & "      AND " & xTblNm & ".店舗CD = WK_店舗.店舗CD "
	xSql = xSql & "    WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	xSql = xSql & "      AND 数量<>0"
	xSql = xSql & "    GROUP BY WK_店舗.企業CD "
	xSql = xSql & "           , WK_店舗.企業CDL "
	xSql = xSql & "           , WK_店舗.企業名称L "
	xSql = xSql & "           , WK_店舗.企業名称R "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
	'出力区分:直営/FC別 And 出力内容:合計のみ
	Else
		xSql = xSql & "       , WK_店舗.店舗CD "
		xSql = xSql & "       , WK_店舗.店舗名称WK "
	End If
	xSql = xSql & "           , ﾒﾆｭｰCD "
	xSql = xSql & "           , ﾒﾆｭｰ名称 "
	xSql = xSql & "           , ﾒﾆｭｰ部門CD "
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "       , " & Replace(apstrCommonFcSql, "M_店舗.", "")
	End If
	xSql = xSql & "      ) WK_ﾒﾆｭｰ"
	'JOIN(天候)
	If CLng(apintJyoken) = 3 And apstrDateF = apstrDateT Then
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "      SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,天候 "
		xSql = xSql & "        FROM A_日別売上F "
		xSql = xSql & "       INNER JOIN " & xTenpoMSQL
		xSql = xSql & "          ON A_日別売上F.企業CD = WK_店舗.企業CD "
		xSql = xSql & "         AND A_日別売上F.店舗CD = WK_店舗.店舗CD "
		xSql = xSql & "       WHERE 売上日 = '" & apstrDateF & "'"
		xSql = xSql & "           ) WK_天候 "
		xSql = xSql & "   ON WK_ﾒﾆｭｰ.企業CD = WK_天候.企業CD "
		xSql = xSql & "  AND WK_ﾒﾆｭｰ.店舗CD = WK_天候.店舗CD "
	End If
	'JOIN(売上計)
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & "       SELECT WK_店舗.企業CD "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
	'出力区分:直営/FC別 And 出力内容:合計のみ
		xSql = xSql & "        , 0 AS 店舗CD "
	Else
		xSql = xSql & "        , WK_店舗.店舗CD "
	End If
	xSql = xSql & "            , SUM(数量) 数量計 "
	xSql = xSql & "            , SUM(売価金額) 売価計 "
	xSql = xSql & "            , SUM(原価金額) 原価計 "
	xSql = xSql & "            , SUM(売価金額)-SUM(原価金額) 粗利計 "
	xSql = xSql & "            , '0' ﾒﾆｭｰ部門Key "
	'　　　　　　　　　　　過去実績の参照に対応
	xSql = xSql & "         FROM "
	xSql = xSql &                cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
	xSql = xSql & "        INNER JOIN " & xTenpoMSQL
	xSql = xSql & "           ON " & xTblNm & ".企業CD = WK_店舗.企業CD "
	xSql = xSql & "          AND " & xTblNm & ".店舗CD = WK_店舗.店舗CD "
	xSql = xSql & "        WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	xSql = xSql & "        GROUP BY WK_店舗.企業CD "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
	'出力区分:直営/FC別 And 出力内容:合計のみ
	Else
		xSql = xSql & "           , WK_店舗.店舗CD "
	End If
	xSql = xSql & "            ) WK_合計 "
	xSql = xSql & "    ON WK_ﾒﾆｭｰ.企業CD = WK_合計.企業CD "
	xSql = xSql & "   AND WK_ﾒﾆｭｰ.店舗CD = WK_合計.店舗CD "
	xSql = xSql & "   AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key = WK_合計.ﾒﾆｭｰ部門Key "
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "  LEFT JOIN M_企業 "
		xSql = xSql & "    ON M_企業.企業CD = WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD "
	End If

	objConn.execute xSql, aplngWkRecCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(99)
		Exit Function
	End If

	'処理件数が0件以上の場合はﾃﾞｰﾀあり
	If aplngWkRecCount <> 0 Then
		apDataFlg = True
	End If

	asWkCreate = True

End Function
%>

<%
Function afTotalSQL()
'************************************************************************
'*  関数名　　: afTotalSQL()
'*  機能概要　: 総合計計算
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/21 Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加＆レスポンス改善 by 神田
'************************************************************************
Dim xSql
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

On Error Resume Next

	afTotalSQL = False

	'ﾒﾆｭｰ部門別の総合計
	xSql = " INSERT INTO SVA_ABC分析 "
	xSql = xSql & " ( " & afGetWkItem_ABCWork() & " ) "
	xSql = xSql & " SELECT SVA_ABC分析.SESSIONID "
	xSql = xSql & "      , SVA_ABC分析.作成日時 "
	xSql = xSql & "      , 99999999 "				'企業CD
	xSql = xSql & "      , SVA_ABC分析.企業CDL "
	xSql = xSql & "      , SVA_ABC分析.企業名称L "
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "  , 0 "					'店舗CD
		xSql = xSql & "  , '' "					'店舗名称
		xSql = xSql & "  , " & P_CON_FC_ALL		'地区業態CD
		xSql = xSql & "  , 'ＦＣ店計' "			'地区業態名称
	Else
		'出力区分:店舗別
		xSql = xSql & "  , 99999 "				'店舗CD
		xSql = xSql & "  , '' "					'店舗名称
		xSql = xSql & "  , " & P_CON_FC_DEFAULT	'地区業態CD
		xSql = xSql & "  , '' "					'地区業態名称
	End If
	xSql = xSql & "      , 0 "			'天候
	xSql = xSql & "      , ﾒﾆｭｰ部門CD "
	xSql = xSql & "      , ﾒﾆｭｰ部門名称 "
	xSql = xSql & "      , ﾒﾆｭｰ部門Key "
	xSql = xSql & "      , ﾒﾆｭｰCD "
	xSql = xSql & "      , ﾒﾆｭｰ名称 "
	xSql = xSql & "      , 数量 "
	xSql = xSql & "      , 売価金額 "
	xSql = xSql & "      , 原価金額 "
	xSql = xSql & "      , 粗利 "
	xSql = xSql & "      , WK_全店計.合計数量 "
	xSql = xSql & "      , WK_全店計.合計売価 "
	xSql = xSql & "      , WK_全店計.合計原価 "
	xSql = xSql & "      , WK_全店計.合計粗利 "
	xSql = xSql & "      , 0 "	'総合計数量
	xSql = xSql & "      , 0 "	'総合計金額
	xSql = xSql & "      , 0 "	'総合計原価
	xSql = xSql & "      , 0 "	'総合計粗利
	xSql = xSql & "      , RANKA "
	xSql = xSql & "      , RANKB "
	xSql = xSql & "      , 対象期間F "
	xSql = xSql & "      , 対象期間T "
	xSql = xSql & "      , 0 "	'売価
	xSql = xSql & "      , 0 "	'原価
	xSql = xSql & "      , 0 "	'原価率
	xSql = xSql & "      , 0 "	'構成比
	xSql = xSql & "      , 0 "	'累計費
	xSql = xSql & "      , '' "	'ランク
	xSql = xSql & "      , '' "	'企業名称R
	xSql = xSql & "      , 0"	'順位
	'FROM
	xSql = xSql & "  FROM ( "
	xSql = xSql & "       SELECT SESSIONID "
	xSql = xSql & "            , 作成日時 "
	xSql = xSql & "            , 企業CDL "
	xSql = xSql & "            , 企業名称L "
	xSql = xSql & "            , ﾒﾆｭｰ部門CD "
	xSql = xSql & "            , ﾒﾆｭｰ部門名称 "
	xSql = xSql & "            , ﾒﾆｭｰ部門Key "
	xSql = xSql & "            , ﾒﾆｭｰCD "
	xSql = xSql & "            , ﾒﾆｭｰ名称 "
	xSql = xSql & "            , SUM(数量) AS 数量 "
	xSql = xSql & "            , SUM(売価金額) AS 売価金額 "
	xSql = xSql & "            , SUM(原価金額) AS 原価金額 "
	xSql = xSql & "            , SUM(粗利) AS 粗利 "
	xSql = xSql & "            , RANKA "
	xSql = xSql & "            , RANKB "
	xSql = xSql & "            , 対象期間F "
	xSql = xSql & "            , 対象期間T "
	xSql = xSql & "         FROM SVA_ABC分析"
	'	WHERE
	xSql = xSql & "        WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "          AND 作成日時  = '" & apstrSystemDate & "'"
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "      AND SVA_ABC分析.地区業態CD <> " & P_CON_FC_CHOKUEI
	End If
	'	GROUP BY
	xSql = xSql & "        GROUP BY SVA_ABC分析.SESSIONID "
	xSql = xSql & "               , SVA_ABC分析.作成日時 "
	xSql = xSql & "               , SVA_ABC分析.企業CDL "
	xSql = xSql & "               , SVA_ABC分析.企業名称L "
	xSql = xSql & "               , ﾒﾆｭｰCD "
	xSql = xSql & "               , ﾒﾆｭｰ名称 "
	xSql = xSql & "               , ﾒﾆｭｰ部門CD "
	xSql = xSql & "               , ﾒﾆｭｰ部門名称 "
	xSql = xSql & "               , ﾒﾆｭｰ部門Key "
	xSql = xSql & "               , RANKA "
	xSql = xSql & "               , RANKB "
	xSql = xSql & "               , 対象期間F "
	xSql = xSql & "               , 対象期間T "
	xSql = xSql & "       ) SVA_ABC分析 "
	'JOIN
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT SESSIONID, 作成日時 "
	xSql = xSql & "            , SUM(数量) 合計数量 "
	xSql = xSql & "            , SUM(売価金額) 合計売価 "
	xSql = xSql & "            , SUM(原価金額) 合計原価 "
	xSql = xSql & "            , SUM(粗利) 合計粗利 "
	xSql = xSql & "         FROM SVA_ABC分析"
	xSql = xSql & "        WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "          AND 作成日時  = '" & apstrSystemDate & "'"
	If CStr(apstrFcChokuei) = "1" Then
		'出力区分:直営/FC別
		xSql = xSql & "      AND SVA_ABC分析.地区業態CD <> " & P_CON_FC_CHOKUEI
	End If
	xSql = xSql & "        GROUP BY SESSIONID, 作成日時"
	xSql = xSql & "            ) WK_全店計"
	xSql = xSql & "    ON SVA_ABC分析.SESSIONID = WK_全店計.SESSIONID"
	xSql = xSql & "   AND SVA_ABC分析.作成日時  = WK_全店計.作成日時"

	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afTotalSQL(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(99)
		Exit Function
	End If

	afTotalSQL = True

End Function
%>

<%
Function afCreateABCD()
'************************************************************************
'*  関数名　　: Function afCreateABCD()
'*  機能概要　: ABCD用WK作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/20 Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加＆レスポンス改善 by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTaisyoKigyo()
Dim xIdx
Dim xTemp
Dim xCalcSuryoRank
Dim xCalcArariRank

On Error Resume Next

	afCreateABCD = False


	'登録企業CD・店舗CD(地区業態CD)を取得
	xSql = " SELECT 企業CD "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		xSql = xSql & ",地区業態CD "
	Else
		xSql = xSql & ",店舗CD "
	End If
	xSql = xSql & "  FROM SVA_ABC分析 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSystemDate & "'"
	xSql = xSql & " GROUP BY 企業CD "
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		xSql = xSql & "    , 地区業態CD"
	Else
		xSql = xSql & "    , 店舗CD"
	End If
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(err.number,"afCreateABCD(crw.asp):" & err.Description, "Error", apstrPGID)
			Call asErrorHTML(99)
			Exit Function
	End Select



	'抽出用数量ﾗﾝｸ文字列
	xCalcSuryoRank = "CASE WHEN 合計数量=0 THEN 0 ELSE ROUND((数量累計/合計数量*100),1) END"
	'抽出用粗利ﾗﾝｸ文字列
	'  自分自身の粗利が累計に加算されていない修正 Rev 13.1.18
	xCalcArariRank = "CASE WHEN 合計粗利=0 THEN 0 ELSE ROUND((粗利累計/合計粗利*100),1) END"


	'企業・店舗ごとにワーク登録
	For xIdx = 0 To xCnt-1

		xSql = " INSERT INTO SVA_ABCD分析2"
		xSql = xSql & " ( " & afGetWkItem_ABCDWork() & " ) "
		'SELECT
		xSql = xSql & " SELECT '" & apstrSessionID & "'"
		xSql = xSql & "      , '" & apstrSystemDate & "'"
		xSql = xSql & "      , WK_数量累計.企業CD "
		xSql = xSql & "      , WK_数量累計.企業CDL "
		xSql = xSql & "      , WK_数量累計.企業名称L "
		xSql = xSql & "      , WK_数量累計.企業名称R "
		xSql = xSql & "      , WK_数量累計.店舗CD "
		xSql = xSql & "      , WK_数量累計.店舗名称 "
		xSql = xSql & "      , 天候 "
		xSql = xSql & "      , WK_数量累計.ﾒﾆｭｰ部門CD "
		xSql = xSql & "      , WK_数量累計.ﾒﾆｭｰCD "
		xSql = xSql & "      , WK_数量累計.ﾒﾆｭｰ名称 "
		xSql = xSql & "      , WK_数量累計.数量 "
		xSql = xSql & "      , WK_数量累計.売価金額 "
		xSql = xSql & "      , WK_数量累計.原価金額 "
		xSql = xSql & "      , WK_数量累計.粗利 "
		xSql = xSql & "      , " & xCalcSuryoRank & " AS 数量ﾗﾝｸ "
		xSql = xSql & "      , " & xCalcArariRank & " AS 粗利ﾗﾝｸ "
		xSql = xSql & "      , WK_数量累計.RANKA "
		xSql = xSql & "      , WK_数量累計.RANKB "
		xSql = xSql & "      , WK_数量累計.対象期間F "
		xSql = xSql & "      , WK_数量累計.対象期間T "
		xSql = xSql & "      , CASE WHEN " & xCalcSuryoRank & "<=RANKA AND " & xCalcArariRank & "<=RANKA THEN 'A'"
		xSql = xSql & "             WHEN " & xCalcSuryoRank & "> RANKB AND " & xCalcArariRank & "<=RANKA THEN 'B'"
		xSql = xSql & "             WHEN " & xCalcSuryoRank & "<=RANKA AND " & xCalcArariRank & "> RANKB THEN 'C'"
		xSql = xSql & "             WHEN " & xCalcSuryoRank & "> RANKB AND " & xCalcArariRank & "> RANKB THEN 'D'"
		xSql = xSql & "             ELSE '' END AS ABCDﾗﾝｸ"
		xSql = xSql & "      , ROW_NUMBER() OVER(ORDER BY WK_数量累計.企業CD "
		xSql = xSql & "                                 , WK_数量累計.店舗CD "
		xSql = xSql & "                                 , WK_数量累計.ﾒﾆｭｰCD "
		xSql = xSql & "                                 , WK_数量累計.ﾒﾆｭｰ名称 "
		xSql = xSql & "                                 , WK_数量累計.ﾒﾆｭｰ部門CD) AS 順位 "
		xSql = xSql & "      , WK_数量累計.地区業態CD "
		xSql = xSql & "      , WK_数量累計.地区業態名称 "
		'FROM
		xSql = xSql & " FROM "
		xSql = xSql & " (SELECT SVA_ABC分析.SESSIONID"
		xSql = xSql & "       , SVA_ABC分析.作成日時 "
		xSql = xSql & "       , SVA_ABC分析.企業CD "
		xSql = xSql & "       , SVA_ABC分析.企業CDL "
		xSql = xSql & "       , SVA_ABC分析.企業名称L "
		xSql = xSql & "       , SVA_ABC分析.企業名称R "
		xSql = xSql & "       , SVA_ABC分析.店舗CD "
		xSql = xSql & "       , SVA_ABC分析.店舗名称 "
		xSql = xSql & "       , SVA_ABC分析.地区業態CD "
		xSql = xSql & "       , SVA_ABC分析.地区業態名称 "
		xSql = xSql & "       , SVA_ABC分析.天候 "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "       , SVA_ABC分析.数量 "
		xSql = xSql & "       , SVA_ABC分析.合計数量 "
		xSql = xSql & "       , SVA_ABC分析.粗利 "
		xSql = xSql & "       , SVA_ABC分析.合計粗利 "
		xSql = xSql & "       , SVA_ABC分析.売価金額 "
		xSql = xSql & "       , SVA_ABC分析.原価金額 "
'		xSql = xSql & "       , SUM(IsNull(TBL_数量構成比.数量,0)) 数量累計 "	'自分自身の数量が累計に加算されていない修正 Rev 13.1.18
		xSql = xSql & "       , SVA_ABC分析.数量 + SUM(IsNull(TBL_数量構成比.数量,0)) 数量累計 "
		xSql = xSql & "       , SVA_ABC分析.RANKA "
		xSql = xSql & "       , SVA_ABC分析.RANKB "
		xSql = xSql & "       , SVA_ABC分析.対象期間F "
		xSql = xSql & "       , SVA_ABC分析.対象期間T "
		xSql = xSql & "    FROM SVA_ABC分析 "
		'数量累計(サブクエリ)
		xSql = xSql & "    LEFT JOIN" 
		xSql = xSql & "         (SELECT 企業CD "
		xSql = xSql & "               , 店舗CD "
		xSql = xSql & "               , 店舗名称 "
		xSql = xSql & "               , 地区業態CD "
		xSql = xSql & "               , 地区業態名称 "
		xSql = xSql & "               , 数量 "
		xSql = xSql & "               , 粗利 "
		xSql = xSql & "               , ﾒﾆｭｰ部門CD "
		xSql = xSql & "               , ﾒﾆｭｰCD "
		xSql = xSql & "               , ﾒﾆｭｰ名称 "
		xSql = xSql & "            FROM SVA_ABC分析 "
		xSql = xSql & "           WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "             AND 作成日時  = '" & apstrSystemDate & "'"
		xSql = xSql & "             AND 企業CD = " & xTaisyoKigyo(0,xIdx)
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			xSql = xSql & "         AND 地区業態CD = " & xTaisyoKigyo(1,xIdx)
		Else
			xSql = xSql & "         AND 店舗CD = " & xTaisyoKigyo(1,xIdx)
		End If
		xSql = xSql & "         ) TBL_数量構成比 "
		xSql = xSql & "      ON SVA_ABC分析.企業CD = TBL_数量構成比.企業CD "
		xSql = xSql & "     AND SVA_ABC分析.店舗CD = TBL_数量構成比.店舗CD "
		xSql = xSql & "     AND SVA_ABC分析.地区業態CD = TBL_数量構成比.地区業態CD "
		xSql = xSql & "     AND ( SVA_ABC分析.数量 < TBL_数量構成比.数量 "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析.数量 = TBL_数量構成比.数量 AND SVA_ABC分析.粗利 < TBL_数量構成比.粗利 ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析.数量 = TBL_数量構成比.数量 AND SVA_ABC分析.粗利 = TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD > TBL_数量構成比.ﾒﾆｭｰ部門CD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析.数量 = TBL_数量構成比.数量 AND SVA_ABC分析.粗利 = TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_数量構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD > TBL_数量構成比.ﾒﾆｭｰCD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析.数量 = TBL_数量構成比.数量 AND SVA_ABC分析.粗利 = TBL_数量構成比.粗利 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_数量構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_数量構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 > TBL_数量構成比.ﾒﾆｭｰ名称 ) "
		xSql = xSql & "         ) "
		xSql = xSql & "   WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "     AND 作成日時  = '" & apstrSystemDate & "'"
		xSql = xSql & "     AND SVA_ABC分析.企業CD = " & xTaisyoKigyo(0,xIdx)
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			xSql = xSql & " AND SVA_ABC分析.地区業態CD = " & xTaisyoKigyo(1,xIdx)
		Else
			xSql = xSql & " AND SVA_ABC分析.店舗CD = " & xTaisyoKigyo(1,xIdx)
		End If
		xSql = xSql & "   GROUP BY SVA_ABC分析.SESSIONID"
		xSql = xSql & "          , SVA_ABC分析.作成日時 "
		xSql = xSql & "          , SVA_ABC分析.企業CD "
		xSql = xSql & "          , SVA_ABC分析.企業CDL "
		xSql = xSql & "          , SVA_ABC分析.企業名称L "
		xSql = xSql & "          , SVA_ABC分析.企業名称R "
		xSql = xSql & "          , SVA_ABC分析.店舗CD "
		xSql = xSql & "          , SVA_ABC分析.店舗名称 "
		xSql = xSql & "          , SVA_ABC分析.地区業態CD "
		xSql = xSql & "          , SVA_ABC分析.地区業態名称 "
		xSql = xSql & "          , SVA_ABC分析.天候 "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "          , SVA_ABC分析.数量 "
		xSql = xSql & "          , SVA_ABC分析.合計数量 "
		xSql = xSql & "          , SVA_ABC分析.粗利 "
		xSql = xSql & "          , SVA_ABC分析.合計粗利 "
		xSql = xSql & "          , SVA_ABC分析.売価金額 "
		xSql = xSql & "          , SVA_ABC分析.原価金額 "
		xSql = xSql & "          , SVA_ABC分析.RANKA "
		xSql = xSql & "          , SVA_ABC分析.RANKB "
		xSql = xSql & "          , SVA_ABC分析.対象期間F "
		xSql = xSql & "          , SVA_ABC分析.対象期間T "
		xSql = xSql & " ) WK_数量累計 "
		'粗利構成比(サブクエリ)
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & " (SELECT SVA_ABC分析.SESSIONID"
		xSql = xSql & "       , SVA_ABC分析.作成日時 "
		xSql = xSql & "       , SVA_ABC分析.企業CD "
		xSql = xSql & "       , SVA_ABC分析.店舗CD "
		xSql = xSql & "       , SVA_ABC分析.地区業態CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "       , SVA_ABC分析.粗利 + SUM(IsNull(TBL_粗利構成比.粗利,0)) 粗利累計 "	'自分自身の粗利が累計に加算されていない修正 Rev 13.1.18
		xSql = xSql & "    FROM SVA_ABC分析 "
		xSql = xSql & "    LEFT JOIN" 
		xSql = xSql & "       (SELECT 企業CD "
		xSql = xSql & "             , 店舗CD "
		xSql = xSql & "             , 地区業態CD "
		xSql = xSql & "             , ﾒﾆｭｰ部門CD "
		xSql = xSql & "             , ﾒﾆｭｰCD,ﾒﾆｭｰ名称 "
		xSql = xSql & "             , 数量 "
		xSql = xSql & "             , 粗利 "
		xSql = xSql & "          FROM SVA_ABC分析 "
		xSql = xSql & "         WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "           AND 作成日時  = '" & apstrSystemDate & "'"
		xSql = xSql & "           AND 企業CD = " & xTaisyoKigyo(0,xIdx)
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			xSql = xSql & "       AND 地区業態CD = " & xTaisyoKigyo(1,xIdx)
		Else
			xSql = xSql & "       AND 店舗CD = " & xTaisyoKigyo(1,xIdx)
		End If
		xSql = xSql & "       ) TBL_粗利構成比 "
		xSql = xSql & "    ON SVA_ABC分析.企業CD = TBL_粗利構成比.企業CD "
		xSql = xSql & "   AND SVA_ABC分析.店舗CD = TBL_粗利構成比.店舗CD "
		xSql = xSql & "   AND SVA_ABC分析.地区業態CD = TBL_粗利構成比.地区業態CD "
		xSql = xSql & "   AND (SVA_ABC分析.粗利 < TBL_粗利構成比.粗利 "
		xSql = xSql & "        OR "
		xSql = xSql & "        (SVA_ABC分析.粗利 = TBL_粗利構成比.粗利 AND SVA_ABC分析.数量 < TBL_粗利構成比.数量 ) "
		xSql = xSql & "        OR "
		xSql = xSql & "        (SVA_ABC分析.粗利 = TBL_粗利構成比.粗利 AND SVA_ABC分析.数量 = TBL_粗利構成比.数量 AND SVA_ABC分析.ﾒﾆｭｰ部門CD > TBL_粗利構成比.ﾒﾆｭｰ部門CD ) "
		xSql = xSql & "        OR "
		xSql = xSql & "        (SVA_ABC分析.粗利 = TBL_粗利構成比.粗利 AND SVA_ABC分析.数量 = TBL_粗利構成比.数量 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_粗利構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD > TBL_粗利構成比.ﾒﾆｭｰCD ) "
		xSql = xSql & "        OR "
		xSql = xSql & "        (SVA_ABC分析.粗利 = TBL_粗利構成比.粗利 AND SVA_ABC分析.数量 = TBL_粗利構成比.数量 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_粗利構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_粗利構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 > TBL_粗利構成比.ﾒﾆｭｰ名称 ) "
		xSql = xSql & "       ) "
		xSql = xSql & "   WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "     AND 作成日時  = '" & apstrSystemDate & "'"
		xSql = xSql & "     AND SVA_ABC分析.企業CD = " & xTaisyoKigyo(0,xIdx)
		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			xSql = xSql & " AND SVA_ABC分析.地区業態CD = " & xTaisyoKigyo(1,xIdx)
		Else
			xSql = xSql & " AND SVA_ABC分析.店舗CD = " & xTaisyoKigyo(1,xIdx)
		End If
		xSql = xSql & "   GROUP BY SVA_ABC分析.SESSIONID"
		xSql = xSql & "          , SVA_ABC分析.作成日時 "
		xSql = xSql & "          , SVA_ABC分析.企業CD "
		xSql = xSql & "          , SVA_ABC分析.店舗CD "
		xSql = xSql & "          , SVA_ABC分析.地区業態CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "          , SVA_ABC分析.粗利 "
		xSql = xSql & " ) WK_粗利累計 "
		xSql = xSql & "    ON WK_数量累計.SESSIONID  = WK_粗利累計.SESSIONID "
		xSql = xSql & "   AND WK_数量累計.作成日時   = WK_粗利累計.作成日時 "
		xSql = xSql & "   AND WK_数量累計.企業CD     = WK_粗利累計.企業CD "
		xSql = xSql & "   AND WK_数量累計.店舗CD     = WK_粗利累計.店舗CD "
		xSql = xSql & "   AND WK_数量累計.ﾒﾆｭｰ部門CD = WK_粗利累計.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND WK_数量累計.ﾒﾆｭｰCD     = WK_粗利累計.ﾒﾆｭｰCD "
		xSql = xSql & "   AND WK_数量累計.ﾒﾆｭｰ名称   = WK_粗利累計.ﾒﾆｭｰ名称 "
		xSql = xSql & "   AND WK_数量累計.地区業態CD = WK_粗利累計.地区業態CD "

		xTemp=0
		objconn.execute xSql,xTemp
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afCreateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(99)
			Exit Function
		End If
	Next
	
	afCreateABCD = True
	
End Function
%>

<%
Function afUpdateABCD()
'************************************************************************
'*  関数名　　: Function afUpdateABCD() 
'*  機能概要　: ABCD用WKTBL更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*            : Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加＆レスポンス改善 by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xIdx
Dim xTemp
Dim xTempData()
Dim xKoumoku
Dim xOrderBy

On Error Resume Next

	afUpdateABCD = False


	If CLng(apintSort)=1 Then
		xOrderBy = "ORDER BY 企業CD, FC企業CD, 店舗CD, ABCDﾗﾝｸ, 粗利 DESC, 数量 DESC"
	Else
		xOrderBy = "ORDER BY 企業CD, FC企業CD, 店舗CD, ABCDﾗﾝｸ DESC, 粗利, 数量"
	End If

	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		xKoumoku = "FC企業CD"
	Else
		xKoumoku = "店舗CD"
	End If

	xSql = " SELECT SESSIONID "
	xSql = xSql & ",作成日時 "
	xSql = xSql & ",企業CD "
	xSql = xSql & "," & xKoumoku
	xSql = xSql & "  FROM SVA_ABCD分析2"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSystemDate & "'"
	xSql = xSql & "   AND ABCDﾗﾝｸ <> '' "		'ABCD分析対象データのみ抽出
	xSql = xSql & " GROUP BY SESSIONID "
	xSql = xSql & "        , 作成日時 "
	xSql = xSql & "        , 企業CD "
	xSql = xSql & "        ," & xKoumoku
	xSql = xSql & " ORDER BY 企業CD "
	xSql = xSql & "        ," & xKoumoku
	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afUpdateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
	End select


	'企業・店舗(FC企業CD)ごとに順位をつける
	For xIdx = 0 To xCnt-1

		'順位を更新
		xSql = "UPDATE SVA_ABCD分析2 SET "
		xSql = xSql & " 順位 = WK_順位.順位 "
		xSql = xSql & "  FROM ( SELECT SESSIONID "
		xSql = xSql & "              , 作成日時 "
		xSql = xSql & "              , 企業CD "
		xSql = xSql & "              , 店舗CD "
		xSql = xSql & "              , ﾒﾆｭｰCD "
		xSql = xSql & "              , ﾒﾆｭｰ名称 "
		xSql = xSql & "              , ﾒﾆｭｰ部門CD "
		xSql = xSql & "              , FC企業CD "
		xSql = xSql & "              , ROW_NUMBER() OVER( " & xOrderBy & " ) AS 順位 "
		xSql = xSql & "           FROM SVA_ABCD分析2 "
		xSql = xSql & "          WHERE SESSIONID  = '" & apstrSessionID & "'"
		xSql = xSql & "            AND 作成日時   = '" & apstrSystemDate & "'"
		xSql = xSql & "            AND 企業CD     = " & xTempData(2,xIdx)
		xSql = xSql & "            AND " & xKoumoku & " = " & xTempData(3,xIdx)
		xSql = xSql & "            AND ABCDﾗﾝｸ <> '' "		'ABCD分析対象データのみ抽出
		xSql = xSql & "       ) WK_順位 "
		xSql = xSql & " WHERE SVA_ABCD分析2.SESSIONID  = WK_順位.SESSIONID "
		xSql = xSql & "   AND SVA_ABCD分析2.作成日時   = WK_順位.作成日時 "
		xSql = xSql & "   AND SVA_ABCD分析2.企業CD     = WK_順位.企業CD "
		xSql = xSql & "   AND SVA_ABCD分析2.店舗CD     = WK_順位.店舗CD "
		xSql = xSql & "   AND SVA_ABCD分析2.ﾒﾆｭｰCD     = WK_順位.ﾒﾆｭｰCD "
		xSql = xSql & "   AND SVA_ABCD分析2.ﾒﾆｭｰ名称   = WK_順位.ﾒﾆｭｰ名称 "
		xSql = xSql & "   AND SVA_ABCD分析2.ﾒﾆｭｰ部門CD = WK_順位.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND SVA_ABCD分析2.FC企業CD   = WK_順位.FC企業CD "

		objConn.execute xSql,xTemp
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateABCD(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(99)
			Exit Function
		End If

		If xTemp < 1 Then
			Call csOutputLogTxt(0, "afUpdateABCD(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",apstrPGID)
			Call asErrorHTML(99)
			Exit Function
		End If
	Next

	afUpdateABCD = True

End Function
%>

<%
Function afGetWkItem_ABCWork()
'************************************************************************
'*  関数名　　: Function afGetWkItem_ABCWork()
'*  機能概要　: SVA_ABC分析の項目を取得
'*  引数　　　: 無し
'*  戻り値　　: SVA_ABC分析の項目
'*  備考　　　:
'*  更新履歴　: Rev 13.1.24 新規作成 by 神田
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",地区業態CD"
	xSql = xSql & ",地区業態名称"
	xSql = xSql & ",天候"
	xSql = xSql & ",ﾒﾆｭｰ部門CD"
	xSql = xSql & ",ﾒﾆｭｰ部門名称"
	xSql = xSql & ",ﾒﾆｭｰ部門KEY"
	xSql = xSql & ",ﾒﾆｭｰCD"
	xSql = xSql & ",ﾒﾆｭｰ名称"
	xSql = xSql & ",数量"
	xSql = xSql & ",売価金額"
	xSql = xSql & ",原価金額"
	xSql = xSql & ",粗利"
	xSql = xSql & ",合計数量"
	xSql = xSql & ",合計金額"
	xSql = xSql & ",合計原価"
	xSql = xSql & ",合計粗利"
	xSql = xSql & ",総合計数量"
	xSql = xSql & ",総合計金額"
	xSql = xSql & ",総合計原価"
	xSql = xSql & ",総合計粗利"
	xSql = xSql & ",RANKA"
	xSql = xSql & ",RANKB"
	xSql = xSql & ",対象期間F"
	xSql = xSql & ",対象期間T"
	xSql = xSql & ",売価"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価率"
	xSql = xSql & ",構成比"
	xSql = xSql & ",累計比"
	xSql = xSql & ",ランク"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",順位"

	afGetWkItem_ABCWork = xSql

End Function
%>

<%
Function afGetWkItem_ABCDWork()
'************************************************************************
'*  関数名　　: Function afGetWkItem_ABCDWork()
'*  機能概要　: SVA_ABCD分析2の項目を取得
'*  引数　　　: 無し
'*  戻り値　　: SVA_ABCD分析2の項目
'*  備考　　　:
'*  更新履歴　: Rev 13.1.24 新規作成 by 神田
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & " SESSIONID "
	xSql = xSql & ",作成日時 "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",企業CDL "
	xSql = xSql & ",企業名称L "
	xSql = xSql & ",企業名称R "
	xSql = xSql & ",店舗CD "
	xSql = xSql & ",店舗名称 "
	xSql = xSql & ",天候 "
	xSql = xSql & ",ﾒﾆｭｰ部門CD "
	xSql = xSql & ",ﾒﾆｭｰCD "
	xSql = xSql & ",ﾒﾆｭｰ名称 "
	xSql = xSql & ",数量 "
	xSql = xSql & ",売価金額 "
	xSql = xSql & ",原価金額 "
	xSql = xSql & ",粗利 "
	xSql = xSql & ",数量ﾗﾝｸ "
	xSql = xSql & ",粗利ﾗﾝｸ "
	xSql = xSql & ",RANKA "
	xSql = xSql & ",RANKB "
	xSql = xSql & ",対象期間F "
	xSql = xSql & ",対象期間T "
	xSql = xSql & ",ABCDﾗﾝｸ "
	xSql = xSql & ",順位 "
	xSql = xSql & ",FC企業CD "
	xSql = xSql & ",FC企業名称 "

	afGetWkItem_ABCDWork = xSql

End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiData() 
'*  機能概要　: 帳票表示用ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************

	afGetMeisaiData = False
	
	'帳票データ抽出用SQL
	apstrSql = ""
	apstrSql = apstrSql & "SELECT SVA_ABCD分析2.*"
	apstrSql = apstrSql & ",'" & apstrHeader & "'  AS 対象期間"
	apstrSql = apstrSql & ","  & apintSort & "     AS ｿｰﾄ"
	'改ページキー
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		apstrSql = apstrSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
		apstrSql = apstrSql & " + RIGHT('0000' + CONVERT(Varchar,FC企業CD), 8)"
		apstrSql = apstrSql & " AS 改ページキー"
	Else
		apstrSql = apstrSql & ",CASE WHEN 企業CD=99999999 AND 店舗CD=99999 THEN '99999999999999' "
		apstrSql = apstrSql & " ELSE "
		apstrSql = apstrSql & "      RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
		apstrSql = apstrSql & "    + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)"
		apstrSql = apstrSql & " END  AS 改ページキー"
	End If
	'FROM
	apstrSql = apstrSql & "  FROM SVA_ABCD分析2 WITH (NOLOCK) "
	apstrSql = apstrSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	'Wk作成時はｼｽﾃﾑ日付、Wk未作成時はﾊﾟﾗﾒｰﾀのWk作成日付を条件とする
	If CStr(apintWkCreate) = "1" Then
		apstrSql = apstrSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	Else
		apstrSql = apstrSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If
	If CLng(apintSyuturyoku) = 1 Then
		If CStr(apstrFcChokuei) = "1" Then
		'直営/FC別で出力
			If CStr(apstrSelectTenpoCd) <> "" And CStr(apintAddTenpoCd) = "1" Then
				apstrSql = apstrSql & " AND FC企業CD = " & apstrSelectTenpoCd
			End If
		Else
		'総合計時は、企業+店舗CDALL9の13桁でデータを抽出する
			apstrSql = apstrSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR, 店舗CD),5)) = " & P_CON_TOTALSUM_CD & " "
		End If
	Else
		'店舗ｺｰﾄﾞを抽出条件に含めるか
		If CStr(apintAddTenpoCd) = "1" Then
			apstrSql = apstrSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR, 店舗CD),5)) = " & apstrSelectTenpoCd & " "
		End If
	End If
	apstrSql = apstrSql & " AND ABCDﾗﾝｸ <> ''"
	If apSelRank<>"NOSELECT" Then
		apstrSql = apstrSql & " AND ABCDﾗﾝｸ ='" & apSelRank & "'"
	End If
	'ORDER句
	apstrSql = apstrSql & " ORDER BY "
	Select Case CLng(apintFcKbn)
	Case "2", "3"
		'ｻﾞｰ・SVR時、自企業を先に表示する
		apstrSql = apstrSql & " CASE WHEN 企業CD = " & apstrKigyoCd & " THEN 0 ELSE 企業CD END "
	Case Else
		'上記以外は企業CD順
		apstrSql = apstrSql & " 企業CD "
	End Select
	
	If CLng(apintSort)=1 Then
		'昇順
		apstrSql = apstrSql & " , FC企業CD, 店舗CD, ABCDﾗﾝｸ, 粗利 DESC, 数量 DESC"
	Else
		'降順
		apstrSql = apstrSql & " , FC企業CD, 店舗CD, ABCDﾗﾝｸ DESC, 粗利, 数量"
	End If
	If CStr(apintDispMode) = P_CON_MEISAI Then
		'明細表示用データ取得
		Select Case cfMkArraySearchData(apstrSql,xCnt,apstrMeisaiData,false)
			Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
				'1件でもINSERT対象がある場合、赤枠を表示する
				If Not(apDataFlg) Then
					apintHeaderDisp = 0
				Else
					apintHeaderDisp = 1
				End If
				'検索条件部分を表示する(総合計時以外)
				If CLng(apintSyuturyoku) <> 1 Then
					'本部・店舗ログイン時、赤枠表示は入力系リンクのあるときのみ
					If CLng(apintFcKbn) = 0 Then
						'リンク表示対象外の場合、検索部を表示しない(総合計選択時除く)
						If apstrLinkURL <> "" or apstrSelectTenpoCd = P_CON_TOTALSUM_CD Then
							apintHeaderDisp = 1
						End If
					End If
				End If

				If (apstrSelectTenpoCd = P_CON_TOTALSUM_CD Or CStr(apstrSelectTenpoCd) = CStr(P_CON_FC_ALL)) _
				   And apintErrorCd <> 0 Then
				'総合計 or FC店計を選択時、かつ対象期間/ﾗﾝｸﾁｪｯｸｴﾗｰで総合計が出力されていない場合
					Call asErrorHTML(apintErrorCd)
				Else
					'総合計以外の場合
					Call asErrorHTML(SQL_DATA_NONE)
				End If

				Exit Function
			Case SQL_NG
			'Dbエラー時処理
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPGID)
				Exit Function
		End Select
	Else
		'帳票データの存在チェック
		Select Case csIsReportDataExist(apstrSql, False)
			Case SQL_NG
				'SQLエラー
				apintError = 99
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPGID)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				apintError = SQL_DATA_NONE
				Call asErrorHTML(SQL_DATA_NONE)
				Exit Function
		End Select
	End If
	
	afGetMeisaiData = True

End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/21 Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar170.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'各設定値をSVF側に渡す
	xobjSvf.AddItemAssign "FC直営CD", CStr(P_CON_FC_CHOKUEI)
	xobjSvf.AddItemAssign "FC設定なしCD", CStr(P_CON_FC_NONE)
	xobjSvf.AddItemAssign "FC店計CD", CStr(P_CON_FC_ALL)
	xobjSvf.AddItemAssign "FC非表示CD", CStr(P_CON_FC_DEFAULT)

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSystemDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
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
			SubPdfWin = window.open('../tar170/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
			// Wk作成無し時、詳細分析ボタンを表示
			if(<%=cstr(apintWkCreate)%> == "0"){
				asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			}
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
End Function
%>


<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細のセレクトボックス内容を取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時：true / 失敗時：False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xTblNm
Dim xKiten
Dim xSelKigyo

	afGetTenpoData = false
	
	xKiten    = Request("kitenbi")
	xSelKigyo = Request("selKigyoList")

	'総合計のみ 選択時は、ｾﾚｸﾄﾎﾞｯｸｽ内容は「総合計」のみ
	If CLng(apintSyuturyoku) = 1 And CStr(apstrFcChokuei) <> "1" Then
		Redim apstrSelTenpoData(3,0)
		apstrSelTenpoData(0,0) = "99999"
		apstrSelTenpoData(1,0) = "★総合計★"
		apstrSelTenpoData(2,0) = "99999999"
		apMeisaiKigyoCd        = "99999999"
		apMeisaiTenpoCd        = "99999"
		apstrSelectTenpoCd     = apMeisaiKigyoCd & apMeisaiTenpoCd
		
		'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業名設定(企業未選択時は空文字設定)
		If (CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2) Then
			If xSelKigyo = "0" Then
				apstrDispKigyoNm = ""
			Else
				If Not(afGetKigyoNm(Right("00000000" & xSelKigyo, 8))) Then
					Exit Function
				End If
			End If
		End If
		
		afGetTenpoData = True
		Exit Function
	End If


	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If CStr(apintTenpoKbn) <> "1" Then
		'企業CD8桁0埋め + 店舗CD5桁0埋め
		apMeisaiKigyoCd = Right("00000000" & apstrKigyoCd, 8)
		apMeisaiTenpoCd = Right("00000" & apstrTenpoCd, 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
	Else

		If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		'出力区分:直営/FC別 And 出力内容:合計のみ
		'★★直営/FCリストを取得★★

			xSql = ""
			xSql = xSql & " SELECT SVA_ABCD分析2.FC企業CD "
			xSql = xSql & "      , SVA_ABCD分析2.FC企業名称 "
			xSql = xSql & "      , SVA_ABCD分析2.企業CD "
			xSql = xSql & "   FROM SVA_ABCD分析2 " 
			xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
			'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
			If CStr(apintWkCreate) = "1" Then
				xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
			Else
				xSql = xSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
			End If
			xSql = xSql & "  GROUP BY "
			xSql = xSql & "           SVA_ABCD分析2.FC企業CD "
			xSql = xSql & "         , SVA_ABCD分析2.FC企業名称 "
			xSql = xSql & "         , SVA_ABCD分析2.企業CD "
			xSql = xSql & "  UNION "
			'　　　　　　　FC店計
			xSql = xSql & " SELECT " & P_CON_FC_ALL & " AS FC企業CD "
			xSql = xSql & "      , 'ＦＣ店計' AS FC企業名称 "
			xSql = xSql & "      , 99999999 AS 企業CD "
			xSql = xSql & "   FROM SVA_ABCD分析2 " 
			xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
			'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
			If CStr(apintWkCreate) = "1" Then
				xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
			Else
				xSql = xSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
			End If
			xSql = xSql & "   AND FC企業CD <> 0 "
			xSql = xSql & " ORDER BY "
			xSql = xSql & "          SVA_ABCD分析2.FC企業CD "

		Else
		'★★店舗リストを取得★★

			'店舗名称の取得ﾃｰﾌﾞﾙを設定
			Select Case CLng(apintFcKbn)
				Case 0 '本部・店舗
					xTblNm = "MT_店舗選択表示"
				Case 1 'ｼﾞｰ
					xTblNm = "MT_店舗選択表示_See"
				Case 2 'ｻﾞｰ
					xTblNm = "MT_店舗選択表示_Sor"
				Case 3 'SVR
					xTblNm = "MT_店舗選択表示_Svr"
			End Select
			'SQL作成(閉店対応版)
			xSql = "  SELECT WK_TBL.店舗CD "
			xSql = xSql & ", CASE WHEN WK_TBL.企業CD = 99999999 Then '★総合計★' ELSE M_店舗.表示名称 END AS 店舗名称 "
			xSql = xSql & ", WK_TBL.企業CD "
			xSql = xSql & ", WK_TBL.FC企業CD "
			xSql = xSql & " FROM ( "
			xSql = xSql & "      SELECT SVA_ABCD分析2.店舗CD "
			xSql = xSql & "           , SVA_ABCD分析2.企業CD "
			xSql = xSql & "           , SVA_ABCD分析2.FC企業CD "
			xSql = xSql & "        FROM SVA_ABCD分析2 " 
			xSql = xSql & "       WHERE SESSIONID = '" & Session.SessionID & "'"
			'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
			If CStr(apintWkCreate) = "1" Then
				xSql = xSql & "     AND 作成日時 = '" & apstrSystemDate & "'"
			Else
				xSql = xSql & "     AND 作成日時 = '" & apstrSelectSysDate & "'"
			End If
			xSql = xSql & "   GROUP BY "
			xSql = xSql & "            SVA_ABCD分析2.店舗CD "
			xSql = xSql & "          , SVA_ABCD分析2.企業CD "
			xSql = xSql & "          , SVA_ABCD分析2.FC企業CD "
			If CStr(apstrFcChokuei) <> "1" Then
			'出力区分:店舗別の場合
				'実績なし店舗データを取得
				xSql = xSql & "      UNION "
				xSql = xSql & "     SELECT M_店舗.店舗CD "
				xSql = xSql & "          , M_店舗.企業CD "
				If CStr(apstrFcChokuei) = "1" Then
					xSql = xSql & "      , " & apstrCommonFcSql & " AS FC企業CD "
				Else
					xSql = xSql & "      , " & P_CON_FC_DEFAULT & " AS FC企業CD "
				End If
				xSql = xSql & "       FROM M_店舗 "
				xSql = xSql & "      INNER JOIN ( "
				xSql = xSql &                     cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrTenpoData)
				xSql = xSql & "                 ) WK_店舗選択 "
				xSql = xSql & "         ON WK_店舗選択.企業CD = M_店舗.企業CD "
				xSql = xSql & "        AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
				'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
				If apintSyuturyoku <> 0 Then
					xSql = xSql & "  UNION "
					xSql = xSql & " SELECT 99999 AS 店舗CD "
					xSql = xSql & "      , 99999999 AS 企業CD "
					If CStr(apstrFcChokuei) = "1" Then
						xSql = xSql & "  , " & apstrCommonFcSql & " AS FC企業CD "
					Else
						xSql = xSql & "  , " & P_CON_FC_DEFAULT & " AS FC企業CD "
					End If
				End If
			End If
			xSql = xSql & "      ) WK_TBL "
			'名称取得用JOIN
			xSql = xSql & " LEFT JOIN " & xTblNm & " M_店舗 "
			xSql = xSql & "   ON M_店舗.表示企業CD = WK_TBL.企業CD "
			xSql = xSql & "  AND M_店舗.表示店舗CD = WK_TBL.店舗CD "
			xSql = xSql & "  AND M_店舗.ﾛｸﾞｵﾝ企業CD = " & apstrKigyoCd
			'SVR時は、ﾛｸﾞｵﾝﾕｰｻﾞIDも条件に含む
			If CLng(apintFcKbn) = 3 Then
				xSql = xSql & " AND M_店舗.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
			End If
			'ORDER BY
			xSql = xSql & " ORDER BY "
			Select Case CLng(apintFcKbn)
			Case "2", "3"
				'ｻﾞｰ・SVR時、自企業を先に表示する
				xSql = xSql & " CASE WHEN 企業CD = " & apstrKigyoCd & " Then 0 ELSE 企業CD END, FC企業CD, 店舗CD"
			Case Else
				'上記以外は企業CD順
				xSql = xSql & " 企業CD, FC企業CD, 店舗CD"
			End Select
		End If

		'SQL実行
		xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,false)
		Select case xResult
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
				asErrorHTML(SQL_NG)
				Exit Function
			Case SQL_DATA_NONE
				asErrorHTML(SQL_DATA_NONE)
				Exit Function
		End Select
	
		If CStr(apstrSelectTenpoCd) = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			apMeisaiKigyoCd = Right("00000000" & apstrSelTenpoData(2,0), 8)
			apMeisaiTenpoCd = Right("00000" & apstrSelTenpoData(0,0), 5)
			apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
			If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			'出力区分:直営/FC別 And 出力内容:合計のみ
				apMeisaiKigyoCd = Right("00000000" & apstrSelTenpoData(2,0), 8)
				apMeisaiTenpoCd = CStr(apstrSelTenpoData(0,0))
				apstrSelectTenpoCd = apMeisaiTenpoCd
			End If
		End If
	
		'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得(総合計の場合以外)
		If (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then
			If apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
				If Not(afGetKigyoNm(left(apstrSelectTenpoCd, 8))) Then
					Exit Function
				End If
			Else
				If Request("selKigyoList") = "0" Then
					apstrDispKigyoNm = ""
				Else
					If Not(afGetKigyoNm(Right("00000000" & xSelKigyo, 8))) Then
						Exit Function
					End If
				End If
			End If
		End If
	End If
	
	afGetTenpoData = True

End Function
%>

<%
Function afGetTenpoIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoIndex()
'*  機能概要　: 直営FC別 選択時、紐づく店舗のINDEXを取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時: true / 失敗時:false
'*  備考　　　: 詳細分析ボタン押下時に渡す店舗CDとして、値を取得
'*  更新履歴　: Rev 13.1.24 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTblNm
Dim xIdx
Dim xKiten
Dim xSelKigyo
	
	afGetTenpoIndex = False
	
	xKiten = Request("kitenbi")
	If Request("selKigyoList") <> "0" Then
		xSelKigyo = Request("selKigyoList")
	Else
		xSelKigyo = "0"
	End If

	'店舗名称の取得ﾃｰﾌﾞﾙを設定
	Select Case CLng(apintFcKbn)
		Case 0 '本部・店舗
			xTblNm = "MT_店舗選択表示"
		Case 1 'ｼﾞｰ
			xTblNm = "MT_店舗選択表示_See"
		Case 2 'ｻﾞｰ
			xTblNm = "MT_店舗選択表示_Sor"
		Case 3 'SVR
			xTblNm = "MT_店舗選択表示_Svr"
	End Select

	'業態CD ⇒ M_店舗 ⇒ MT_店舗選択
	xSql = ""
	xSql = xSql & " SELECT 表示順 FROM " & xTblNm
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = " & xTblNm & ".表示企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = " & xTblNm & ".表示店舗CD "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql &                cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrTenpoData)
	xSql = xSql &            " ) WK_店舗選択 "
	xSql = xSql & "    ON WK_店舗選択.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	If apstrSelFcMeisai <> "" Then
		xSql = xSql & " WHERE " & apstrCommonFcSql & " IN (" & apstrSelFcMeisai & ") "
	End If
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetTenpoIndex(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'取得したデータをカンマ区切りで変数に格納
	apstrTenpoIndex = ""
	For xIdx = 0 To Ubound(xData, 2)
		If xIdx = 0 Then
			apstrTenpoIndex = apstrTenpoIndex & xData(0, xIdx)
		Else
			apstrTenpoIndex = apstrTenpoIndex & "," & xData(0, xIdx)
		End If
	Next

	
	afGetTenpoIndex = True

End Function
%>

<%
Function afGetDummyTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetDummyTenpoCd()
'*  機能概要　: 店舗CD取得(直営/FC AND 合計のみ時)
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 13.1.24 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetDummyTenpoCd = False

	xSql = "SELECT M_店舗.店舗CD "
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql &                cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, CStr(Request("selKigyoList")), apstrTenpoData)
	xSql = xSql & "            ) WK_店舗選択 "
	xSql = xSql & "    ON WK_店舗選択.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	If CLng(apstrSelectTenpoCd) = P_CON_FC_ALL Then
		xSql = xSql & " WHERE " & apstrCommonFcSql & " <> 0 "
	Else
		xSql = xSql & " WHERE " & apstrCommonFcSql & " = " & apstrSelectTenpoCd
	End If
	xSql = xSql & " ORDER BY M_店舗.企業CD "
	xSql = xSql & "        , M_店舗.店舗CD "
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetDummyTenpoCd(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asErrorHTML(SQL_NG)	
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'取得データの1番目を店舗CDに設定する
	apstrDmyTenpoCd = xData(0,0)

	afGetDummyTenpoCd = True

End Function
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = false
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>

<%
Function afChkMeisaiDataExist()
'************************************************************************
'*  関数名　　: Sub asSetLinkURL() 
'*  機能概要　: 遷移先リンクURL設定
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************	
Dim xSql
Dim xData()
Dim xCnt
Dim xReult

	afChkMeisaiDataExist = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT TOP 1 SVA_ABCD分析2.企業CD"
	xSql = xSql & "  FROM SVA_ABCD分析2 WITH (NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	
	'Wk作成時はｼｽﾃﾑ日付、Wk未作成時はﾊﾟﾗﾒｰﾀのWk作成日付を条件とする
	If CStr(apintWkCreate) = "1" Then
		xSql = xSql & "   AND 作成日時 = '" & apstrSystemDate & "'"
	Else
		xSql = xSql & "   AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If
	
	xSql = xSql & " AND ABCDﾗﾝｸ <> ''"
	If apSelRank<>"NOSELECT" Then
		xSql = xSql & " AND ABCDﾗﾝｸ ='" & apSelRank & "'"
	End If
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,xData,false)	
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀなし
		apblDataExistFlg = False
	Case SQL_NG
		'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afChkMeisaiDataExist(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPGID)
		Exit Function
	End Select
	
	afChkMeisaiDataExist = True
End Function
%>

<%
Sub asSetLinkURL()
'************************************************************************
'*  関数名　　: Sub asSetLinkURL() 
'*  機能概要　: 遷移先リンクURL設定
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************	

	'リンクの表示制御
	apstrLinkURL = ""
	'"総合計" 選択時はリンクを表示しない。また、リンクの表示は本部・店舗ログイン時のみ
	if apintFcKbn = 0 then
		if apstrSelectTenpoCd <> P_CON_TOTALSUM_CD And CStr(apintSyuturyoku) <> "1" then
			if cstr(apintKikan) = "1" then
				'１）「売上ﾒﾆｭｰ別入力」 -- 対象期間="単日指定・日次"時に表示
				if CLng(apintJyoken) = 3 then 
					apstrLinkURL = P_CON_PAGE_TAF130
				end if
					
				'単日・月の場合は売上入力表示
				if CLng(apintJyoken) = 2 then
					apstrLinkURL = P_CON_PAGE_TAF100
				end if
			else
				'２）「売上入力」 -- 対象期間="範囲"時に表示
				if CLng(apintJyoken) = 2 then
					'対象期間=月度 -- 「売上入力」を表示
					apstrLinkURL = P_CON_PAGE_TAF100
				end if
					
				if CLng(apintJyoken) = 3 then
					'対象期間=日次 -- 
					'TOとFROMが同一日であれば、「売上ﾒﾆｭｰ別入力」を表示
					if apstrDateF = apstrDateT then
						apstrLinkURL = P_CON_PAGE_TAF130
					else
						'同一でない場合は「売上入力」を表示
						apstrLinkURL = P_CON_PAGE_TAF100
					end if
				end if
			end if
		end if
	end if

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If apstrLinkURL = P_CON_PAGE_TAF100 Then
		If Not cfCheckUseFunction_t("TAF100", False) Then
			apstrLinkURL = ""
		End if			
	ElseIf apstrLinkURL = P_CON_PAGE_TAF130 Then
		If Not cfCheckUseFunction_t("TAF130", False) Then
			apstrLinkURL = ""
		End if		
	End if

End Sub
%>

<%
Sub asMakeKensakuInfoHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: xErr: ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xBackBtnDisp
Dim xNextBtnDisp
Dim xBtnTblDisp
Dim xLinkTitle		'ﾘﾝｸ名(表示名)
Dim xDispLink		'ﾘﾝｸ表示有無
Dim xTitleSelect	'SelectBoxﾀｲﾄﾙ名
	
	'出力順表示設定
	If CLng(apintSort) = 1 Then
		xSort = "昇順"
	ElseIf CLng(apintSort) = 2 Then
		xSort = "降順"
	End If
	
	'次へ/前へボタン表示制御
	'初期化
	xBackBtnDisp = "visibility:hidden;"
	xNextBtnDisp = "visibility:hidden;"
	xBtnTblDisp  = "display:none;"

	If CStr(apintTenpoKbn) = "1" Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
			'出力区分:直営/FC別 And 出力内容:合計のみ
				xVal = apstrSelTenpoData(0,xIdx)
			Else
				xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
			End If
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then
				xSelectIdx = xIdx
			End If
		Next

		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xBackBtnDisp = "visibility:visible;"
		End If
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < ubound(apstrSelTenpoData, 2) Then
			xNextBtnDisp = "visibility:visible;"
		End If
	End If

	If xBackBtnDisp = "visibility:visible;" Or xNextBtnDisp = "visibility:visible;" Then
		xBtnTblDisp = "display:block;"
	End If

	'ﾘﾝｸ部表示制御設定
	If apstrLinkURL <> "" Then
		xDispLink = "display:block;"
	Else
		xDispLink = "display:none;"
	End If

	'表示ｷｬﾌﾟｼｮﾝ設定
	xLinkTitle = ""
	If apstrLinkURL = P_CON_PAGE_TAF130 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF130
	ElseIf apstrLinkURL = P_CON_PAGE_TAF100 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF100
	End If


	'PDF出力ﾎﾞﾀﾝ表示制御
	Dim xDispPDFTbl
	Dim xDispPDFAll
	Dim xDispPDF
	Dim xDispPDFTenpo
	
	xDispPDFTbl   = "display:none;"
	xDispPDFAll   = "display:none;"
	xDispPDF      = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'本部ﾛｸﾞｲﾝ時かつ、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示(対象ﾃﾞｰﾀが1件以上ある場合)
	If CLng(apintTenpoKbn) = 1 And apDataFlg = True And apblDataExistFlg = True Then
		If ubound(apstrSelTenpoData, 2) > 0 Then
			xDispPDFAll = "display:block;"
		End If
	End If

	'ｴﾗｰ発生時(検索データ無し)時も、ﾎﾞﾀﾝは表示しない
	If xErr <> SQL_DATA_NONE Then
		If CLng(apintTenpoKbn) = 1 Then 
			'本部ﾛｸﾞｲﾝ時は「選択店舗PDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'店舗ﾛｸﾞｲﾝ時は「店舗PDF」ﾎﾞﾀﾝ
			xDispPDFTenpo = "display:block;"
		End If
	End If
	
	If CLng(apintTenpoKbn) = 1 Then
		'本部ﾛｸﾞｲﾝ時
		If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" Then
			xDispPDFTbl = "display:block;"
		End If
	Else
		'店舗ﾛｸﾞｲﾝ時
		If xDispPDFTenpo = "display:block;" Then
			xDispPDFTbl = "display:block;"
		End If
	End If

	'全データ存在ﾌﾗｸﾞ
	Dim xDataExistFlg
	xDataExistFlg = 0
	If apDataFlg = True Then
		xDataExistFlg = 1
	End If
	
	'対象日ﾍｯﾀﾞ
	Dim xTaisyobi
	xTaisyobi = apstrMeisaiHeader
	
	'総合計で対象日またはﾗﾝｸのﾁｪｯｸｴﾗｰの場合、日付を表示しない
	If apstrSelectTenpoCd = P_CON_TOTALSUM_CD And apintErrorCd <> 0 Then
		xTaisyobi = ""
	End If

	'SelectBoxﾀｲﾄﾙ名
	xTitleSelect = "店舗名"
	If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
		xTitleSelect = "企業名"
	End If
%>

<%' ページ遷移用hidden %>
	<input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
<%' wkﾃﾞｰﾀ存在判定用ﾌﾗｸﾞ %>
	<input type="hidden" name="hidDataExistFlg" value="<%=xDataExistFlg%>">
	<input type="hidden" name="hidErrorCd" value="<%=apintErrorCd%>">

	<br>
<%' 前へ / 次へ・PDF出力 ボタン %>
	<div style="width:760px;">
		<table style="<%=xBtnTblDisp%>">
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

<%' 検索条件表示部 %>
		<div class="divMeisaIframe">
			<table>
			<tr>
				<td width="60px">対象日</td>
				<td width="450px">：&nbsp;&nbsp; <%=xTaisyobi%></td>
				<td width="50px">出力順</td>
				<td>：&nbsp;&nbsp; <%=xSort%></td>
			</tr>
<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する(総合計時以外)
	If apintFcKbn = 1 or apintFcKbn = 2 Then
		Dim xColKigyoTitle
		If apintFcKbn = 1 Then 
			xColKigyoTitle = "企業名(R)"
		Else
			xColKigyoTitle = "企業名(E)"
		End If
%>
			<tr>
				<td width="60px"><%=xColKigyoTitle%></td>
				<td colspan="3">：&nbsp;&nbsp; <%=apstrDispKigyoNm%></td>
			</tr>
<%  End If %>

<%	'店舗ログイン時は店舗セレクトを表示しない
	If CStr(apintTenpoKbn) = "1" Then %>
			<tr>
				<td width="60px"><%= xTitleSelect %></td>
				<td colspan="3">：&nbsp;&nbsp;
					<select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%			Dim xSelFlg
			xSelFlg = false
			For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
				If CStr(apstrFcChokuei) = "1" And CLng(apintSyuturyoku) = 1 Then
					xVal = apstrSelTenpoData(0,xIdx)
				Else
					xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
				End If
				If CStr(xVal) = CStr(apstrSelectTenpoCd) Then
					xSelFlg = True %>
						<option value="<%=xVal%>" selected><%=apstrSelTenpoData(1, xIdx)%></option>
<%				Else %>
						<option value="<%=xVal%>"><%=apstrSelTenpoData(1, xIdx)%></option>
<%				End If %>
<%			Next %>
					</select>
				</td>
			</tr>
<%	Else %>
			<input type="hidden" name="selTenpoMeisai" value="<%=Right("00000000" & apstrKigyoCd, 8) & Right("00000" & apstrTenpoCd, 5)%>">
<%	End If %>
			</table>
		</div>

<%' PDF出力ボタン%>
		<br>
		<table style="<%=xDispPDFTbl%>">
		<tr>
<%	If xDispPDFAll = "display:block;" Then%>
			<td>
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
				 style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" />
			</td>
<%	End If
	If xDispPDF = "display:block;" Then%>
			<td>
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
				 style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
			</td>
<%	End If
	If xDispPDFTenpo = "display:block;" Then%>
			<td>
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="店舗PDF出力"
				 style="<%=xDispPDFTenpo%>" onclick="asjOutPDFOnClick();" />
			</td>
<%	End If %>
		</tr>
		</table>
<%' リンク表示 %>
		<table style="<%=xDispLink%>" align="right">
			<tr><td>
				<a href="#" title="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=apstrLinkURL%>');">
				<%=xLinkTitle%>
				</a>
			</td></tr>
		</table>
	</div>
	
	<%' 引継用隠し項目 %>
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSelectSysDate%>">
	<input type="hidden" name="hidKessanM"      value="<%=apstrKessanM%>">
	<input type="hidden" name="hidKessanD"      value="<%=apstrKessanD%>">
	<input type="hidden" name="hidGetdudoFlg"   value="<%=apintGetudoFlg%>">
	<input type="hidden" name="hidNendoFlg"     value="<%=apintNendoFlg%>">
	<input type="hidden" name="hidSelRank"      value="<%=apSelRank%>">
	<input type="hidden" name="hidLoginKigyoCd" value="<%=apstrKigyoCd%>">
<%
End Sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*            : Rev 15.6.4 <colgroup>廃止 by 田中
'************************************************************************
Dim xRankBPlus  'ﾗﾝｸB
Dim xRankA_S	'ﾗﾝｸA(数量)
Dim xRankB_S	'ﾗﾝｸB(数量)
Dim xRankC_S	'ﾗﾝｸC(数量)
Dim xRankD_S	'ﾗﾝｸD(数量)
Dim xRankA_A	'ﾗﾝｸA(粗利)
Dim xRankB_A	'ﾗﾝｸB(粗利)
Dim xRankC_A	'ﾗﾝｸC(粗利)
Dim xRankD_A	'ﾗﾝｸD(粗利)
	
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSystemDate)
	End If
	
	
	'ﾗﾝｸ設定
	xRankBPlus = CLng(apstrMeisaiData(P_CON_COL_RANK_B, 0)) + 0.1
	
	'数量
	xRankA_S = "0%　～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	xRankB_S = CStr(xRankBPlus) & "% ～ 100.0%"
	xRankC_S = "0%　～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	xRankD_S = CStr(xRankBPlus) & "% ～ 100.0%"
	
	'粗利
	xRankA_A = "0%　～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	xRankB_A = "0%　～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	xRankC_A = CStr(xRankBPlus) & "% ～ 100.0%"
	xRankD_A = CStr(xRankBPlus) & "% ～ 100.0%"
	
	'ﾍｯﾀﾞ文言の作成(天候) -- 総合計時は表示しない
	If apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
		Dim xTenko
		If apintJyoken = 3 And apstrDateF = apstrDateT Then
			Select Case apstrMeisaiData(8,0)
				Case "0"
					xTenko = " 天候：未入力"
				Case "1"
					xTenko = " 天候：晴"
				Case "2"
					xTenko = " 天候：曇"
				Case "3"
					xTenko = " 天候：雨"
				Case "4"
					xTenko = " 天候：雪"
				Case else
					xTenko = " 天候：その他"
			End Select
			apstrMeisaiHeader = apstrMeisaiHeader & xTenko
		End If
	End If
%>
<%' HTML表示開始 %>
<form name="frmMeisai">
<%' 検索部表示 %>
	<%  Call asMakeKensakuInfoHTML(0) %>
	<br>
<%' ランク表示 %>
	<table class="tbl_radius tbl_shadow">
	<tr>
		<td width="50px">&nbsp;</td>
		<td class="cell_header cell_center" width="120px">A</td>
		<td class="cell_header cell_center" width="120px">B</td>
		<td class="cell_header cell_center" width="120px">C</td>
		<td class="cell_header cell_center" width="120px">D</td>
	</tr>
	<tr>
		<td class="cell_header cell_center">数量</td>
		<td class="cell_field_odd cell_center"><%=xRankA_S%></td>
		<td class="cell_field_odd cell_center"><%=xRankB_S%></td>
		<td class="cell_field_odd cell_center"><%=xRankC_S%></td>
		<td class="cell_field_odd cell_center"><%=xRankD_S%></td>
	</tr>
	<tr>
		<td class="cell_header cell_center">粗利</td>
		<td class="cell_field_odd cell_center"><%=xRankA_A%></td>
		<td class="cell_field_odd cell_center"><%=xRankB_A%></td>
		<td class="cell_field_odd cell_center"><%=xRankC_A%></td>
		<td class="cell_field_odd cell_center"><%=xRankD_A%></td>
	</tr>
	</table>
<%' 明細部 %>
	<br>
	<div id="divMeisaiTable" style="width:98%;">
	<table class="tbl_radius tbl_shadow tbl_center">
	<tr>
		<td width="45px" class="cell_header cell_center" nowrap>順位</td>
		<td width="100px" class="cell_header cell_center" nowrap>メニューコード</td>
		<td width="140px" class="cell_header cell_center" nowrap>メニュー名</td>
		<td width="50px" class="cell_header cell_center" nowrap>原価率</td>
		<td width="50px" class="cell_header cell_center" nowrap>数量</td>
		<td width="50px" class="cell_header cell_center" nowrap>売価</td>
		<td width="80px" class="cell_header cell_center" nowrap>売上金額</td>
		<td width="80px" class="cell_header cell_center" nowrap>原価</td>
		<td width="80px" class="cell_header cell_center" nowrap>原価金額</td>
		<td width="80px" class="cell_header cell_center" nowrap>粗利</td>
		<td width="55px" class="cell_header cell_center" nowrap>ランク</td>
	</tr>
<%  
	Dim xIdx
	Dim xBGColor    '項目背景色
	Dim xGenkaRitsu '原価率
	Dim xBaika      '売価
	Dim xGenka		'原価

	'初期化
	xBaika = 0
	xGenka = 0
	
	'偶数列と奇数列で背景色を変更する
	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		xBGColor = "cell_field_even"
		If xIdx Mod 2 = 0 Then
			'偶数行は背景色を変更
			xBGColor = "cell_field_odd"
		End If
		
		'原価率・売価・原価をそれぞれ求める
		xGenkaRitsu = "0.0"
		If Not IsNull(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) And Not IsNull(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) Then
			If CLng(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) > 0 And CLng(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) > 0 Then
				'原価率 = 原価金額/売価金額*100
				xGenkaRitsu = CLng(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) / CLng(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) * 100
				xGenkaRitsu = cfRoundFormatNumber(xGenkaRitsu, 1)
			End If
		End If
		
		xBaika = 0
		If Not IsNull(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) And Not IsNull(apstrMeisaiData(P_CON_COL_SURYO, xIdx)) Then
			If CLng(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) > 0 And CLng(apstrMeisaiData(P_CON_COL_SURYO, xIdx)) > 0 Then
				'売価 = 売価金額/数量
				xBaika = CLng(apstrMeisaiData(P_CON_COL_URIAGE, xIdx)) / CLng(apstrMeisaiData(P_CON_COL_SURYO, xIdx))
				xBaika = cfRoundFormatNumber(xBaika, 0)
			End If
		End If
		
		xGenka = 0
		If Not IsNull(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) And Not IsNull(apstrMeisaiData(P_CON_COL_SURYO, xIdx)) Then
			If CLng(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) > 0 And CLng(apstrMeisaiData(P_CON_COL_SURYO, xIdx)) > 0 Then
				'原価 = 原価金額/数量
				xGenka = CLng(apstrMeisaiData(P_CON_COL_GENKIN, xIdx)) / CLng(apstrMeisaiData(P_CON_COL_SURYO, xIdx))
				xGenka = cfRoundFormatNumber(xGenka, 0)
			End If
		End If
%>
	<tr>
		<%' 順位 %>
		<td class="<%=xBGColor%> cell_right"><%=apstrMeisaiData(P_CON_COL_JYUNI, xIdx)%></td>
		<%' ﾒﾆｭｰCD %>
		<td class="<%=xBGColor%> cell_right"><%=apstrMeisaiData(P_CON_COL_MENUCD, xIdx)%></td>
		<%' ﾒﾆｭｰ名称 %>
		<td class="<%=xBGColor%> cell_left"><%=apstrMeisaiData(P_CON_COL_MENUNM, xIdx)%></td>
		<%' 原価率 %> 
		<td class="<%=xBGColor%> cell_right"><%=cfRoundFormatNumber(xGenkaRitsu,1)%>%</td>
		<%' 数量 %>
		<td class="<%=xBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_SURYO, xIdx), 0)%></td>
		<%' 売価 %>
		<td class="<%=xBGColor%> cell_right"><%=cfFormatCommaNumber(xBaika, 0)%></td>
		<%' 売上金額 %>
		<td class="<%=xBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_URIAGE, xIdx), 0)%></td>
		<%' 原価 %>
		<td class="<%=xBGColor%> cell_right cell_right"><%=cfFormatCommaNumber(xGenka, 0)%></td>
		<%' 原価金額 %>
		<td class="<%=xBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_GENKIN, xIdx), 0)%></td>
		<%' 粗利 %>
		<td class="<%=xBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_ARARI, xIdx), 0)%></td>
		<%' ランク %>
		<td class="<%=xBGColor%> cell_center"><%=apstrMeisaiData(P_CON_COL_RANK, xIdx)%></td>
	</tr>
<%  Next %>
</form>
<%' 詳細分析ﾎﾞﾀﾝを表示する %>
<script language="javascript">
<!--
    asjSetImgBunsekiDisplay(1); // 詳細分析ボタン

    // 選択されている店舗CDをfrmKensakuに移送
    frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apMeisaiKigyoCd%>';
    if ('<%=apstrDmyTenpoCd%>' != '') {
        frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrDmyTenpoCd%>';
    } else {
        frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apMeisaiTenpoCd%>';
    }

    // 詳細分析用の選択直営/FCの店舗INDEXをセット
    if ('<%=apstrTenpoIndex%>' != '') {
        frmKensaku.hidSelTenpo.value = '<%=apstrTenpoIndex%>';
    }

    // 検索条件Cookie保存
    asjSetCookieForPageMove();

    // エラーコードを保持しておく
    document.frmMeisai.hidErrorCd.value = '<%=apintErrorCd%>';
-->
</script>
<%
End Sub
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*            : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case xErrCd
	case SQL_DATA_NONE
		'検索データはありませんでした
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'ユーザによりデータが削除されています<br>検索をやり直してください
		xMsg = MSG_ERR002
	case 3
		'売上基本マスタに必要なデータが存在しませんでした
		xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
	case 4
		'対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください
		xMsg = MSG_ERR018
	case 5
		'ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください
		xMsg = MSG_ERR019
	case 6 
		' 「参照期間外です。<br>年度：yyyy、月度：yyyy/mm、日：yyyy/mm/dd以降のデータが参照可能です。」
		xMsg = "参照期間外です。<br>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。"
	case else
		'処理がタイムアウトになりました<BR>時間をおいて再度実行してください
		xMsg = MSG_ERR001
	end select

	if CLng(xErrCd)<>SQL_NG then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

	'HTML作成
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'明細表示時、かつ検索ﾃﾞｰﾀ無しの場合のみ検索条件部を表示する
	if apintHeaderDisp = 1 then %>
		<form name="frmMeisai">
<%		Call asMakeKensakuInfoHTML(SQL_DATA_NONE)
	else %>
		<form name="frmMeisaiErr">
<%	end if
%>
	<table height="50px" width="760px">
	  <tr align="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xMsg %></span>
		</td>
	  </tr>
    </table>
  </form>

<% if CLng(xErrCd)<>SQL_NG and cstr(apintDispMode) = P_CON_MEISAI then %>
	<script language="javascript">
	<!--
	    asjSetImgBunsekiDisplay(1); // 詳細分析ボタン

	    // 選択されている店舗CDをfrmKensakuに移送
	    frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apMeisaiKigyoCd%>';
	    if ('<%=apstrDmyTenpoCd%>' != '') {
	        frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrDmyTenpoCd%>';
	    } else {
	        frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apMeisaiTenpoCd%>';
	    }

	    // 詳細分析用の選択直営/FCの店舗INDEXをセット
	    if ('<%=apstrTenpoIndex%>' != '') {
	        frmKensaku.hidSelTenpo.value = '<%=apstrTenpoIndex%>';
	    }

	    // 検索条件Cookie保存
	    asjSetCookieForPageMove();
	-->
	</script>
<%
   end if
end sub
%>
<%
Function afValidateTaishoKikan()
'************************************************************************
'*  関数名　　: Function afValidateTaishoKikan() 
'*  機能概要　: 参照期間対象チェック
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
Dim xYearFrom		'年FROM
Dim xMonthFrom		'月FROM
Dim xDayFrom		'日FROM

Dim xDate_F
Dim xDate_T

    afValidateTaishoKikan = False

	xYearFrom = Request("selFromYear")
	xMonthFrom = right("00" & Request("selFromMonth"),2)
	xDayFrom = right("00" & Request("selFromDay"),2)

    '対象日付の最小値を取得
    Select Case apintJyoken
	'年度指定
	Case "1"
        If CLng(xYearFrom) < CLng(apstrSanshoNendo) Then
            Exit Function
        End If
	'月度指定
	Case "2"
        If CLng(xYearFrom & xMonthFrom) < CLng(Left(apstrSanshoGatudo,4) & Right(apstrSanshoGatudo, 2)) Then
            Exit Function
        End If
	'日指定
	Case "3"
        If CLng(xYearFrom & xMonthFrom & xDayFrom) < CLng(Left(apstrSanshoDay,4) & Mid(apstrSanshoDay,6,2) & Right(apstrSanshoDay, 2)) Then
            Exit Function
        End If
    End Select

    afValidateTaishoKikan = True

End Function    
%>