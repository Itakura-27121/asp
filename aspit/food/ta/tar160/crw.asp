<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　　　　: Rev 11.6.2 新規作成  by 池松
'*          　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*          　　　  : Rev 14.11.6 件数が多い時の不具合対応 by　Yamamuchi
'*                  : Rev 15.5.27 応答なし対応(colgroup削除) by tamura
'*                  : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->								<%' 共通%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->					<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->					<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->					<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect.asp"-->					<%' 地区セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect_js.asp"-->					<%' 地区セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect.asp"-->					<%' 業態セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect_js.asp"-->				<%' 業態セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar160/common_vbscript.asp"-->
<%
Response.Buffer = TRUE 

Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrTenpoData			'店舗選択
Dim apstrGyotaiData         '業態選択
Dim apstrChikuData          '地区選択

Dim apstrSelKigyoCd			'選択企業コード
Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrDateF				'明細対象期間FROM
Dim apstrDateT				'明細対象期間TO
Dim apstrDateF_F			'明細対象期間FROM(日付)
Dim apstrDateF_T			'明細対象期間FROM_To(日付)
Dim apstrDateT_F			'明細対象期間TO_From(日付)
Dim apstrDateT_T			'明細対象期間TO(日付)
Dim apstrHeader				'対象期間ヘッダ
Dim apstrMeisaiHeader		'対象期間ヘッダ文言(明細用)
Dim apGokeiFlg				'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
Dim apRankA					'Aランク
Dim apRankB					'Bランク
Dim apGyotai				'業態CD(地区別の場合、地区CD)
Dim apDmyGyotai				'業態CD(地区別の場合のみ設定)
Dim apstrKigyoCd			'企業CD
Dim apstrTenpoCd			'店舗CD
Dim apstrKigyoKbn			'企業区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSumFcCodeCsv		'FC店計の出力対象FCｵｰﾅｰ企業CD(カンマ区切り)
Dim apblnSumFcCodeFlg		'FC店計を登録するフラグ[True:登録する/False:登録しない]
Dim aplngWkRecCount			'ワーク登録件数

'検索条件
Dim apintJyoken				'検索条件【1:年度 2:月度 3:日】
Dim apintPrevTani			'ﾌﾟﾚﾋﾞｭｰ単位【1:メニュー別 2:部門別 3:グループ別】
Dim apintSort				'ｿｰﾄ順
Dim apintTenpoTan			'出力区分【1:地区別 2:業態別 3:店舗別 4:直営／ＦＣ別】
Dim apintOutKei				'帳票選択【1:店舗明細 2:合計のみ】
Dim apDataFlg				'データ有無
Dim apSelRank				'選択ﾗﾝｸ
Dim apstrZeinukiKbn			'税抜きﾌﾗｸﾞ
Dim apintNewzeikaishiDate	'新消費税開始日
Dim agcurNewzei				'新消費税
Dim agcurOldzei				'旧消費税
Dim apintTaishoHani         '対象期間条件(単日/範囲)
Dim apintDispMode           '表示モード【1:検索実行 2:プレビュー】
Dim apstrSql                '明細取得用SQL
Dim apstrMeisaiData()       '明細表示用取得データ
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ
Dim apstrPgID               'プログラムID
Dim apintWkCreate           'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
Dim apintAddJyoken          '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apintFcKbn          
Dim apstrSelMeisai			'選択地区・業態・直営/FC
Dim apstrSelFcMeisai		'選択直営/FC企業(←apstrSelMeisaiより["":選択無し/0:直営/999999998:設定なし]に変換したもの)
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か
Dim apstrTenkoCd            '天候CD
Dim apstrKiten              '基点日
Dim apstrDispKigyoNm        '(ｼﾞｰｻﾞｰのみ)表示企業名称
Dim apMeisaiTenpoCd         '店舗CD(引数)
Dim apMeisaiKigyoCd			'企業CD(引数)
Dim apintSyuturyoku			'出力内容(店舗)
Dim apstrTenpoIndex  		'店舗INDEX(カンマ区切り、業態別/地区別の場合のみ)

'ページ遷移時Wk抽出条件
Dim apstrSelectTenpoCd      '明細表示対象店舗CD
Dim apstrSelectSysDate      'Wk作成日時
Dim apstrDmyTenpoCd         '地区業態選択時店舗CD(地区・業態のTOP1)

'総合計選択時挙動制御用
Dim apintErrorCd			'相違ﾁｪｯｸ判定ﾌﾗｸﾞ(ﾗﾝｸ・対象期間)

'遷移先ﾘﾝｸURL
Dim apstrLinkURL            '遷移先ﾘﾝｸURL

Const P_CON_KIGYOCD           = 2   '企業CD
Const P_CON_COL_TENKO_CD	  = 9   '天候CD
Const P_CON_COL_MENU_B_CD	  = 10  'ﾒﾆｭｰ部門CD
Const P_CON_COL_MENU_B_NM	  = 11  'ﾒﾆｭｰ部門名称
Const P_CON_COL_MENU_CD		  = 13	'ﾒﾆｭｰCD
Const P_CON_COL_MENU_NM		  = 14	'ﾒﾆｭｰ名称
Const P_CON_COL_SURYO         = 15  '数量
Const P_CON_COL_BAIKAKIN      = 16  '売価金額
Const P_CON_COL_GENKAKIN      = 17  '原価金額
Const P_CON_COL_ARARI         = 18  '粗利
Const P_CON_COL_SUM_SURYO     = 19  '合計_数量
Const P_CON_COL_SUM_URIAGE    = 20  '合計_売上金額
Const P_CON_COL_SUM_GENKA     = 21  '合計_原価
Const P_CON_COL_SUM_ARARI     = 22  '合計_粗利
Const P_CON_COL_TOTAL_SURYO   = 23  '店舗合計_数量
Const P_CON_COL_TOTAL_URIAGE  = 24  '店舗合計_売上金額
Const P_CON_COL_TOTAL_GENKA   = 25  '店舗合計_原価
Const P_CON_COL_TOTAL_ARARI   = 26  '店舗合計_粗利
Const P_CON_COL_RANK_A		  = 27  'ランクA
Const P_CON_COL_RANK_B		  = 28  'ランクB
Const P_CON_COL_BAIKA         = 31  '売価
Const P_CON_COL_GENKA         = 32  '原価
Const P_CON_COL_GENKARITUSU   = 33  '原価率
Const P_CON_COL_KOUSEIHI      = 34  '構成比
Const P_CON_COL_RUIKEIHI      = 35  '累計比
Const P_CON_COL_RANK		  = 36	'ランク
Const P_CON_COL_JYUNI		  = 38	'順位
Const P_CON_COL_KIKAN		  = 39	'対象期間
Const P_CON_COL_JYUN		  = 41	'出力順

Const P_CON_PAGE_TAF100       = "../taf100/default.asp"  '売上入力
Const P_CON_PAGE_TITLE_TAF100 = "売上入力"
Const P_CON_PAGE_TAF130       = "../taf130/default.asp"  '売上ﾒﾆｭｰ別入力
Const P_CON_PAGE_TITLE_TAF130 = "売上メニュー別入力"

Const P_CON_MEISAI = 1      '明細表示(画面)
Const P_CON_TOTALSUM_CD = "9999999999999" '総合計時の企業CD+店舗CD

'=== 直営/FC判別用変数のセット =========================
Const P_CON_FC_CHOKUEI = 0
Const P_CON_FC_NONE    = 999999997
Const P_CON_FC_ALL     = 999999998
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
Dim apintOutKbn                 '出力区分(0:企業/1:地区/2:業態/3:店舗)
Dim aparrKigyoCd()              '企業ｺｰﾄﾞ
Dim aplngSelCdList              'ｾﾚｸﾄﾎﾞｯｸｽ選択値(企業/地区/業態/店舗)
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
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*            : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'INSERTデータ存在判定フラグ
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
	apstrPgID		 = Trim(Cstr(SESSION("PROCID")))        'プログラムID
	apintFcKbn       = Right(Trim(CStr(SESSION("PROCID"))), 1)
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintTaishoHani  = Request("rdoTaisyoHani")     '対象期間範囲【1:単日/ 2:範囲】
	apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
	apintSort        = Request("rdoSort")			'引継ｿｰﾄ順
	apintTenpoTan    = Request("rdoTenpoTani")		'引継出力区分【1:地区別 2:業態別 3:店舗別 4:直営／ＦＣ別】
	apintPrevTani    = Request("rdoPrevTani")		'引継表示単位【1:メニュー別 2:部門別 3:グループ別】
	apSelRank        = Request("selRankList")		'引継選択ﾗﾝｸ
	apintJyoken      = Request("rdoJyoken")			'引継検索条件【1:年度 2:月度 3:日】
	apstrSelMeisai	 = Request("selMeisaiList")		'引継選択業態・地区ｾｯﾄ
	apstrTenpoData	 = Request("selTenpoList")		'引継選択店舗ｾｯﾄ
	apintOutKei      = Request("rdoList")           '帳票選択区分
	apstrZeinukiKbn  = Request("chkZeinukiKbn")	    '税抜き区分
	apintDispMode    = Request("dispMode")          '表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate    = Request("wkCreateFlg")       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apintAddJyoken   = Request("addJyokenTenpo")    '検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintSyuturyoku  = Request("shuturyokuKbn")		'出力内容【0:店舗/1:総合計/2:店舗+総合計】
	apMeisaiKigyoCd  = Request("searchKigyoCd")

	'引継出力区分が地区・業態・直営/FCかつ合計の場合、地区業態CDを設定
	If (CLng(apintTenpoTan) = 1 Or CLng(apintTenpoTan) = 2 Or CLng(apintTenpoTan) = 4) And CStr(apintOutKei) = "2" Then
		apMeisaiTenpoCd = Request("searchChikuGyoCd")
	Else
		apMeisaiTenpoCd = Request("searchTenpoCd")
	End If

	'引継選択直営/FCコードよりSQL取得用値に変換
	apstrSelFcMeisai = ""
	If apstrSelMeisai <> "0" Then
		apstrSelFcMeisai = apstrSelMeisai
		apstrSelFcMeisai = Replace(apstrSelFcMeisai, "999999990", P_CON_FC_CHOKUEI)
		apstrSelFcMeisai = Replace(apstrSelFcMeisai, "999999999", P_CON_FC_NONE)
	End If

	If apMeisaiKigyoCd <> "" And apMeisaiTenpoCd <> "" Then	'検索対象店舗CD(明細HTML表示時のみ)
		apstrSelectTenpoCd = CStr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     CStr(Right("00000" & apMeisaiTenpoCd, 5))
		If CLng(apintTenpoTan) = 4 And CStr(apintOutKei) = "2" Then
			apstrSelectTenpoCd = CStr(apMeisaiTenpoCd)
		End If
	Else
		apstrSelectTenpoCd = ""
	End If
	
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付
	If CStr(apstrSelectSysDate) = "" Then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSystemDate
	End If
	
	If apstrTenpoData = "0" Or apstrKigyoKbn = "4" Then
		'店舗未選択時は基点日に値を設定しない
		apstrKiten = "0"
	Else
		'店舗選択時は基点日を設定
		apstrKiten = Request("kitenbi")           '基点日
	End If
	
	apintNewzeikaishiDate = "9999/99/99" '初期化
	
	apHeaderDispFlg = False	'明細ヘッダ非表示
	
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
                aplngSelCdList = apstrSelMeisai
                apintOutKbn = apintTenpoTan
            Else
                aplngSelCdList = apstrSelKigyoCd
                apintOutKbn = 0
            End If
        End If

        '参照日付を取得する企業を検索
        apintResult = afGetSanshoKigyo(apintOutKbn, aplngSelCdList, apstrKiten, apstrPgID, True, aparrKigyoCd)

        If apintResult = SQL_SUCCESS Then
            '企業ごとに参照日付を比較し、最も最近の参照日付を取得
            apintResult = afCompareSanshoKikan(aparrKigyoCd, apstrPgID, True, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoDay, apstrSanshoSysDate)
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
        Else
            Call asErrorHTML(SQL_NG)
            Exit Sub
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
		call cfSrchWriteLog(false,apstrSystemDate)
	End If

	'新消費税開始日,新消費税率,旧消費税率を取得
	If Not afGetZei() Then
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If

	'明細表示・かつ地区別/業態別の場合、地区/業態に紐づくすべての
	'店舗のINDEXを取得する
	If CLng(apintDispMode) = P_CON_MEISAI And CLng(apintTenpoTan) <> 3 Then
		If Not afGetTenpoIndex() Then
			Exit Sub
		End If
	End If
	
	'----------------------------------------------
	'　対象期間ﾍｯﾀﾞ文言作成&ﾜｰｸ作成
	'----------------------------------------------
	If Not afCreateWkPrepare() Then
		Exit Sub
	End If

	'----------------------------------------------
	'　結果表示処理(帳票出力 or 明細表示)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = P_CON_MEISAI Then
		'明細表示時、セレクトボックス用店舗データ取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If
		
		'遷移先リンクURL取得
		Call asSetLinkURL()
		
		'明細の検索部表示ﾌﾗｸﾞON(総合計時以外のみ)
		
		'1件でもINSERT対象がある場合、赤枠を表示する(総合計のみ以外)
		If CLng(apintSyuturyoku) <> 1 Then
			If Not(apDataFlg) Then
				apHeaderDispFlg = False
			Else
				apHeaderDispFlg = True
			End If
				
			'本部・店舗ログイン時、入力系リンクがある場合はデータ無しでも赤枠表示
			If CLng(apintFcKbn) = 0 Then
				'リンク表示対象外の場合、検索部を表示しない(総合計選択時除く)
				If apstrLinkURL <> "" Or apstrSelectTenpoCd = P_CON_TOTALSUM_CD Then
					apHeaderDispFlg = True
				End If
			End If
		End If
	End If
	
	'明細取得SQL作成 & 実行
	If Not afCreateSQL() Then
		Exit Sub
	End If
		
	If CLng(apintDispMode) = P_CON_MEISAI Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSystemDate)
		End If
		
		'明細作成
		Call asMakeMeisaiHTML()
	Else
		'帳票表示
		If Not afOpenReportHTML() Then
			Exit Sub
		End If
	End If

End Sub
%>

<%
Function afGetZei()
'************************************************************************
'*  関数名　　: Function afGetZei()
'*  機能概要　: 消費税率の取得
'*  引数　　　: 無し
'*  戻り値　　: 消費税率, SQL_NG:失敗, SQL_DATA_NONE:ｺﾝﾄﾛｰﾙM未設定 
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
Dim xTemp()
Dim xCnt

	afGetZei = False

	agcurNewzei = 1		
	agcurOldzei = 1
	
    xStr = "SELECT 新消費税開始日,新消費税率,旧消費税率 "
    xStr = xStr & "  FROM M_ｺﾝﾄﾛｰﾙ "
    xStr = xStr & " WHERE ID=1"
	Select Case cfMkArraySearchData(xStr, xCnt, xTemp, False)
		Case SQL_SUCCESS
		'データ取得
			apintNewzeikaishiDate = xTemp(0,0)
			agcurNewzei = 1 + xTemp(1,0)/100		
			agcurOldzei = 1 + xTemp(2,0)/100

		Case SQL_NG
		'DBエラー
			Call csOutputLogTxt(Err.Number, "afGetZei(crw.asp)" & Err.Description & "【SQL】" & xStr, "Error", apstrPgID)
			Exit Function
		Case Else
		'データ無し
			Call csOutputLogTxt(Err.Number, "afGetZei(crw.asp)[M_ｺﾝﾄﾛｰﾙ]にデータ無し" & "【SQL】" & xStr, "Error", apstrPgID)
			Exit Function
	End Select

	afGetZei = True

End Function
%>

<%
Function afGetTenpoIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoIndex() 
'*  機能概要　: 地区別/業態別/直営FC別 選択時、紐づく店舗のINDEXを取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時: true / 失敗時:false
'*  備考　　　: 詳細分析ボタン押下時に渡す店舗CDとして、値を取得
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql
Dim xJokenSql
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
	If CLng(apintTenpoTan) = 1 Then
		'地区別
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "       M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8) + "
			xSql = xSql & " RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	ElseIf CLng(apintTenpoTan) = 2 Then
		'業態別
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "       M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8) + "
			xSql = xSql & " RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	ElseIf CLng(apintTenpoTan) = 4 Then
		'直営／ＦＣ別
		If apstrSelFcMeisai <> "" Then
			xSql = xSql & " WHERE " & apstrCommonFcSql & " IN (" & apstrSelFcMeisai & ") "
		End If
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
Function afCreateWkPrepare()
'************************************************************************
'*  関数名　　: Function afCreateWkPrepare() 
'*  機能概要　: Wkデータ作成準備
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xTaisyoKigyo()	'表示対象企業
Dim xCnt			'INDEX
Dim xIdx			'INDEX
Dim xResult			'検索結果
Dim xSql			'SQL
Dim xItemSql		'項目SQL文字列
Dim xHikakuFlag		'比較チェックするかのフラグ
Dim xWk_DateF_F
Dim xWk_DateT_T
Dim xWk_RankA
Dim xWk_RankB
Dim xTotalFlg
Dim xKigyoCd

	afCreateWkPrepare = False
	
	'総合計出力フラグ
	If CLng(apintSyuturyoku) = 0 Then
	'★出力内容:店舗明細★
		xTotalFlg = False	'総合計は出力しない
	Else
	'★出力内容:店舗明細＋総合計 / 総合計★
		xTotalFlg = True	'総合計は出力する
	End If

	If CStr(apintWkCreate) = "0" Then
		'★Wk作成なしの場合★
		If apMeisaiKigyoCd <> "" And apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
			'次へ・前へでの遷移⇒企業が特定されている場合、その企業(総合計時除く)
			xKigyoCd = apMeisaiKigyoCd
		Else
			'企業未特定時は、検索条件で選択された企業
			xKigyoCd = apstrSelKigyoCd
		End If
	Else
		'★Wk作成時は検索条件で指定された企業★
		xKigyoCd = apstrSelKigyoCd
	End If

	'FC店計フラグをリセット
	apblnSumFcCodeFlg = False
	If CStr(Request("hidSumFcCodeFlg")) <> "" Then
		apblnSumFcCodeFlg = CBool(CStr(Request("hidSumFcCodeFlg")))
	End If


	'-----------------------------
	'  ランクチェック処理
	'-----------------------------
	Select Case CLng(apintTenpoTan)
	Case 1, 4
	'★出力区分:地区別 / 直営/FC別★
		'項目の設定
		If CLng(apintTenpoTan) = 1 Then
		'★出力区分:地区別★
			xItemSql = " M_店舗.地区CD "
		Else
		'★出力区分:直営/FC別★
			xItemSql = apstrCommonFcSql
		End If
		If CLng(apintOutKei) = 2 Then
		'★出力内容:合計のみ★
			'対象地区に、ランク設定が異なるかチェック
			xSql = " SELECT 企業CD, KeyCD, COUNT(ARANK), COUNT(BRANK)"
			xSql = xSql & " FROM (SELECT M_店舗.企業CD "
			xSql = xSql & "            , " & xItemSql & " AS KeyCD "
			xSql = xSql & "            , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) ARANK "
			xSql = xSql & "            , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) BRANK "
			xSql = xSql & "         FROM M_店舗 "
			xSql = xSql & "        INNER JOIN M_売上基本 "
			xSql = xSql & "           ON M_店舗.企業CD = M_売上基本.企業CD "
			xSql = xSql & "         LEFT JOIN M_売上業態基本 "
			xSql = xSql & "           ON M_店舗.企業CD = M_売上業態基本.企業CD "
			xSql = xSql & "          AND M_店舗.業態CD = M_売上業態基本.業態CD "
			'店舗絞込み
			xSql = xSql & "        INNER JOIN ( "
			xSql = xSql &                      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrTenpoData)
			xSql = xSql & "                   ) WK_選択店舗 "
			xSql = xSql & "           ON M_店舗.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & "          AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
			If apstrSelMeisai <> "0" And CLng(apintTenpoTan) = 1 Then
				'出力区分:地区別で、選択無し以外選択の場合
				xSql = xSql & "      AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
			End If
			If apstrSelFcMeisai <> "" And CLng(apintTenpoTan) = 4 Then
				'出力区分:直営/FC別で、選択無し以外選択の場合
				xSql = xSql & "    WHERE " & xItemSql & " IN (" & apstrSelFcMeisai & ") "
			End If
			xSql = xSql & "        GROUP BY M_店舗.企業CD "
			xSql = xSql & "               , " & xItemSql
			xSql = xSql & "               , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
			xSql = xSql & "               , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
			xSql = xSql & "      )WK_対象 "
			xSql = xSql & "  GROUP BY 企業CD, KeyCD"
			xSql = xSql & " HAVING COUNT(ARANK) > 1 OR COUNT(BRANK) > 1 "
			xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)
			Select Case xResult
				Case SQL_DATA_NONE,SQL_DATA_DEL
				'データ無し処理
				Case SQL_NG
				'Dbエラー時処理
					Call asErrorHTML(99)
					Call csOutputLogTxt(err.number, "afCreateWkPrepare(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
					Exit Function
				Case Else
					'地区計選択時、別ﾗﾝｸの設定がある場合、ｴﾗｰ
					Call asErrorHTML(5)
					Exit Function
			End Select	
		End If
	Case 2
	'★出力区分:業態別★
	Case 3
	'★出力区分:店舗別★
		If CLng(apintSyuturyoku) = 1 Then
		'★出力内容:総合計★
			apintOutKei = 2
		Else
		'★出力内容:店舗明細 / 店舗明細＋総合計★
			apintOutKei = 1
		End If
	End Select


	'--------------------------------------------
	'  表示対象企業情報(対象日とランク)取得処理
	'--------------------------------------------
	Select Case CLng(apintTenpoTan)
	Case 1, 4
	'★出力区分:地区別★

		xSql = "   SELECT M_企業.企業CD "
		xSql = xSql & " , 決算日 "
		xSql = xSql & " , 決算月 "
		xSql = xSql & " , 月度ﾌﾗｸﾞ "
		xSql = xSql & " , 年度ﾌﾗｸﾞ "
		xSql = xSql & " , 企業略称 "
		xSql = xSql & " , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
		xSql = xSql & " , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
		xSql = xSql & " , " & xItemSql & " AS KeyCD "
		'地区・店舗明細の場合のみ、業態CDでｸﾞﾙｰﾌﾟ化
		If CLng(apintOutKei) = 1 Then
			xSql = xSql & " , M_店舗.業態CD "
		End If
		xSql = xSql & "  FROM M_企業"
		'表示対象店舗絞込み
		xSql = xSql & " INNER JOIN M_店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD "
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql &                cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrTenpoData)
		xSql = xSql & "            ) WK_選択店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		If apstrSelMeisai <> "0" And CLng(apintTenpoTan) = 1 Then
			'地区選択ありの場合、且つ、出力区分:地区別の場合
			xSql = xSql & " INNER JOIN "
			xSql = xSql & "       (SELECT 企業CD, 地区CD "
			xSql = xSql & "          FROM M_地区 "
			xSql = xSql & "         WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
			xSql = xSql & "       ) M_地区 "
			xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
			xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
		End If
		xSql = xSql & " INNER JOIN M_売上基本 "
		xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
		xSql = xSql & "  LEFT JOIN M_売上業態基本 "
		xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
		If apstrSelFcMeisai <> "" And CLng(apintTenpoTan) = 4 Then
			'出力区分:直営/FC別で、選択無し以外選択の場合
			xSql = xSql & "    WHERE " & xItemSql & " IN (" & apstrSelFcMeisai & ") "
		End If
		xSql = xSql & " GROUP BY M_企業.企業CD "
		xSql = xSql & "        , 決算日 "
		xSql = xSql & "        , 決算月 "
		xSql = xSql & "        , 月度ﾌﾗｸﾞ "
		xSql = xSql & "        , 年度ﾌﾗｸﾞ "
		xSql = xSql & "        , 企業略称 "
		xSql = xSql & "        , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
		xSql = xSql & "        , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
		xSql = xSql & "        , " & xItemSql
		If CLng(apintOutKei) = 1 Then
		'★出力内容:店舗明細★ 業態CDでｸﾞﾙｰﾌﾟ化
			xSql = xSql & "    , M_店舗.業態CD"
		End If
		xSql = xSql & " ORDER BY M_企業.企業CD "
		xSql = xSql & "        , " & xItemSql

	Case 2, 3
	'★出力区分:業態別 / 店舗別★

		xSql = "   SELECT M_企業.企業CD "
		xSql = xSql & " , 決算日 "
		xSql = xSql & " , 決算月 "
		xSql = xSql & " , 月度ﾌﾗｸﾞ "
		xSql = xSql & " , 年度ﾌﾗｸﾞ "
		xSql = xSql & " , 企業略称 "
		If CStr(apintWkCreate) = "1" Then
		'★Wk作成時★
			xSql = xSql & " , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
			xSql = xSql & " , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
		Else
		'★Wk未作成時★
			xSql = xSql & " , 0 AS Aﾗﾝｸ "
			xSql = xSql & " , 0 AS Bﾗﾝｸ "
		End If
		xSql = xSql & " , M_店舗.業態CD "
		xSql = xSql & "  FROM M_企業"
		'表示対象店舗絞込み
		xSql = xSql & " INNER JOIN M_店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD "
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql &               cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrTenpoData)
		xSql = xSql & "            ) WK_選択店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		If apstrSelMeisai <> "0" And CLng(apintTenpoTan) <> 3 Then
			'業態選択ありの場合 And 出力区分:業態別
			xSql = xSql & " INNER JOIN " 
			xSql = xSql & "       (SELECT 企業CD, 業態CD "
			xSql = xSql & "          FROM M_業態 "
			xSql = xSql & "         WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,業態CD),4)) IN (" & apstrSelMeisai & ")"
			xSql = xSql & "       ) M_業態 "
			xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
			xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
		End If
		If CStr(apintWkCreate) = "1" Then
		'★Wk作成時★
			xSql = xSql & " INNER JOIN M_売上基本 "
			xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
			xSql = xSql & "  LEFT JOIN M_売上業態基本 "
			xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
			xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
		Else
		'★Wk未作成時★  Wk未作成時は売上基本、業態基本マスタをJOINしない(対象日取得のための項目のみを取得)
		End If
		xSql = xSql & " GROUP BY M_企業.企業CD "
		xSql = xSql & "        , 決算日 "
		xSql = xSql & "        , 決算月 "
		xSql = xSql & "        , 月度ﾌﾗｸﾞ "
		xSql = xSql & "        , 年度ﾌﾗｸﾞ "
		xSql = xSql & "        , 企業略称 "
		If CStr(apintWkCreate) = "1" Then
		'★Wk作成時★
			xSql = xSql & "    , IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) "
			xSql = xSql & "    , IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) "
		End If
		xSql = xSql & "        , M_店舗.業態CD "
		xSql = xSql & " ORDER BY M_企業.企業CD "
		xSql = xSql & "        , M_店舗.業態CD "
	End Select
	xResult = cfMkArraySearchData(xSql, xCnt, xTaisyoKigyo, False)		
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			If CStr(apintWkCreate) = "1" Then
				'売上基本マスタが存在しない
				Call asErrorHTML(3)
			Else
				'企業ﾏｽﾀが存在しない
				Call asErrorHTML(SQL_DATA_NONE)
			End If
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afCreateWkPrepare(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
	End Select
	
	'相違チェックﾌﾗｸﾞ
	Dim xRankChkFlg
	Dim xKikanChkFlg	

	xRankChkFlg  = True
	xKikanChkFlg = True
	
	'対象企業分ループ
	For xIdx=0 To xCnt-1	
		'◆ メイン処理 ◆

		'-----------------------------
		'　値をセット
		'-----------------------------
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrKessanD    = CLng(xTaisyoKigyo(1,xIdx))'決算日
		apstrKessanM    = CLng(xTaisyoKigyo(2,xIdx))'決算月
		apintNendoFlg   = CLng(xTaisyoKigyo(4,xIdx))'年度ﾌﾗｸﾞ
		apintGetudoFlg  = CLng(xTaisyoKigyo(3,xIdx))'月度ﾌﾗｸﾞ
		apRankA = xTaisyoKigyo(6,xIdx)				'Aランク
		apRankB = xTaisyoKigyo(7,xIdx)				'Bランク

		'業態CD、(地区CD、FC企業CD) をセット
		Select Case CLng(apintTenpoTan)
			Case 1, 4
			'★出力区分:地区別 / 直営/FC別★
				apGyotai = xTaisyoKigyo(8,xIdx)			'地区CD Or FC企業CD[0:直営/999999998:企業設定なし]
				If CLng(apintOutKei) = 1 Then
				'★出力内容:店舗明細★
					apDmyGyotai = xTaisyoKigyo(9,xIdx)	'業態CD
				End If
			Case 2, 3
			'★出力区分:業態別 / 店舗別★
				apGyotai = xTaisyoKigyo(8,xIdx)			'業態CD
		End Select


		'-----------------------------
		'　対象日付・累積日付を取得
		'-----------------------------
		If Not(afGetHiduke()) Then Exit Function


		'-----------------------------
		'　明細表示用対象日付のセット
		'-----------------------------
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


		'-----------------------------
		'　Wk未作成時は、対象期間文言を作成し、抜ける
		'-----------------------------
		If CStr(apintWkCreate) = "0" Then
			afCreateWkPrepare = True
			Exit Function
		End If


		'-----------------------------
		'　WK作成(店舗明細)
		'-----------------------------
		If CLng(apintSyuturyoku) <> 1 Then
		'★出力内容:店舗明細 / 店舗明細＋総合計★
			If Not(afWkCreate()) Then	
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If
		End If

		'比較チェックするかどうか判断
		xHikakuFlag = False
		If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
		'出力区分:直営/FC別 And 出力内容:合計のみ
			If CStr(apGyotai) <> "0" And aplngWkRecCount > 0 Then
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


		'-----------------------------
		'　対象範囲比較
		'-----------------------------
		If xHikakuFlag Then
			If xWk_DateF_F <> apstrDateF_F And xWk_DateF_F <> "" Then
				xTotalFlg    = False
				xKikanChkFlg = False
			End If
			If xWk_DateT_T <> apstrDateT_T And xWk_DateT_T <> "" Then
				xTotalFlg    = False
				xKikanChkFlg = False
			End If
			If xWk_RankA <> CStr(apRankA) And xWk_RankA <> "" Then
				xTotalFlg   = False
				xRankChkFlg = False
			End If
			If xWk_RankB <> CStr(apRankB) And xWk_RankB <> "" Then
				xTotalFlg   = False
				xRankChkFlg = False
			End If
		End If

		'ランクチェックエラー判定
		Select Case CLng(apintTenpoTan)
			Case 1, 2
			'★出力区分:地区別 / 業態別★　チェックしない
			Case Else
			'★出力区分:店舗別 / 直営/FC別★
				If Not(xRankChkFlg) Then
					apintErrorCd = 5
				End If
		End Select

		'対象期間ﾁｪｯｸｴﾗｰ時
		If Not(xKikanChkFlg) Then
			apintErrorCd = 4
		End If

		'総合計出力判定(総合計のみ 選択時)
		'総合計出力NGの場合、ｴﾗｰﾒｯｾｰｼﾞを出して終了
		If CLng(apintOutKei) = 2 And apintErrorCd <> 0 And CLng(apintTenpoTan) = 3 Then
		'★出力内容:合計のみ★ And チェックエラー時
			Call asErrorHTML(apintErrorCd)
			Exit Function
		End If


		'-----------------------------
		'　比較用値をセット
		'-----------------------------
		If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
		'★出力区分:直営/FC別 And 出力内容:合計のみ★
			If CStr(apGyotai) = "0" Then
			'登録したデータが直営店 の場合
				'比較対象ではないので、値をリセット
				xWk_DateF_F = ""
				xWk_DateT_T = ""
				xWk_RankA   = ""
				xWk_RankB   = ""
			ElseIf aplngWkRecCount > 0 Then
			'登録したデータがFC店 And 登録データあり の場合
				'比較対象なので、値をセット
				xWk_DateF_F = apstrDateF_F
				xWk_DateT_T = apstrDateT_T
				xWk_RankA   = CStr(apRankA)
				xWk_RankB   = CStr(apRankB)
				'FC店計用のFC企業CDをセット
				If CStr(apstrSumFcCodeCsv) <> "" Then
					apstrSumFcCodeCsv = apstrSumFcCodeCsv & ","
				End If
				apstrSumFcCodeCsv = apstrSumFcCodeCsv & apGyotai
			Else
			'上記以外の場合は、前回設定値を保持させておく
				apRankA = xWk_RankA		'Aランク
				apRankB = xWk_RankB		'Bランク
			End If
		Else
			xWk_DateF_F = apstrDateF_F
			xWk_DateT_T = apstrDateT_T
			xWk_RankA   = CStr(apRankA)
			xWk_RankB   = CStr(apRankB)
		End If
	Next
	
	'総合計のWk作成処理(総合計作成対象の場合のみ実行)
	Dim xTempSyuturyoku
	
	If CLng(apintSyuturyoku) <> 0 And xTotalFlg <> False Then
		xTempSyuturyoku = apintSyuturyoku
		
		'店舗明細+総合計の場合、総合計出力用にﾌﾗｸﾞを更新
		If CLng(apintSyuturyoku) = 2 Then
			apintOutKei = 2
			apintSyuturyoku = 1
		End If
		
		If Not(afWkCreate()) Then
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
		
		'総合計出力用に更新したﾌﾗｸﾞを戻す
		apintSyuturyoku = xTempSyuturyoku
	End If

	'出力区分:直営/FC別 And 出力内容:合計のみ And 対象FC店データが存在 の場合、FC店計を登録する
	If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 And CStr(apstrSumFcCodeCsv) <> "" Then
		'FC店計フラグをセット
		apblnSumFcCodeFlg = True
		'FC企業CDをセット
		apGyotai = apstrSumFcCodeCsv
		If xKikanChkFlg <> False And xRankChkFlg <> False Then
			'ワーク作成
			If Not(afWkCreate()) Then
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If
		End If
	End If

	'PDF出力時、1件もINSERT対象がない場合は、ﾃﾞｰﾀ無しｴﾗｰで終了
	If Not(apDataFlg) And CLng(apintDispMode) <> P_CON_MEISAI Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	'ﾗﾝｸ・合計値の設定
	If apDataFlg = True Then
		If Not afWkUpdate() Then	'※以前の処理はレスポンスが悪いため、処理改善。元の関数はafWkUpdate_()としています。
			Exit Function
		End If
	
		If Not afWkTotalUpdate() Then
			Exit Function
		End If
	End If
	
	afCreateWkPrepare = True
	
End Function
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 対象日付ｹﾞｯﾄ
'*  引数　　　: なし
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
Dim xChkFrom			'月度（年度）チェック用日付FROM
Dim xChkTo				'月度（年度）チェック用日付TO
Dim xDateF_F			'明細対象期間FROM(日付)
Dim xDateF_T			'明細対象期間FROM_To(日付)
Dim xDateT_F			'明細対象期間TO_From(日付)
Dim xDateT_T			'明細対象期間TO(日付)

Dim xYearF
Dim xMonthF
Dim xDateF
Dim xYearT
Dim xMonthT
Dim xDateT

	'引数より対象期間を取得
	xYearF       = Request("TaisyoFrom_Year")	'年
	xMonthF      = Request("TaisyoFrom_Month")	'月
	xDateF       = Request("TaisyoFrom_Day")	'日 
	xYearT       = Request("TaisyoTo_Year")	'年
	xMonthT      = Request("TaisyoTo_Month")	'月
	xDateT       = Request("TaisyoTo_Day")		'日

	afGetHiduke = false		'戻り値初期化
	apstrHeader = ""
	
	'◇ 対象期間を設定する ◇
	select case apintJyoken
	case 1
	'----- 年度指定 -----
		'①明細対象期間FROM
		apstrDateF = xYearF
		call csChangeNendo(apstrDateF,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg),xDateF_F,xDateF_T)
		
		'②明細対象期間TO -> "範囲"の場合のみ
		if CLng(apintTaishoHani) = 2 then
			apstrDateT = xYearT
			call csChangeNendo(apstrDateT,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg),xDateT_F,xDateT_T)
		else
			'対象期間ヘッダ(単日)
			apstrDateT = apstrDateF
			xDateT_F = xDateF_F
			xDateT_T = xDateF_T
		end if
		
		if CLng(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = "対象年  ： "
		end if
		
		'FROMとTOが同じ日付なら、"～" を表示しない
		if apstrDateT = apstrDateF then
			apstrHeader = apstrHeader & Left(apstrDateF,4) & "年度"  
		else
			apstrHeader = apstrHeader & Left(apstrDateF,4) & "年度" & _
					      " ～ " & Left(apstrDateT,4) & "年度" 
		end if
		
		'～年～月～日を付与
		apstrHeader = apstrHeader & "　" _
								  & Format(xDateF_F, "yyyy年mm月dd日") & "～" _
								  & Format(xDateT_T, "yyyy年mm月dd日")
	case 2
	'----- 月度指定 ------
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF
		call csGetGetudoDate(apstrDateF,CLng(apstrKessanD),CLng(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO -> "範囲"の場合のみ
		if CLng(apintTaishoHani) = 2 then
			apstrDateT = xYearT & "/" & xMonthT
			call csGetGetudoDate(apstrDateT,CLng(apstrKessanD),CLng(apintGetudoFlg),xDateT_F,xDateT_T)
		else
			'単日
			apstrDateT = apstrDateF
			xDateT_F = xDateF_F
			xDateT_T = xDateF_T
		end if
		
		if CLng(apintDispMode) <> P_CON_MEISAI then
			apstrHeader = "対象月  ： "
		end if
		
		'FROMとTOが同じ日付なら、"～" を表示しない
		if apstrDateT = apstrDateF then
			apstrHeader = apstrHeader & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月度" 
		else
			apstrHeader = apstrHeader & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月度" & _
						  " ～ " 			  
			apstrHeader = apstrHeader & _
					      Left(apstrDateT,4) & "年" & _
					      Mid(apstrDateT,6,2) & "月度"	 
		end if
		
		'～年～月～日を付与
		apstrHeader = apstrHeader & "　" _
								  & Format(xDateF_F, "yyyy年mm月dd日") & "～" _
								  & Format(xDateT_T, "yyyy年mm月dd日")
	case 3
	'----- 日指定 -----
		'①明細対象期間FROM
		apstrDateF = xYearF & "/" & xMonthF & "/" & xDateF
		'②明細対象期間TO -> "範囲"の場合のみ
		if CLng(apintTaishoHani) = 2 then
			apstrDateT = xYearT & "/" & xMonthT & "/" & xDateT
			xChkFrom = cfChangeNengetudo(apstrDateF,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg))
			xChkTo = cfChangeNengetudo(apstrDateT,CLng(apstrKessanM),CLng(apstrKessanD),CLng(apintNendoFlg),CLng(apintGetudoFlg))
		
			'対象期間ヘッダ
			'FROM～TOが同じ日は、曜日も表示する
			if apstrDateF = apstrDateT then
				if CLng(apintDispMode) <> P_CON_MEISAI then
					apstrHeader = "対象日  ： "
				end if
				apstrHeader = apstrHeader & _
							  Left(apstrDateF,4) & "年" & _
							  Mid(apstrDateF,6,2) & "月" & _
							  Right(apstrDateF,2) & "日" & _
							  " " & _
							  afGetWeekDay(apstrDateF)
			else
				if CLng(apintDispMode) <> P_CON_MEISAI then
					apstrHeader = "対象日  ： "
				end if
				apstrHeader = apstrHeader & _
							  Left(apstrDateF,4) & "年" & _
							  Mid(apstrDateF,6,2) & "月" & _
							  Right(apstrDateF,2) & "日" & _
							  " ～ " & _
							  Left(apstrDateT,4) & "年" & _
							  Mid(apstrDateT,6,2) & "月" & _
							  Right(apstrDateT,2) & "日"
			end if
		else
			apstrDateT = apstrDateF
			if CLng(apintDispMode) <> P_CON_MEISAI then
				apstrHeader = "対象日  ： "
			end if
			apstrHeader = apstrHeader & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(apstrDateF)
		end if	
	end select
	
	if xDateF_F <> apstrDateF_F and apstrDateF_F <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	if xDateT_T <> apstrDateT_T and apstrDateT_T <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	
	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	
	if CLng(apintTaishoHani) <> 1 then
		'範囲指定の場合
		apstrDateT_F = xDateT_F
		apstrDateT_T = xDateT_T
	else
		'単日指定の場合･･･FROMと同じ値をセット
		apstrDateT_F = xDateF_F
		apstrDateT_T = xDateF_T
	end if
	
	afGetHiduke = true		'戻り値初期化

end function
%>

<%
Function afWkCreate()
'************************************************************************
'*  関数名　　: Function afWkCreate()
'*  機能概要　: ワーク登録処理
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*          　　　: Rev 14.11.6 件数が多い時の不具合対応 by　Yamamuchi
'************************************************************************
Dim xSql				'SQL
Dim xTblNm				'ﾃｰﾌﾞﾙ名(日別 or 月別)
Dim xWhereDate			
Dim xField
Dim xSelTblNm			'ﾃｰﾌﾞﾙ名(地区 or 業態)
Dim xTenpoMSQL			'対象店舗絞込みｻﾌﾞｸｴﾘ
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R '企業名称R
Dim xstrJoinSql			'帳票表示設定情報取得用の結合SQL
Dim xstrItemTenpoNM		'表示項目名_店舗名称(但し、合計/総合計の場合は店舗名は出力しない)
Dim xstrJoinTblNm		'結合JOIN先テーブル名称

On Error Resume Next

	afWkCreate = False

	'登録件数の初期化
	aplngWkRecCount = ccur(0)

	If CLng(apintOutKei)=1 Then
	'★出力内容:店舗明細★
		xstrJoinTblNm = "WK_ﾒﾆｭｰ"
	Else
	'★出力内容:合計のみ★
 		xstrJoinTblNm = "M_店舗"
	End If

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, xstrJoinTblNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPgID)
		Exit Function
	End If

	'検索条件によって使用ﾌｧｲﾙを変更する
	If CLng(apintJyoken) = 3 Then
		xTblNm     = "A_日別ﾒﾆｭｰF"
		xWhereDate ="売上日"
	Else
		xTblNm     = "A_月別ﾒﾆｭｰF"
		If CLng(apintJyoken) = 1 Then
			xWhereDate ="売上年度"
		Else
			xWhereDate ="売上年月"
		End If
	End If

	'項目を設定
	Select Case CLng(apintTenpoTan)
		Case 1
			xField = "地区"
		Case 2
			xField = "業態"
		Case 3
			xField = "店舗"
		Case 4
			xField = apstrCommonFcSql
	End Select

	
	'店舗絞込み(ｻﾌﾞｸｴﾘ)
	If CLng(apintOutKei) = 2 Then
	'★出力内容:合計のみ★
		'合計、総合計の場合はここで帳票表示設定情報のJOIN
		xTenpoMSQL = " (SELECT M_店舗.* "
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoCD_L   & "  企業CDL"
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoNM_L   & "  企業名称L"
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoDisp_R & "  企業名称R"
		xTenpoMSQL = xTenpoMSQL & "  FROM M_店舗 "
		xTenpoMSQL = xTenpoMSQL & " INNER JOIN ("
		'店舗別総合計の場合、企業選択無し総合計の場合は企業を絞らない(ｼﾞｰｻﾞｰ対応)
		If CLng(apintSyuturyoku) = 1 Then
			If Request("selKigyoList") <> "0" Then
				xTenpoMSQL = xTenpoMSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrTenpoData)
			Else
				xTenpoMSQL = xTenpoMSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, 0, apstrTenpoData)
			End If
		Else
			xTenpoMSQL = xTenpoMSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrTenpoData)
		End If
		xTenpoMSQL = xTenpoMSQL & "            ) WK_選択店舗 "
		xTenpoMSQL = xTenpoMSQL & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
		xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		xTenpoMSQL = xTenpoMSQL & xstrJoinSql
	Else
	'★出力内容:店舗明細★
		xTenpoMSQL = " (SELECT M_店舗.* FROM M_店舗 "
		xTenpoMSQL = xTenpoMSQL & " INNER JOIN ("
		xTenpoMSQL = xTenpoMSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrTenpoData)
		xTenpoMSQL = xTenpoMSQL & "            ) WK_選択店舗 "
		xTenpoMSQL = xTenpoMSQL & "    ON M_店舗.企業CD = WK_選択店舗.企業CD "
		xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	End If
	'地区の場合は地区で、業態の場合は業態で絞り込む
	If CLng(apintTenpoTan) = 1 Or CLng(apintTenpoTan) = 2 Then
	'★出力区分:地区別 / 業態別★
		If CStr(apstrSelMeisai) <> "0" Then
			xTenpoMSQL = xTenpoMSQL & " INNER JOIN "
			xTenpoMSQL = xTenpoMSQL & "       (SELECT 企業CD," & xField & "CD "
			xTenpoMSQL = xTenpoMSQL & "          FROM M_" & xField
			xTenpoMSQL = xTenpoMSQL & "         WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_" & xField & ".企業CD),8)+RIGHT('000' + CONVERT(VARCHAR," & xField & "CD),4)) IN (" & apstrSelMeisai & ")"
			xTenpoMSQL = xTenpoMSQL & "       ) M_" & xField
			xTenpoMSQL = xTenpoMSQL & "    ON M_店舗.企業CD = M_" & xField & ".企業CD "
			xTenpoMSQL = xTenpoMSQL & "   AND M_店舗." & xField & "CD = M_" & xField & "." & xField & "CD "
		End If
	End If
	'WHERE句
	If CLng(apintSyuturyoku) = 1 Then
	'★出力内容:総合計★
		xTenpoMSQL = xTenpoMSQL & ") WK_店舗TBL " '総合計
	Else
	'★出力内容:店舗明細 / 店舗明細＋総合計★
		Select Case CLng(apintTenpoTan) '地区・店舗明細のとき(同地区・別業態のパターンを考慮し、業態CDでも絞る)
			Case 1
			'★出力区分:地区別★
				If CLng(apintOutKei) = 1 Then
				'★出力内容:店舗明細★
					xTenpoMSQL = xTenpoMSQL & " WHERE M_店舗.地区CD = " & apGyotai 
					xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.業態CD = " & apDmyGyotai & ") WK_店舗TBL "
				Else
				'★出力内容:合計のみ★
					xTenpoMSQL = xTenpoMSQL & " WHERE M_店舗.地区CD = " & apGyotai  & ") WK_店舗TBL "
				End If
			Case 4
			'★出力区分:直営/FC別★
				If CLng(apintOutKei) = 1 Then
				'★出力内容:店舗明細★
					xTenpoMSQL = xTenpoMSQL & " WHERE " & xField & " = " & apGyotai 
					xTenpoMSQL = xTenpoMSQL & "   AND M_店舗.業態CD  = " & apDmyGyotai & ") WK_店舗TBL "
				Else
				'★出力内容:合計のみ★
					xTenpoMSQL = xTenpoMSQL & " WHERE " & xField & " IN ( " & apGyotai  & " ) ) WK_店舗TBL "
				End If
			Case Else
			'★出力区分:業態別 / 店舗別★
				xTenpoMSQL = xTenpoMSQL & " WHERE M_店舗.業態CD = " & apGyotai & ") WK_店舗TBL "
		End Select
	End If
	
	'----------------------------------------------
	'　WKデータ登録SQL作成
	'----------------------------------------------
	xSql = "INSERT INTO SVA_ABC分析 ( "
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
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
	xSql = xSql & ",順位"
	xSql = xSql & " )"
	'SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSystemDate & "'"
	If CLng(apintSyuturyoku) <> 1 Then
	'★出力内容:店舗明細 / 店舗明細＋総合計★
		xSql = xSql & "," & apstrSelKigyoCd
	Else
	'★出力内容:総合計★
		xSql = xSql & ",99999999"
	End If
	If CLng(apintOutKei) = 1 Then
	'★出力内容:店舗明細★
		xSql = xSql & ", " & xstrItemKigyoCD_L   & "  企業CDL"
		xSql = xSql & ", " & xstrItemKigyoNM_L   & "  企業名称L"
		xSql = xSql & ", " & xstrItemKigyoDisp_R & "  企業名称R"
		xSql = xSql & ", WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "," & xstrItemTenpoNM & " 店舗名称 "
	Else
	'★出力内容:合計のみ★
		xSql = xSql & ", WK_ﾒﾆｭｰ.企業CDL"
		xSql = xSql & ", WK_ﾒﾆｭｰ.企業名称L"
		'総合計時、企業名称Rは空(表示必要がないため)
		If CLng(apintSyuturyoku) = 1 Then
		'★出力内容:総合計★
			xSql = xSql & ", ''"
		Else
			xSql = xSql & ", WK_ﾒﾆｭｰ.企業名称R"
		End If
		xSql = xSql & ", WK_ﾒﾆｭｰ.店舗CD "
		xSql = xSql & ", WK_ﾒﾆｭｰ.店舗名称"
	End If
	If CLng(apintTenpoTan) < 3 Then
	'★出力区分:地区別 / 業態別★
		xSql = xSql & ", M_" & xField & "." & xField & "CD "
		xSql = xSql & ", M_" & xField & "." & xField & "名称 "
	ElseIf CLng(apintTenpoTan) = 4 Then
	'★出力区分:直営/FC別★
		If Not apblnSumFcCodeFlg Then
			xSql = xSql & ", WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD AS FCｵｰﾅｰ企業CD "
			xSql = xSql & ", CASE WHEN WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD = " & P_CON_FC_CHOKUEI & " THEN '直営店' "
			xSql = xSql & "       WHEN WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD = " & P_CON_FC_NONE & " THEN '企業設定なし' "
			xSql = xSql & "       ELSE M_企業.企業略称 "
			xSql = xSql & "  END "
			If CLng(apintOutKei) = 2 Then
				xSql = xSql & " + '計' "
			End If
			xSql = xSql & " AS FCｵｰﾅｰ企業名称 "
		Else
		'FC店計の場合
			xSql = xSql & ", " & P_CON_FC_ALL & " AS FCｵｰﾅｰ企業CD "
			xSql = xSql & ", 'ＦＣ店計' AS FCｵｰﾅｰ企業名称 "
		End If
	Else
	'★出力区分:店舗別★
		xSql = xSql & ", 0 "
		xSql = xSql & ", '' "
	End If
	If CLng(apintJyoken) = 3 And apstrDateF = apstrDateT And CLng(apintOutKei) = 1 Then
	'★対象期間:日 And From日付=To日付 And 出力内容:店舗明細★
		xSql = xSql & ", WK_天候.天候 "
	Else
		xSql = xSql & ", 0 天候 "
	End If
	If CLng(apintPrevTani) = 3 Then
	'★出力パターン:グループ別★
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
		xSql = xSql & ", RTrim(WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey) "
	Else
	'★出力パターン:メニュー別 / 部門別★
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
		xSql = xSql & ", WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称 "
		xSql = xSql & ", RTrim(WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key) "
	End If
	xSql = xSql & ", ﾒﾆｭｰCD "
	xSql = xSql & ", ﾒﾆｭｰ名称 "
	xSql = xSql & ", 数量 "
	xSql = xSql & ", 売価金額 "
	xSql = xSql & ", 原価金額 "
	xSql = xSql & ", 粗利"
	xSql = xSql & ", WK_合計.数量計 "
	xSql = xSql & ", WK_合計.売価計 "
	xSql = xSql & ", WK_合計.原価計 "
	xSql = xSql & ", WK_合計.粗利計 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ","  & apRankA
	xSql = xSql & ","  & apRankB
	xSql = xSql & ",'" & apstrDateF_F & "'"
	xSql = xSql & ",'" & apstrDateT_T & "'"
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 0 "
	xSql = xSql & ", 'N' "
	xSql = xSql & ", 0 "
	'FROM
	If CLng(apintOutKei) = 1 Then
	'★出力内容:店舗明細★
		If apstrZeinukiKbn = "1" Then
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD "
			xSql = xSql & "            , WK_店舗TBL.店舗CD "
			xSql = xSql & "            , WK_店舗TBL.店舗名称 "
			xSql = xSql & "            , SUM(数量) AS 数量"
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			If CLng(apintJyoken) = 3 Then
			'★対象期間:日★
				xSql = xSql & "        , SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			Else
			'★対象期間:年度 / 月度★
				xSql = xSql & "        , SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			End If
		Else
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD "
			xSql = xSql & "            , WK_店舗TBL.店舗CD "
			xSql = xSql & "            , WK_店舗TBL.店舗名称 "
			xSql = xSql & "            , SUM(数量) AS 数量 "
			xSql = xSql & "            , SUM(売価金額) AS 売価金額 "
		End If
		If CLng(apintTenpoTan) < 3 Then
		'★出力区分:地区別 / 業態別★
			xSql = xSql & "            , " & xField & "CD"
		ElseIf CLng(apintTenpoTan) = 4 Then
		'★出力区分:直営/FC別★
			If Not apblnSumFcCodeFlg Then
				xSql = xSql & "        , " & Replace(xField, "M_店舗.", "") & " AS FCｵｰﾅｰ企業CD "
			Else
			'FC店計
				xSql = xSql & "        , " & P_CON_FC_ALL & " AS FCｵｰﾅｰ企業CD "
			End If
		End If
	Else
	'★出力内容:合計のみ★
		If apstrZeinukiKbn = "1" Then
			'店舗総合計時
			If CLng(apintSyuturyoku) = 1 Then
			'★出力内容:総合計★
				xSql = xSql & " FROM (SELECT 99999999 AS 企業CD "
				xSql = xSql & "            , WK_店舗TBL.企業CDL "
				xSql = xSql & "            , WK_店舗TBL.企業名称L "
				xSql = xSql & "            , '' AS 企業名称R "
				xSql = xSql & "            , 99999 AS 店舗CD "
				xSql = xSql & "            , '' AS 店舗名称 "
				xSql = xSql & "            , SUM(数量) AS 数量"
			Else
				xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD "
				xSql = xSql & "            , WK_店舗TBL.企業CDL "
				xSql = xSql & "            , WK_店舗TBL.企業名称L "
				xSql = xSql & "            , WK_店舗TBL.企業名称R "
				xSql = xSql & "            , 99999 AS 店舗CD "
				xSql = xSql & "            , '' AS 店舗名称 "
				xSql = xSql & "            , SUM(数量) AS 数量 "
			End If
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			If CLng(apintJyoken) = 3 Then
			'★対象期間:日★
				xSql = xSql & "            , SUM(CASE WHEN 売上日   < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			Else
			'★対象期間:年度 / 月度★
				xSql = xSql & "            , SUM(CASE WHEN 売上年月 < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			End If
		Else
			If CLng(apintSyuturyoku) = 1 Then
			'★出力内容:総合計★
				xSql = xSql & " FROM (SELECT 99999999 AS 企業CD "
				xSql = xSql & "            , WK_店舗TBL.企業CDL "
				xSql = xSql & "            , WK_店舗TBL.企業名称L "
				xSql = xSql & "            , '' AS 企業名称R "
				xSql = xSql & "            , 99999 AS 店舗CD "
				xSql = xSql & "            , '' AS 店舗名称 "
				xSql = xSql & "            , SUM(数量) AS 数量 "
				xSql = xSql & "            , SUM(売価金額) AS 売価金額 "
			Else
				xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD "
				xSql = xSql & "            , WK_店舗TBL.企業CDL "
				xSql = xSql & "            , WK_店舗TBL.企業名称L "
				xSql = xSql & "            , WK_店舗TBL.企業名称R "
				xSql = xSql & "            , 99999 AS 店舗CD "
				xSql = xSql & "            , '' AS 店舗名称 "
				xSql = xSql & "            , SUM(数量) AS 数量 "
				xSql = xSql & "            , SUM(売価金額) AS 売価金額 "
			End If
		End If
		If CLng(apintSyuturyoku) <> 1 Then
			If CLng(apintTenpoTan) < 3 Then
			'★出力区分:地区別 / 業態別★
			xSql = xSql & "                , WK_店舗TBL." & xField & "CD"
			Else
			'★出力区分:直営/FC別★
				If Not apblnSumFcCodeFlg Then
					xSql = xSql & "        , " & Replace(xField, "M_店舗.", "") & " AS FCｵｰﾅｰ企業CD "
				Else
				'FC店計
					xSql = xSql & "        , " & P_CON_FC_ALL & " AS FCｵｰﾅｰ企業CD "
				End If
			End If
		End If
	End If
	If apstrZeinukiKbn = "1" Then
		'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
		If CLng(apintJyoken) = 3 Then
		'★対象期間:日★
			xSql = xSql & "                , SUM(原価金額) 原価金額 "
			xSql = xSql & "                , SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利 "
			xSql = xSql & "                , ﾒﾆｭｰCD "
			xSql = xSql & "                , ﾒﾆｭｰ名称 "
		Else
		'★対象期間:年度 / 月度★
			xSql = xSql & "                , SUM(原価金額) 原価金額 "
			xSql = xSql & "                , SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利 "
			xSql = xSql & "                , ﾒﾆｭｰCD "
			xSql = xSql & "                , ﾒﾆｭｰ名称 "
		End If
	Else
		xSql = xSql & "                    , SUM(原価金額) 原価金額 "
		xSql = xSql & "                    , SUM(売価金額)-SUM(原価金額) 粗利 "
		xSql = xSql & "                    , ﾒﾆｭｰCD "
		xSql = xSql & "                    , ﾒﾆｭｰ名称 "
	End If
	Select Case CLng(apintPrevTani)
	'★出力パターン★
		Case 2
			' 部門別
			xSql = xSql & "                , ﾒﾆｭｰ部門CD "
			xSql = xSql & "                , ﾒﾆｭｰ部門名称 "
			xSql = xSql & "                , RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8) + ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key "
		Case 3
			' グループ別
			xSql = xSql & "                , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
			xSql = xSql & "                , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
			xSql = xSql & "                , RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),8) + ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ﾒﾆｭｰｸﾞﾙｰﾌﾟKey "
		Case Else
			' メニュー別
			xSql = xSql & "                , ﾒﾆｭｰ部門CD "
			xSql = xSql & "                , ﾒﾆｭｰ部門名称 "
			xSql = xSql & "                , '0' ﾒﾆｭｰ部門Key "
	End Select
	'過去実績の参照に対応
	xSql = xSql & "                    FROM "
	'店舗別総合計の場合、企業選択無し総合計の場合は企業を絞らない(ｼﾞｰｻﾞｰ対応)
	If CLng(apintSyuturyoku) = 1 Then
	'★出力内容:総合計★
		If Request("selKigyoList") <> "0" Then
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
		Else
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,0,apstrTenpoData,"",false)
		End If
	Else
	'★出力内容:店舗明細 / 店舗明細＋総合計★
		xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
	End If
	xSql = xSql & "                   INNER JOIN " & xTenpoMSQL
	xSql = xSql & "                      ON " & xTblNm & ".企業CD = WK_店舗TBL.企業CD"
	xSql = xSql & "                     AND " & xTblNm & ".店舗CD = WK_店舗TBL.店舗CD"
	'対象期間が単日か範囲かで取得条件を変える
	If CLng(apintTaishoHani) = 1 Then '単日
		xSql = xSql & "               WHERE " & xTblNm & "." & xWhereDate & " = '" & apstrDateF & "'"
	Else
		xSql = xSql & "               WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	End If
	xSql = xSql & "                     AND 数量 <> 0 "
	If CLng(apintOutKei) = 1 Then
	'★出力内容:店舗明細★
		If CLng(apintTenpoTan) = 3 Then
		'★出力区分:店舗別★
			If CLng(apintPrevTani) = 3 Then
			'★出力パターン:グループ別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.店舗CD "
				xSql = xSql & "              , WK_店舗TBL.店舗名称 "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
				xSql = xSql & "      ) WK_ﾒﾆｭｰ "
			Else
			'★出力パターン:メニュー別 / 部門別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.店舗CD "
				xSql = xSql & "              , WK_店舗TBL.店舗名称 "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰ部門CD "
				xSql = xSql & "              , ﾒﾆｭｰ部門名称 "
				xSql = xSql & "      ) WK_ﾒﾆｭｰ "
			End If
		Else
		'★出力区分:地区別 / 業態別 / 直営/FC別★
			If CLng(apintPrevTani) = 3 Then
			'★出力パターン:グループ別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.店舗CD "
				xSql = xSql & "              , WK_店舗TBL.店舗名称 "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
				If CLng(apintTenpoTan) <> 4 Then
				'★出力区分:地区別 / 業態別★
					xSql = xSql & "          , " & xField & "CD "
				Else
				'★出力区分:直営/FC別★
					If Not apblnSumFcCodeFlg Then
						xSql = xSql & "      , " & Replace(xField, "M_店舗.", "")
					Else
					'FC店計
					End If
				End If
				xSql = xSql & "      ) WK_ﾒﾆｭｰ "
			Else
			'★出力パターン:メニュー別 / 部門別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.店舗CD "
				xSql = xSql & "              , WK_店舗TBL.店舗名称 "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰ部門CD "
				xSql = xSql & "              , ﾒﾆｭｰ部門名称 "
				If CLng(apintTenpoTan) <> 4 Then
				'★出力区分:地区別 / 業態別★
					xSql = xSql & "          , " & xField & "CD "
				Else
				'★出力区分:直営/FC別★
					If Not apblnSumFcCodeFlg Then
						xSql = xSql & "      , " & Replace(xField, "M_店舗.", "")
					Else
					'FC店計
					End If
				End If
				xSql = xSql & "      ) WK_ﾒﾆｭｰ "
			End If
		End If
	Else
	'★出力内容:合計のみ★
		If CLng(apintTenpoTan) = 3 Then
		'★出力区分:店舗別★
			If CLng(apintPrevTani) = 3 Then 
			'★出力パターン:グループ別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.企業CDL "
				xSql = xSql & "              , WK_店舗TBL.企業名称L "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
			Else
			'★出力パターン:メニュー別 / 部門別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.企業CDL "
				xSql = xSql & "              , WK_店舗TBL.企業名称L "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰ部門CD "
				xSql = xSql & "              , ﾒﾆｭｰ部門名称 "
			End If
		Else
		'★出力区分:地区別 / 業態別★
			If CLng(apintPrevTani) = 3 Then
			'★出力パターン:グループ別★
				'ｸﾞﾙｰﾌﾟ合計
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.企業CDL "
				xSql = xSql & "              , WK_店舗TBL.企業名称L "
				xSql = xSql & "              , WK_店舗TBL.企業名称R "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
				xSql = xSql & "              , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
			Else
			'★出力パターン:メニュー別 / 部門別★
				xSql = xSql & "       GROUP BY WK_店舗TBL.企業CD "
				xSql = xSql & "              , WK_店舗TBL.企業CDL "
				xSql = xSql & "              , WK_店舗TBL.企業名称L "
				xSql = xSql & "              , WK_店舗TBL.企業名称R "
				xSql = xSql & "              , ﾒﾆｭｰCD "
				xSql = xSql & "              , ﾒﾆｭｰ名称 "
				xSql = xSql & "              , ﾒﾆｭｰ部門CD "
				xSql = xSql & "              , ﾒﾆｭｰ部門名称 "
			End If
		End If
		If CLng(apintSyuturyoku) <> 1 Then
		'★出力内容:合計のみ★
			If CLng(apintTenpoTan) <> 4 Then
			'★出力区分:地区別 / 業態別★
				xSql = xSql & "              , WK_店舗TBL." & xField & "CD" 
			Else
			'★出力区分:直営/FC別★
				If Not apblnSumFcCodeFlg Then
					xSql = xSql & "          , " & Replace(xField, "M_店舗.", "")
				Else
				'FC店計
				End If
			End If
		End If
		xSql = xSql & "              ) WK_ﾒﾆｭｰ"
	End If
	'JOIN(地区/業態)
	If CLng(apintTenpoTan) < 3 Then
	'★出力区分:地区別 / 業態別★
		xSql = xSql & "   LEFT JOIN M_" & xField
		xSql = xSql & "     ON M_" & xField & ".企業CD = WK_ﾒﾆｭｰ.企業CD"
		xSql = xSql & "    AND M_" & xField & "." & xField & "CD = WK_ﾒﾆｭｰ." & xField & "CD"
	ElseIf CLng(apintTenpoTan) =4 Then
	'★出力区分:直営/FC別★
		xSql = xSql & "   LEFT JOIN M_企業 "
		xSql = xSql & "     ON M_企業.企業CD = WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD "
	End If
	'JOIN(天候)
	If CLng(apintJyoken) = 3 And apstrDateF = apstrDateT And CLng(apintOutKei) = 1 Then
	'★対象期間:日 And From日付=To日付 And 出力内容:店舗明細★
		xSql = xSql & "   LEFT JOIN (SELECT A_日別売上F.企業CD "
		xSql = xSql & "                   , A_日別売上F.店舗CD "
		xSql = xSql & "                   , 天候 "
		'FROM A_日別売上F"
		xSql = xSql & "                FROM "
		'店舗別総合計の場合、企業選択無し総合計の場合は企業を絞らない(ｼﾞｰｻﾞｰ対応)
		If CLng(apintSyuturyoku) = 1 Then
		'★出力内容:総合計★
			If Request("selKigyoList") <> "0" Then
				xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
			Else
				xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,0,apstrTenpoData,"",false)
			End If
		Else
		'★出力内容:店舗明細 / 店舗明細＋総合計★
			xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F",apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
		End If
		xSql = xSql & "               INNER JOIN " & xTenpoMSQL
		xSql = xSql & "                  ON A_日別売上F.企業CD = WK_店舗TBL.企業CD "
		xSql = xSql & "                 AND A_日別売上F.店舗CD = WK_店舗TBL.店舗CD "
		xSql = xSql & "               WHERE 売上日 = '" & apstrDateF & "' "
		xSql = xSql & "             ) WK_天候 "
		xSql = xSql & "     ON WK_ﾒﾆｭｰ.企業CD = WK_天候.企業CD "
		xSql = xSql & "    AND WK_ﾒﾆｭｰ.店舗CD = WK_天候.店舗CD "
	End If
	'JOIN(売上計)
	If CLng(apintOutKei) = 1 Then
	'★出力内容:店舗明細★
		If apstrZeinukiKbn = "1" Then
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			If CLng(apintJyoken)=3 Then
				xSql = xSql & " INNER JOIN (SELECT WK_店舗TBL.企業CD "
				xSql = xSql & "                  , WK_店舗TBL.店舗CD "
				xSql = xSql & "                  , SUM(数量) AS 数量計 "
				xSql = xSql & "                  , SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) AS 売価計 "
			Else
				xSql = xSql & " INNER JOIN (SELECT WK_店舗TBL.企業CD "
				xSql = xSql & "                  , WK_店舗TBL.店舗CD "
				xSql = xSql & "                  , SUM(数量) AS 数量計 "
				xSql = xSql & "                  , SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) AS 売価計 "
			End If
		Else
			xSql = xSql & "     INNER JOIN (SELECT WK_店舗TBL.企業CD "
			xSql = xSql & "                      , WK_店舗TBL.店舗CD "
			xSql = xSql & "                      , SUM(数量) AS 数量計 "
			xSql = xSql & "                      , SUM(売価金額) AS 売価計 "
		End If
	Else
	'★出力内容:合計のみ★
		If apstrZeinukiKbn = "1" Then
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			If CLng(apintJyoken) = 3 Then
			'★対象期間:日★
				If CLng(apintSyuturyoku) = 1 Then
				'★出力内容:総合計★
					'店舗総合計時
					xSql = xSql & " INNER JOIN (SELECT 99999999 AS 企業CD "
					xSql = xSql & "                  , WK_店舗TBL.企業CDL "
					xSql = xSql & "                  , WK_店舗TBL.企業名称L "
					xSql = xSql & "                  , '' AS 企業名称R "
				Else
					'地区別・業態別合計
					xSql = xSql & " INNER JOIN (SELECT WK_店舗TBL.企業CD "
					xSql = xSql & "                  , WK_店舗TBL.企業CDL "
					xSql = xSql & "                  , WK_店舗TBL.企業名称L "
					xSql = xSql & "                  , WK_店舗TBL.企業名称R "
				End If
				xSql = xSql & "                      , 99999 店舗CD "
				xSql = xSql & "                      , SUM(数量) AS 数量計 "
				xSql = xSql & "                      , SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) AS 売価計 "
			Else
			'★対象期間:年度 / 月度★
				If CLng(apintSyuturyoku) = 1 Then
				'★出力内容:総合計★
					'店舗総合計時
					xSql = xSql & " INNER JOIN (SELECT 99999999 AS 企業CD "
					xSql = xSql & "                  , WK_店舗TBL.企業CDL "
					xSql = xSql & "                  , WK_店舗TBL.企業名称L "
					xSql = xSql & "                  , '' AS 企業名称R "
				Else
					'地区別・業態別合計
					xSql = xSql & " INNER JOIN (SELECT WK_店舗TBL.企業CD "
					xSql = xSql & "                  , WK_店舗TBL.企業CDL "
					xSql = xSql & "                  , WK_店舗TBL.企業名称L "
					xSql = xSql & "                  , WK_店舗TBL.企業名称R "
				End If
				xSql = xSql & "                      , 99999 AS 店舗CD "
				xSql = xSql & "                      , SUM(数量) AS 数量計 "
				xSql = xSql & "                      , SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) AS 売価計 "
			End If									
		Else
			If CLng(apintSyuturyoku) = 1 Then
			'★出力内容:総合計★
				'店舗総合計時
				xSql = xSql & "     INNER JOIN (SELECT 99999999 AS 企業CD "
				xSql = xSql & "                      , WK_店舗TBL.企業CDL "
				xSql = xSql & "                      , WK_店舗TBL.企業名称L "
				xSql = xSql & "                      , '' AS 企業名称R "
			Else
				'地区別・業態別合計
				xSql = xSql & "     INNER JOIN (SELECT WK_店舗TBL.企業CD "
				xSql = xSql & "                      , WK_店舗TBL.企業CDL "
				xSql = xSql & "                      , WK_店舗TBL.企業名称L "
				xSql = xSql & "                      , WK_店舗TBL.企業名称R "
			End If
			xSql = xSql & "                          , 99999 AS 店舗CD "
			xSql = xSql & "                          , SUM(数量) AS 数量計 "
			xSql = xSql & "                          , SUM(売価金額) AS 売価計 "
		End If
	End If
	If apstrZeinukiKbn = "1" Then
		If CLng(apintJyoken) = 3 Then
		'★対象期間:日★
			xSql = xSql & "                          , SUM(原価金額) AS 原価計 "
			xSql = xSql & "                          , SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) AS 粗利計 "
		Else
			xSql = xSql & "                          , SUM(原価金額) AS 原価計 "
			xSql = xSql & "                          , SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) AS 粗利計"
		End If
	Else
		xSql = xSql & "                              , SUM(原価金額) AS 原価計 "
		xSql = xSql & "                              , SUM(売価金額)-SUM(原価金額) AS 粗利計 "
	End If
	If CLng(apintTenpoTan) < 3 Then
	'★出力区分:地区別 / 業態別★
		xSql = xSql & "                              ," & xField & "CD"
	ElseIf CLng(apintTenpoTan) = 4 Then
	'★出力区分:直営/FC別★
		If Not apblnSumFcCodeFlg Then
			xSql = xSql & "                          , " & Replace(xField, "M_店舗.", "") & " AS FCｵｰﾅｰ企業CD "
		Else
		'FC店計
			xSql = xSql & "                          , " & P_CON_FC_ALL & " AS FCｵｰﾅｰ企業CD "
		End If
	End If
	Select Case CLng(apintPrevTani)
	'★出力パターン★
		Case 2
			' 部門別
			xSql = xSql & "                          , RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8)+ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key"
		Case 3
			' グループ別
			xSql = xSql & "                          , RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),8)+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ﾒﾆｭｰｸﾞﾙｰﾌﾟKey"
		Case Else
			' メニュー別
			xSql = xSql & "                          , '0' ﾒﾆｭｰ部門Key "
	End Select
	xSql = xSql & "                               FROM "
	'店舗別総合計の場合、企業を絞らない(ｼﾞｰｻﾞｰ対応)
	If CLng(apintSyuturyoku) = 1 Then
	'★出力内容:総合計★
		If Request("selKigyoList") <> "0" Then
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
		Else
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,0,apstrTenpoData,"",false)
		End If
	Else
	'★出力内容:店舗明細 / 店舗明細＋総合計★
		xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,apstrKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrTenpoData,"",false)
	End If
	xSql = xSql & "                              INNER JOIN " & xTenpoMSQL
	xSql = xSql & "                                 ON " & xTblNm & ".企業CD = WK_店舗TBL.企業CD "
	xSql = xSql & "                                AND " & xTblNm & ".店舗CD = WK_店舗TBL.店舗CD "
	'対象期間が単日か範囲かで取得条件を変える
	If CLng(apintTaishoHani) = 1 Then '単日
		xSql = xSql & "                          WHERE " & xTblNm & "." & xWhereDate & " = '" & apstrDateF & "'"
	Else
		xSql = xSql & "                          WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	End If
	If CLng(apintOutKei) = 1 Then
	'★出力内容:店舗明細★
		xSql = xSql & "                          GROUP BY WK_店舗TBL.企業CD "
		xSql = xSql & "                                 , WK_店舗TBL.店舗CD "
		If CLng(apintTenpoTan) < 3 Then
		'★出力区分:地区別 / 業態別★
			xSql = xSql & "                             ," & xField & "CD "
		ElseIf CLng(apintTenpoTan) = 4 Then
		'★出力区分:直営/FC別★
			If Not apblnSumFcCodeFlg Then
				xSql = xSql & "                         , " & Replace(xField, "M_店舗.", "")
			Else
			'FC店計
			End If
		End If
	Else
	'★出力内容:合計のみ★
		If CLng(apintSyuturyoku) = 1 Then
		'★出力内容:総合計★
			'店舗総合計時
			xSql = xSql & "                      GROUP BY WK_店舗TBL.企業CDL "
			xSql = xSql & "                             , WK_店舗TBL.企業名称L "
		Else
			'地区別・業態別合計
			xSql = xSql & "                      GROUP BY WK_店舗TBL.企業CD "
			xSql = xSql & "                             , WK_店舗TBL.企業CDL "
			xSql = xSql & "                             , WK_店舗TBL.企業名称L "
			xSql = xSql & "                             , WK_店舗TBL.企業名称R "
		End If
		If CLng(apintTenpoTan) < 3 Then
		'★出力区分:地区別 / 業態別★
			xSql = xSql & "                             ," & xField & "CD "
		ElseIf CLng(apintTenpoTan) = 4 Then
		'★出力区分:直営/FC別★
			If Not apblnSumFcCodeFlg Then
				xSql = xSql & "                         , " & Replace(xField, "M_店舗.", "")
			Else
			'FC店計
			End If
		End If
	End If
	Select Case CLng(apintPrevTani)
	'★出力パターン★
		Case 2
			' 部門別
			xSql = xSql & "                             , ﾒﾆｭｰ部門CD "
			xSql = xSql & "                             , ﾒﾆｭｰ部門名称 "
		Case 3
			' グループ別
			xSql = xSql & "                             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
			xSql = xSql & "                             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
		Case Else
			' メニュー別
	End Select
	xSql = xSql & "                            ) WK_合計 "
	xSql = xSql & "                    ON WK_ﾒﾆｭｰ.企業CD = WK_合計.企業CD "
	xSql = xSql & "                   AND WK_ﾒﾆｭｰ.店舗CD = WK_合計.店舗CD "
	If CLng(apintTenpoTan) < 3 Then
	'★出力区分:地区別 / 業態別★
		xSql = xSql & "               AND WK_ﾒﾆｭｰ." & xField & "CD = WK_合計." & xField & "CD "
	ElseIf CLng(apintTenpoTan) = 4 Then
	'★出力区分:直営/FC別★
		xSql = xSql & "               AND WK_ﾒﾆｭｰ.FCｵｰﾅｰ企業CD = WK_合計.FCｵｰﾅｰ企業CD "
	End If
	If CLng(apintPrevTani) = 3 Then
	'★出力パターン:グループ別★
		xSql = xSql & "               AND WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey = WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey "
	Else
	'★出力パターン:メニュー別 / 部門別★
		xSql = xSql & "               AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key = WK_合計.ﾒﾆｭｰ部門Key "
	End If
	If CLng(apintOutKei)=1 Then
		'明細の場合はここで帳票表示設定情報のJOIN
		xSql = xSql & xstrJoinSql
	End If
	
	'DB実行
	objConn.execute xSql, aplngWkRecCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
		apintError = SQL_NG
		Exit Function
	End If

	If aplngWkRecCount <> 0 Then
		apDataFlg = True
	End If

	afWkCreate = True

End Function
%>

<%
Function afWkUpdate()
'************************************************************************
'*  関数名　　: Function afWkUpdate()
'*  機能概要　: SVA_ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　: 以前の処理がレスポンス低下させていたので、処理改善。
'*  　　　　　: 元の処理はafWkUpdate_()に記載しています。
'*  更新履歴　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xIdx
Dim xTemp
Dim xTempData()

On Error Resume Next

	afWkUpdate = False


	'--------------------------------------------------------------------
	' 更新対象データ抽出
	'--------------------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT SESSIONID "
	xSql = xSql & "      , 作成日時 "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 地区業態CD "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , ﾒﾆｭｰ部門KEY "
	xSql = xSql & "   FROM SVA_ABC分析"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrSystemDate & "'"
	xSql = xSql & "  GROUP BY SESSIONID "
	xSql = xSql & "         , 作成日時 "
	xSql = xSql & "         , 企業CD "
	xSql = xSql & "         , 地区業態CD "
	xSql = xSql & "         , 店舗CD "
	xSql = xSql & "         , ﾒﾆｭｰ部門Key "
	xSql = xSql & "  ORDER BY 企業CD "
	xSql = xSql & "         , 地区業態CD "
	xSql = xSql & "         , 店舗CD "
	xSql = xSql & "         , ﾒﾆｭｰ部門Key "
	xResult = cfMkArraySearchData(xSql, xCnt, xTempData, False)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
	End Select


	Dim xOrder_1
	Dim xOrder_2
	Dim xOrder_3
	Dim xSumName
	Dim xOrderBy

	'表示順
	Select Case CLng(apintSort)
		Case 1	'金額順
			xOrder_1 = "売価金額"
			xOrder_2 = "数量"
			xOrder_3 = "粗利"
			xSumName = "合計金額"
		Case 2	'数量順
			xOrder_1 = "数量"
			xOrder_2 = "売価金額"
			xOrder_3 = "粗利"
			xSumName = "合計数量"
		Case 3	'粗利順
			xOrder_1 = "粗利"
			xOrder_2 = "数量"
			xOrder_3 = "売価金額"
			xSumName = "合計粗利"
	End Select
	'順位取得順
	xOrderBy = " ORDER BY " &   xOrder_1 & " DESC "
	xOrderBy = xOrderBy & "," & xOrder_2 & " DESC "
	xOrderBy = xOrderBy & "," & xOrder_3 & " DESC "
	xOrderBy = xOrderBy & ", ﾒﾆｭｰCD "
	xOrderBy = xOrderBy & ", ﾒﾆｭｰ名称 "


	'--------------------------------------------------------------------
	' 対象データ更新(売価・原価・原価率・構成比・累計比・ランク・順位)
	'--------------------------------------------------------------------
	For xIdx = 0 To xCnt-1
		'売価・原価・原価率・構成比・累計比・ランクの更新
		xSql = "UPDATE SVA_ABC分析 SET "
		xSql = xSql & "   売価   = WK_計算結果.売価 "
		xSql = xSql & " , 原価   = WK_計算結果.原価 "
		xSql = xSql & " , 原価率 = WK_計算結果.原価率 "
		xSql = xSql & " , 構成比 = WK_計算結果.構成比 "
		xSql = xSql & " , 累計比 = WK_計算結果.累計比 "
		xSql = xSql & " , ランク = CASE WHEN WK_計算結果.累計比 <= WK_計算結果.RANKA THEN 'A' "
		xSql = xSql & "                 ELSE CASE WHEN WK_計算結果.累計比 <= WK_計算結果.RANKB THEN 'B' "
		xSql = xSql & "                           ELSE 'C' "
		xSql = xSql & "                      END "
		xSql = xSql & "            END "
		xSql = xSql & "   FROM "
		xSql = xSql & " (SELECT SVA_ABC分析.SESSIONID"
		xSql = xSql & "       , SVA_ABC分析.作成日時 "
		xSql = xSql & "       , SVA_ABC分析.企業CD "
		xSql = xSql & "       , SVA_ABC分析.地区業態CD "
		xSql = xSql & "       , SVA_ABC分析.店舗CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.数量 = 0 THEN 0 ELSE SVA_ABC分析.売価金額/SVA_ABC分析.数量 END AS 売価 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.数量 = 0 THEN 0 ELSE SVA_ABC分析.原価金額/SVA_ABC分析.数量 END AS 原価 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.売価金額 = 0 THEN 0 ELSE SVA_ABC分析.原価金額/SVA_ABC分析.売価金額 END AS 原価率 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析." & xSumName & " = 0 THEN 0 ELSE SVA_ABC分析." & xOrder_1 & "/SVA_ABC分析." & xSumName & " * 100 END AS 構成比 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析." & xSumName & " = 0 "
		xSql = xSql & "              THEN 0 "
		xSql = xSql & "              ELSE ROUND(((SVA_ABC分析." & xOrder_1 & " + SUM(IsNull(TBL_構成比." & xOrder_1 & ",0)))/SVA_ABC分析." & xSumName & " * 100),1) END AS 累計比 "
		xSql = xSql & "       , SVA_ABC分析.RANKA "
		xSql = xSql & "       , SVA_ABC分析.RANKB "
		xSql = xSql & "    FROM SVA_ABC分析 "
		xSql = xSql & "    LEFT JOIN" 
		xSql = xSql & "         (SELECT SESSIONID "
		xSql = xSql & "               , 作成日時 "
		xSql = xSql & "               , 企業CD "
		xSql = xSql & "               , 地区業態CD "
		xSql = xSql & "               , 店舗CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門KEY "
		xSql = xSql & "               , ﾒﾆｭｰCD "
		xSql = xSql & "               , ﾒﾆｭｰ部門CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門名称 "
		xSql = xSql & "               , ﾒﾆｭｰ名称 "
		xSql = xSql & "               , 数量 "
		xSql = xSql & "               , 売価金額 "
		xSql = xSql & "               , 粗利 "
		xSql = xSql & "            FROM SVA_ABC分析 "
		xSql = xSql & "           WHERE SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "             AND 作成日時    = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & "             AND 企業CD      = "  & xTempData(2,xIdx)
		xSql = xSql & "             AND 地区業態CD  = "  & xTempData(3,xIdx)
		xSql = xSql & "             AND 店舗CD      = "  & xTempData(4,xIdx)
		xSql = xSql & "             AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & "         ) TBL_構成比 "
		xSql = xSql & "      ON SVA_ABC分析.SESSIONID   = TBL_構成比.SESSIONID "
		xSql = xSql & "     AND SVA_ABC分析.作成日時    = TBL_構成比.作成日時 "
		xSql = xSql & "     AND SVA_ABC分析.企業CD      = TBL_構成比.企業CD "
		xSql = xSql & "     AND SVA_ABC分析.地区業態CD  = TBL_構成比.地区業態CD "
		xSql = xSql & "     AND SVA_ABC分析.店舗CD      = TBL_構成比.店舗CD "
		xSql = xSql & "     AND SVA_ABC分析.ﾒﾆｭｰ部門KEY = TBL_構成比.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "     AND ( SVA_ABC分析." & xOrder_1 & " < TBL_構成比." & xOrder_1
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " < TBL_構成比." & xOrder_2 & " ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " < TBL_構成比." & xOrder_3 & " ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD > TBL_構成比.ﾒﾆｭｰCD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 > TBL_構成比.ﾒﾆｭｰ名称 ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 = TBL_構成比.ﾒﾆｭｰ名称 AND SVA_ABC分析.ﾒﾆｭｰ部門CD > TBL_構成比.ﾒﾆｭｰ部門CD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 = TBL_構成比.ﾒﾆｭｰ名称 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰ部門名称 > TBL_構成比.ﾒﾆｭｰ部門名称 ) "
		xSql = xSql & "         ) "
		xSql = xSql & "   WHERE SVA_ABC分析.SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "     AND SVA_ABC分析.作成日時    = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & "     AND SVA_ABC分析.企業CD      = "  & xTempData(2,xIdx)
		xSql = xSql & "     AND SVA_ABC分析.地区業態CD  = "  & xTempData(3,xIdx)
		xSql = xSql & "     AND SVA_ABC分析.店舗CD      = "  & xTempData(4,xIdx)
		xSql = xSql & "     AND SVA_ABC分析.ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & "   GROUP BY SVA_ABC分析.SESSIONID"
		xSql = xSql & "          , SVA_ABC分析.作成日時 "
		xSql = xSql & "          , SVA_ABC分析.企業CD "
		xSql = xSql & "          , SVA_ABC分析.地区業態CD "
		xSql = xSql & "          , SVA_ABC分析.店舗CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "          , SVA_ABC分析.数量 "
		xSql = xSql & "          , SVA_ABC分析.売価金額 "
		xSql = xSql & "          , SVA_ABC分析.原価金額 "
		xSql = xSql & "          , SVA_ABC分析." & xSumName
		xSql = xSql & "          , SVA_ABC分析." & xOrder_1
		xSql = xSql & "          , SVA_ABC分析.RANKA "
		xSql = xSql & "          , SVA_ABC分析.RANKB "
		xSql = xSql & " ) WK_計算結果 "
		xSql = xSql & " WHERE SVA_ABC分析.SESSIONID    = WK_計算結果.SESSIONID "
		xSql = xSql & "   AND SVA_ABC分析.作成日時     = WK_計算結果.作成日時 "
		xSql = xSql & "   AND SVA_ABC分析.企業CD       = WK_計算結果.企業CD "
		xSql = xSql & "   AND SVA_ABC分析.地区業態CD   = WK_計算結果.地区業態CD "
		xSql = xSql & "   AND SVA_ABC分析.店舗CD       = WK_計算結果.店舗CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門KEY  = WK_計算結果.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰCD       = WK_計算結果.ﾒﾆｭｰCD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門CD   = WK_計算結果.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門名称 = WK_計算結果.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ名称     = WK_計算結果.ﾒﾆｭｰ名称 "
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If
		If xTemp < 1 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(0, "afWkUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If

		'順位の更新
		xSql = "UPDATE SVA_ABC分析 SET "
		xSql = xSql & " 順位 = TBL_順位.順位 "
		xSql = xSql & "   FROM ( SELECT SESSIONID "
		xSql = xSql & "               , 作成日時 "
		xSql = xSql & "               , 企業CD "
		xSql = xSql & "               , 地区業態CD "
		xSql = xSql & "               , 店舗CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門KEY "
		xSql = xSql & "               , ﾒﾆｭｰCD "
		xSql = xSql & "               , ﾒﾆｭｰ部門CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門名称 "
		xSql = xSql & "               , ﾒﾆｭｰ名称 "
		xSql = xSql & "               , ROW_NUMBER() OVER( " & xOrderBy & " ) AS 順位 "
		xSql = xSql & "            FROM SVA_ABC分析 "
		xSql = xSql & "           WHERE SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "             AND 作成日時    = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & "             AND 企業CD      = "  & xTempData(2,xIdx)
		xSql = xSql & "             AND 地区業態CD  = "  & xTempData(3,xIdx)
		xSql = xSql & "             AND 店舗CD      = "  & xTempData(4,xIdx)
		xSql = xSql & "             AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & "         ) TBL_順位 "
		xSql = xSql & " WHERE SVA_ABC分析.SESSIONID    = TBL_順位.SESSIONID "
		xSql = xSql & "   AND SVA_ABC分析.作成日時     = TBL_順位.作成日時 "
		xSql = xSql & "   AND SVA_ABC分析.企業CD       = TBL_順位.企業CD "
		xSql = xSql & "   AND SVA_ABC分析.地区業態CD   = TBL_順位.地区業態CD "
		xSql = xSql & "   AND SVA_ABC分析.店舗CD       = TBL_順位.店舗CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門KEY  = TBL_順位.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰCD       = TBL_順位.ﾒﾆｭｰCD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門CD   = TBL_順位.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門名称 = TBL_順位.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ名称     = TBL_順位.ﾒﾆｭｰ名称 "
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If
		If xTemp < 1 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(0, "afWkUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If

	Next


	afWkUpdate = True

End Function
%>

<%
Function afWkUpdate_()
'************************************************************************
'*  関数名　　: Function afWkUpdate()
'*  機能概要　: SVA_ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　: レスポンス低下のため、廃止 Rev 13.1.18
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*            : Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTemp
Dim xTempData()

On Error Resume Next

	afWkUpdate = False


	'--------------------------------------------------------------------
	' 更新対象データ抽出(売価、原価、原価率、構成比、累計比、ランク、順位)
	'--------------------------------------------------------------------
	xSql = "  SELECT SESSIONID "
	xSql = xSql & ", 作成日時 "
	xSql = xSql & ", 企業CD "
	xSql = xSql & ", 地区業態CD "
	xSql = xSql & ", 店舗CD "
	xSql = xSql & ", ﾒﾆｭｰ部門KEY "
	xSql = xSql & ", ﾒﾆｭｰCD "
	xSql = xSql & ", 数量 "
	xSql = xSql & ", 売価金額 "
	xSql = xSql & ", 原価金額 "
	xSql = xSql & ", 粗利 "
	xSql = xSql & ", 合計数量 "
	xSql = xSql & ", 合計金額 "
	xSql = xSql & ", 合計粗利 "
	xSql = xSql & ", RANKA "
	xSql = xSql & ", RANKB "
	xSql = xSql & ", 天候 "
	xSql = xSql & ", ﾒﾆｭｰ部門CD "
	xSql = xSql & ", ﾒﾆｭｰ部門名称 "
	xSql = xSql & ", ﾒﾆｭｰ名称 "
	xSql = xSql & "  FROM SVA_ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD "
	xSql = xSql & "        , 地区業態CD "
	xSql = xSql & "        , 店舗CD "
	xSql = xSql & "        , ﾒﾆｭｰ部門Key "
	Select Case CLng(apintSort)
		Case 1	'金額順
			xSql = xSql & ", 売価金額 DESC "
			xSql = xSql & ", 数量 DESC "
			xSql = xSql & ", 粗利 DESC "
			xSql = xSql & ", ﾒﾆｭｰCD "
			xSql = xSql & ", ﾒﾆｭｰ名称 "
		Case 2	'数量順
			xSql = xSql & ", 数量 DESC "
			xSql = xSql & ", 売価金額 DESC "
			xSql = xSql & ", 粗利 DESC "
			xSql = xSql & ", ﾒﾆｭｰCD "
			xSql = xSql & ", ﾒﾆｭｰ名称 "
		Case 3	'粗利順
			xSql = xSql & ", 粗利 DESC "
			xSql = xSql & ", 数量 DESC "
			xSql = xSql & ", 売価金額 DESC "
			xSql = xSql & ", ﾒﾆｭｰCD "
			xSql = xSql & ", ﾒﾆｭｰ名称 "
	End Select
	xResult = cfMkArraySearchData(xSql, xCnt, xTempData, False)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
	End Select

	'--------------------------------------------------------------------
	' データ更新(ループ)
	'--------------------------------------------------------------------
	Dim xTmpKigyoCd
	Dim xTmpTikuGyotaiCd
	Dim xTmpTenpoCd
	Dim xTmpMenuBmnKey
	Dim xRuikei
	Dim xJuni
	Dim xIdx
	xTmpKigyoCd = 0
	xTmpTikuGyotaiCd = 0
	xTmpTenpoCd = 0
	xTmpMenuBmnKey = "0"
	xRuikei = 0
	xJuni = 0
	For xIdx=0 To xCnt-1
		Dim xBaika
		Dim xGenka
		Dim xGenkaRate
		Dim xKouseiRate
		Dim xRuikeiRate
		Dim xRankText
		If CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
			Or CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(3,xIdx)) _
			Or CLng(xTmpTenpoCd) <> CLng(xTempData(4,xIdx)) _
			Or xTmpMenuBmnKey <> xTempData(5,xIdx) Then
			xTmpKigyoCd      = xTempData(2,xIdx)
			xTmpTikuGyotaiCd = xTempData(3,xIdx)
			xTmpTenpoCd      = xTempData(4,xIdx)
			xTmpMenuBmnKey   = xTempData(5,xIdx)
			xRuikei = 0
			xJuni   = 0
		End If
		If CCur(xTempData(7,xIdx)) = 0 Then
			xBaika = 0
			xGenka = 0
		Else
			xBaika = CCur(xTempData(8,xIdx)) / CCur(xTempData(7,xIdx))
			xGenka = CCur(xTempData(9,xIdx)) / CCur(xTempData(7,xIdx))
		End If
		If CCur(xTempData(8,xIdx)) = 0 Then
			xGenkaRate = 0
		Else
			xGenkaRate = CCur(xTempData(9,xIdx)) / CCur(xTempData(8,xIdx))
		End If
		Select Case CLng(apintSort)
			Case 1	'金額順⇒売価金額／合計金額
				xRuikei = xRuikei + CLng(xTempData(8,xIdx))
				If CCur(xTempData(12,xIdx)) = 0 Then
					xKouseiRate = 0
					xRuikeiRate = 0
				Else
					xKouseiRate = CCur(xTempData(8,xIdx)) / CCur(xTempData(12,xIdx)) * 100
					xRuikeiRate = xRuikei / CCur(xTempData(12,xIdx)) * 100
				End If
			Case 2	'数量順⇒数量／合計数量
				xRuikei = xRuikei + CCur(xTempData(7,xIdx))
				If CCur(xTempData(11,xIdx)) = 0 Then
					xKouseiRate = 0
					xRuikeiRate = 0
				Else
					xKouseiRate = CCur(xTempData(7,xIdx)) / CCur(xTempData(11,xIdx)) * 100
					xRuikeiRate = xRuikei / CCur(xTempData(11,xIdx)) * 100
				End If
			Case 3	'粗利順⇒粗利／合計粗利
				xRuikei = xRuikei + CCur(xTempData(10,xIdx))
				If CCur(xTempData(13,xIdx)) = 0 Then
					xKouseiRate = 0
					xRuikeiRate = 0
				Else
					xKouseiRate = CCur(xTempData(10,xIdx)) / CCur(xTempData(13,xIdx)) * 100
					xRuikeiRate = xRuikei / CCur(xTempData(13,xIdx)) * 100
				End If
		End Select
		'ランクの設定
		'累計比のみでランクを判断するように And 数式を<=に 修正 Rev 13.1.18
'		If xRuiKeiRate - xKouseiRate < CCur(xTempData(14,xIdx)) Then
'			xRankText = "A"
'		ElseIf xRuiKeiRate - xKouseiRate < CCur(xTempData(15,xIdx)) Then
'			xRankText = "B"
'		Else
'			xRankText = "C"
'		End If
		If xRuiKeiRate <= CCur(xTempData(14,xIdx)) Then
			xRankText = "A"
		ElseIf xRuiKeiRate <= CCur(xTempData(15,xIdx)) Then
			xRankText = "B"
		Else
			xRankText = "C"
		End If
		'順位
		xJuni = xJuni + 1

		xSql = "UPDATE SVA_ABC分析 SET"
		xSql = xSql & " 売価   = " & xBaika
		xSql = xSql & ",原価   = " & xGenka
		xSql = xSql & ",原価率 = " & xGenkaRate
		xSql = xSql & ",構成比 = " & xKouseiRate
		xSql = xSql & ",累計比 = " & xRuikeiRate
		xSql = xSql & ",ランク = '" & xRankText & "'"
		xSql = xSql & ",順位   = " & xJuni
		xSql = xSql & " WHERE SESSIONID    = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "   AND 作成日時     = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & "   AND 企業CD       = "  & xTempData(2,xIdx)
		xSql = xSql & "   AND 地区業態CD   = "  & xTempData(3,xIdx)
		xSql = xSql & "   AND 店舗CD       = "  & xTempData(4,xIdx)
		xSql = xSql & "   AND ﾒﾆｭｰ部門KEY  = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & "   AND ﾒﾆｭｰCD       = '" & xTempData(6,xIdx) & "'"
		xSql = xSql & "   AND ﾒﾆｭｰ部門CD   = "  & xTempData(17,xIdx)
		xSql = xSql & "   AND ﾒﾆｭｰ部門名称 = '" & xTempData(18,xIdx) & "'"
		xSql = xSql & "   AND ﾒﾆｭｰ名称     = '" & xTempData(19,xIdx) & "'"
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If
		If xTemp<>1 Then
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
	Next
	
	afWkUpdate = True
	
End Function
%>

<%
Function afWkTotalUpdate()
'************************************************************************
'*  関数名　　: Function afWkTotalUpdate()
'*  機能概要　: SVA_ABC分析の総合計データ更新
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　: ﾒﾆｭｰ部門別/ﾒﾆｭｰｸﾞﾙｰﾌﾟ別 出力時のみ帳票使用
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTempData()
Dim xTemp
Dim xIdx

On Error Resume Next

	afWkTotalUpdate = False
	
	'--------------------------------------------------------------------
	' 更新対象データ抽出(合計出力単位)
	'--------------------------------------------------------------------
	xSql = "  SELECT SESSIONID "
	xSql = xSql & ", 作成日時 "
	xSql = xSql & ", 企業CD "
	xSql = xSql & ", SUM(数量) AS 総合計数量 "
	xSql = xSql & ", SUM(売価金額) AS 総合計金額 "
	xSql = xSql & ", SUM(原価金額) AS 総合計原価 "
	xSql = xSql & ", SUM(粗利) AS 総合計粗利 "
	If CLng(apintOutKei)=2 Then		'合計のみ出力
		Select Case CLng(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & ", 店舗CD "
				xSql = xSql & ", 店舗名称 "
			Case Else	'地区別,業態別
				xSql = xSql & ", 地区業態CD "
				xSql = xSql & ", 地区業態名称 "
		End Select
	Else							'明細出力
		Select Case CLng(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & ", 店舗CD "
				xSql = xSql & ", 店舗名称 "
			Case Else	'地区別,業態別
				xSql = xSql & ", 地区業態CD "
				xSql = xSql & ", 地区業態名称 "
				xSql = xSql & ", 店舗CD "
				xSql = xSql & ", 店舗名称 "
		End Select
	End If
	xSql = xSql & "  FROM SVA_ABC分析 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSystemDate & "'"
	xSql = xSql & " GROUP BY SESSIONID "
	xSql = xSql & "        , 作成日時 "
	xSql = xSql & "        , 企業CD "
	xSql = xSql & "        , 企業CDL "
	xSql = xSql & "        , 企業名称L "
	xSql = xSql & "        , 企業名称R "
	If CLng(apintOutKei)=2 Then		'合計のみ出力
		Select Case CLng(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & " , 店舗CD "
				xSql = xSql & " , 店舗名称 "
			Case Else	'地区別,業態別
				xSql = xSql & " , 地区業態CD "
				xSql = xSql & " , 地区業態名称 "
		End Select
	Else							'明細出力
		Select Case CLng(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & " , 店舗CD "
				xSql = xSql & " , 店舗名称 "
			Case Else	'地区別,業態別
				xSql = xSql & " , 地区業態CD "
				xSql = xSql & " , 地区業態名称 "
				xSql = xSql & " , 店舗CD "
				xSql = xSql & " , 店舗名称 "
		End Select
	End If
	xResult = cfMkArraySearchData(xSql, xCnt, xTempData, False)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkTotalUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
	End Select

	For xIdx=0 To xCnt-1
		Dim xTotalSuryo
		Dim xTotalKingaku
		Dim xTotalGenka
		Dim xTotalArari
		
		xTotalSuryo   = xTempData(3,xIdx)
		xTotalKingaku = xTempData(4,xIdx)
		xTotalGenka   = xTempData(5,xIdx)
		xTotalArari   = xTempData(6,xIdx)
		
		xSql = "UPDATE SVA_ABC分析 SET"
		xSql = xSql & " 総合計数量 = " & xTotalSuryo
		xSql = xSql & ",総合計金額 = " & xTotalKingaku
		xSql = xSql & ",総合計原価 = " & xTotalGenka
		xSql = xSql & ",総合計粗利 = " & xTotalArari
		xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "   AND 作成日時  = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & "   AND 企業CD    = "  & xTempData(2,xIdx)
		If CLng(apintOutKei) = 2 Then		'合計のみ出力
			Select Case CLng(apintTenpoTan)
				Case 3	'店舗別
					xSql = xSql & " AND 店舗CD   = "  & xTempData(7,xIdx)
					xSql = xSql & " AND 店舗名称 = '" & xTempData(8,xIdx) & "'"
				Case Else	'地区別,業態別
					xSql = xSql & " AND 地区業態CD   = "  & xTempData(7,xIdx)
					xSql = xSql & " AND 地区業態名称 = '" & xTempData(8,xIdx) & "'"
			End Select
		Else							'明細出力
			Select Case CLng(apintTenpoTan)
				Case 3	'店舗別
					xSql = xSql & " AND 店舗CD   = "  & xTempData(7,xIdx)
					xSql = xSql & " AND 店舗名称 = '" & xTempData(8,xIdx) & "'"
				Case Else	'地区別,業態別
					xSql = xSql & " AND 地区業態CD   = "  & xTempData(7,xIdx)
					xSql = xSql & " AND 地区業態名称 = '" & xTempData(8,xIdx) & "'"
					xSql = xSql & " AND 店舗CD       = "  & xTempData(9,xIdx)
					xSql = xSql & " AND 店舗名称     = '" & xTempData(10,xIdx) & "'"
			End Select
		End If
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkTotalUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If
		If xTemp<1 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(0, "afWkTotalUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",apstrPgID)
			Exit Function
		End If
	Next

	afWkTotalUpdate = True

End Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xTblNm
Dim xSelKigyo

	afGetTenpoData = False
	
	'抽出対象企業CD設定
	xSelKigyo = CStr(Request("selKigyoList"))
	
	'総合計のみ 選択時は、ｾﾚｸﾄﾎﾞｯｸｽ内容は「総合計」のみ
	If CLng(apintSyuturyoku) = 1 Then
		Redim apstrSelTenpoData(3,0)
		apstrSelTenpoData(0,0) = "99999"
		apstrSelTenpoData(1,0) = "★総合計★"
		apstrSelTenpoData(2,0) = "99999999"
		apMeisaiKigyoCd = "99999999"
		apMeisaiTenpoCd = "99999"
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
		
		'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業名設定(企業未選択時は空文字設定)
		If (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then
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
	If CLng(Request("tenpoKbn")) <> 1 Then
		'企業CD8桁0埋め + 店舗CD4桁0埋め
		apMeisaiKigyoCd = Right("00000000" & apstrKigyoCd, 8)
		apMeisaiTenpoCd = Right("00000" & apstrTenpoCd, 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
	Else
		'本部ログイン時、店舗セレクトボックス内容を取得
		Dim xField
		'地区or業態or直営/FC 合計のみの場合は、セレクトボックス内容は地区or業態
		If CLng(apintTenpoTan) = 1 Or CLng(apintTenpoTan) = 2 Or CLng(apintTenpoTan) = 4 Then
			If CLng(apintOutKei) = 1 Then
				xField = "店舗"
			Else
				xField = "地区業態"
			End If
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

		'SQL作成
		If CLng(apintTenpoTan) <> 3 Then
			xSql = "SELECT " & xField   & "CD "
			xSql = xSql & ", " & xField & "名称 "
			xSql = xSql & ",企業CD "
			xSql = xSql & "  FROM SVA_ABC分析 "
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSelectSysDate & "'"
			xSql = xSql & " GROUP BY " & xField & "CD "
			xSql = xSql & "        , " & xField & "名称 "
			xSql = xSql & "        , 企業CD "
			If xField = "店舗" Then
				xSql = xSql & "    ,地区業態CD "
			End If
			If apblnSumFcCodeFlg = True Then
				'FC店計を追加
				xSql = xSql & " UNION "
				xSql = xSql & " SELECT " & P_CON_FC_ALL & " AS 地区業態CD "
				xSql = xSql & "      , 'ＦＣ店計' AS 地区業態名称 "
				xSql = xSql & "      , " & apstrKigyoCd & " AS 企業CD "
			End If
			xSql = xSql & " ORDER BY "
			Select Case CLng(apintFcKbn)
				'ｻﾞｰ・SVR時は自企業優先
				Case "2", "3"
					xSql = xSql & " CASE WHEN 企業CD = " & apstrKigyoCd & " Then 0 ELSE 企業CD END"
				Case Else
					xSql = xSql & " 企業CD"
			End Select
			If xField = "店舗" Then
				xSql = xSql & "   , 地区業態CD "
				xSql = xSql & "   , " & xField & "CD "
			Else
				xSql = xSql & "   , " & xField & "CD "
			End If

		Else
			'SQL作成(閉店対応版)
			xSql = "  SELECT WK_TBL.店舗CD "
			xSql = xSql & " ,CASE WHEN WK_TBL.企業CD = 99999999 Then '★総合計★' ELSE M_店舗.表示名称 END AS 店舗名称 "
			xSql = xSql & " ,WK_TBL.企業CD "
			xSql = xSql & "  FROM ( "
			xSql = xSql & "       SELECT SVA_ABC分析.店舗CD "
			xSql = xSql & "            , SVA_ABC分析.企業CD "
			xSql = xSql & "         FROM SVA_ABC分析 " 
			xSql = xSql & "        WHERE SESSIONID = '" & Session.SessionID & "'"
			'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
			If CLng(apintWkCreate) = 1 Then
				xSql = xSql & "      AND 作成日時 = '" & apstrSystemDate & "'"
			Else
				xSql = xSql & "      AND 作成日時 = '" & apstrSelectSysDate & "'"
			End If
			xSql = xSql & "        GROUP BY SVA_ABC分析.店舗CD "
			xSql = xSql & "               , SVA_ABC分析.企業CD "
			'SVA_ABC分析にあるもの以外を抽出時は、基点日を考慮する
			Dim xKiten
			xKiten = Request("kitenbi")
			xSql = xSql & "       UNION "
			xSql = xSql & "       SELECT M_店舗.店舗CD, M_店舗.企業CD "
			xSql = xSql & "         FROM M_店舗 "
			xSql = xSql & "        INNER JOIN ( "
			xSql = xSql &                      cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrTenpoData)
			xSql = xSql & "                   ) WK_店舗選択 "
			xSql = xSql & "           ON WK_店舗選択.企業CD = M_店舗.企業CD "
			xSql = xSql & "          AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
			'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
			If apintSyuturyoku <> 0 Then
				xSql = xSql & "   UNION "
				xSql = xSql & "   SELECT 99999 AS 店舗CD "
				xSql = xSql & "        , 99999999 AS 企業CD "
			End If
			xSql = xSql & "       ) WK_TBL "
			'名称取得用JOIN
			xSql = xSql & "  LEFT JOIN " & xTblNm & " M_店舗 "
			xSql = xSql & "    ON M_店舗.表示企業CD  = WK_TBL.企業CD "
			xSql = xSql & "   AND M_店舗.表示店舗CD  = WK_TBL.店舗CD "
			xSql = xSql & "   AND M_店舗.ﾛｸﾞｵﾝ企業CD = " & apstrKigyoCd
			'SVR時は、ﾛｸﾞｵﾝﾕｰｻﾞIDも条件に含む
			If CLng(apintFcKbn) = 3 Then
				xSql = xSql & " AND M_店舗.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
			End If
			xSql = xSql & " ORDER BY "
			Select Case CLng(apintFcKbn)
				'ｻﾞｰ・SVR時は自企業優先
				Case "2", "3"
					xSql = xSql & "   CASE WHEN 企業CD = " & apstrKigyoCd & " Then 0 ELSE 企業CD END "
					xSql = xSql & " , 店舗CD "
				Case Else
					xSql = xSql & "   企業CD "
					xSql = xSql & " , 店舗CD "
			End Select
		End If
		'SQL実行
		xResult = cfMkArraySearchData(xSql, xCnt, apstrSelTenpoData, False)
		Select Case xResult
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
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
			If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
			'★出力区分:直営/FC別 And 出力内容:合計のみ★の場合、地区業態CDをそのままセット
				apMeisaiTenpoCd    = apstrSelTenpoData(0,0)
				apstrSelectTenpoCd = CStr(apstrSelTenpoData(0,0))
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

		'地区・業態・直営/FCが選択されている、かつ合計のみの場合は、
		'画面遷移用にダミーの店舗CDを取得する(地区・業態・直営/FCのTOP1の店舗CD)
		If (CLng(apintTenpoTan) = 1 Or CLng(apintTenpoTan) = 2 Or CLng(apintTenpoTan) = 4) And CStr(apintOutKei) = "2" Then
			If Not afGetDummyTenpoCd() Then
				Exit Function
			End If
		End If
	End If
	
	afGetTenpoData = True

End Function
%>

<%
Sub asSetLinkURL()
'************************************************************************
'*  関数名　　: Sub asSetLinkURL() 
'*  機能概要　: 遷移先リンクURL設定
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成 by 池松
'************************************************************************	

	'リンクの表示制御
	apstrLinkURL = ""
	'"帳票選択"時はリンク非表示、またｼﾞｰ・ｻﾞｰ・SVRﾛｸﾞｲﾝ時はリンクを表示しない
	If apintFcKbn = 0 Then
		If (CLng(apintTenpoTan) = 3 Or CStr(apintOutKei) <> "2") And apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
			If CLng(apintTaishoHani) = 1 Then
				'１）「売上ﾒﾆｭｰ別入力」 -- 対象期間="単日指定・日次"時に表示
				If CLng(apintJyoken) = 3 Then
					apstrLinkURL = P_CON_PAGE_TAF130
				End If
				'単日・月の場合は売上入力表示
				If CLng(apintJyoken) = 2 Then
					apstrLinkURL = P_CON_PAGE_TAF100
				End If
			Else
				'２）「売上入力」 -- 対象期間="範囲"時に表示
				If CLng(apintJyoken) = 2 Then
					'対象期間=月度 -- 売上入力を表示
					apstrLinkURL = P_CON_PAGE_TAF100
				End If
				If CLng(apintJyoken) = 3 Then
					'対象期間=日次 -- 
					'TOとFROMが同一日であれば、「売上ﾒﾆｭｰ別入力」を表示
					If apstrDateF = apstrDateT Then
						apstrLinkURL = P_CON_PAGE_TAF130
					Else
						'同一でなければ「売上入力」を表示
						apstrLinkURL = P_CON_PAGE_TAF100
					End If
				End If
			End If
		End If
	End If

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If apstrLinkURL = P_CON_PAGE_TAF100 Then
		If Not cfCheckUseFunction_t("TAF100", False) Then
			apstrLinkURL = ""
		End If
	ElseIf apstrLinkURL = P_CON_PAGE_TAF130 Then
		If Not cfCheckUseFunction_t("TAF130", False) Then
			apstrLinkURL = ""
		End If
	End If

End Sub
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*            : Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*          　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*          　: Rev 14.10.14 SVF側でのエラー対策（SQLの無駄な空白を無くす） by 山村
'************************************************************************
Dim xPage
Dim xResult
Dim xCnt
Dim xField

	afCreateSQL = false

	'フィールド名称設定
	xField = "店舗"
	'地区or業態or直営/FC 合計のみの場合は、地区or業態CDor直営/FCで絞る
	If CLng(apintTenpoTan) = 1 Or CLng(apintTenpoTan) = 2 Or CLng(apintTenpoTan) = 4 Then
		If CLng(apintOutKei) = 2 Then
			xField = "地区業態"
		End If
	End If

	xPage = ""
	'帳票データ抽出用SQL
	apstrSql = ""
	apstrSql = apstrSql & "SELECT SVA_ABC分析.*"
	apstrSql = apstrSql & ",'" & apstrHeader & "' AS 対象期間"
	apstrSql = apstrSql & "," & apintSort &     " AS 出力順"
	apstrSql = apstrSql & "," & apintTenpoTan & " AS 出力区分"
	apstrSql = apstrSql & "," & apintPrevTani & " AS 出力ﾊﾟﾀｰﾝ"
	apstrSql = apstrSql & "," & apintOutKei &   " AS 帳票選択"
	'改ページキー
	If CLng(apintOutKei)=2 Then
		Select Case apintTenpoTan
			Case 3	'店舗別
				xPage = xPage & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "+RIGHT('00000'+CONVERT(Varchar,店舗CD),5) AS 改ページキー"
			Case Else	'地区別,業態別,直営/FC
				xPage = xPage & ",RIGHT('00000000'+CONVERT(Varchar,企業CD),8)"
				xPage = xPage & "+RIGHT('00000'+CONVERT(Varchar,地区業態CD),5) AS 改ページキー"
		End Select
	Else
		Select Case apintTenpoTan
			Case 3	'店舗別
				xPage = xPage & ",RIGHT('00000000'+CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "+RIGHT('00000'+CONVERT(Varchar,店舗CD), 5) AS 改ページキー"
			Case Else	'地区別,業態別,直営/FC
				xPage = xPage & ",RIGHT('00000000'+CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "+RIGHT('00000'+CONVERT(Varchar,地区業態CD), 5)"
				xPage = xPage & "+RIGHT('00000'+CONVERT(Varchar,店舗CD), 5) AS 改ページキー"
		End Select
	End If
	apstrSql = apstrSql & xPage
	'UNION句用
	If CLng(apintPrevTani) > 1 Then
		apstrSql = apstrSql & ",1 AS 作業順序"
	End If
	apstrSql = apstrSql & "  FROM SVA_ABC分析"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	'条件フラグON時、店舗コードを条件に含める
	If CLng(apintAddJyoken) = 1 Then
		If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
			apstrSql = apstrSql & " AND 地区業態CD = " & apstrSelectTenpoCd
		Else
			apstrSql = apstrSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR," & xField &  "CD),5)) = " & apstrSelectTenpoCd & " "
		End If
	End If
	'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
	If CLng(apintWkCreate) = 1 Then
		apstrSql = apstrSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	Else
		apstrSql = apstrSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If
	'ランクが選択されている場合は絞り込み
	If apSelRank <> "NOSELECT" Then
		apstrSql = apstrSql & " AND ランク = '" & apSelRank & "' "
	End If
	'UNION句(部門別・グループ別の場合のみ：ﾒﾆｭｰ合計用)
	If CLng(apintPrevTani) > 1 Then
		apstrSql = apstrSql & " UNION "
		apstrSql = apstrSql & "SELECT SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 地区業態CD, 地区業態名称, 天候"
		apstrSql = apstrSql & "       , ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ部門KEY, '999999999999999' AS ﾒﾆｭｰCD, '' AS ﾒﾆｭｰ名称, 0 AS 数量, 0 AS 売価金額, 0 AS 原価金額, 0 AS 粗利"
		apstrSql = apstrSql & "       , SUM(数量) AS 合計数量, SUM(売価金額) AS 合計金額, SUM(原価金額) AS 合計原価, SUM(粗利) AS 合計粗利"
		apstrSql = apstrSql & "       , 総合計数量, 総合計金額, 総合計原価, 総合計粗利"
		apstrSql = apstrSql & "       , RANKA AS RANKA, RANKB AS RANKB, '' AS 対象期間F, '' AS 対象期間T, 0 AS 売価, 0 AS 原価, 0 AS 原価率, 0 AS 構成比, 0 AS 累計比,'N' AS ランク, 企業名称R,  0 AS 順位"
		apstrSql = apstrSql & ",'" & apstrHeader & "'  AS 対象期間"
		apstrSql = apstrSql & "," & apintSort & "     AS 出力順"
		apstrSql = apstrSql & "," & apintTenpoTan & " AS 出力区分"
		apstrSql = apstrSql & "," & apintPrevTani & " AS 出力ﾊﾟﾀｰﾝ"
		apstrSql = apstrSql & "," & apintOutKei & "   AS 帳票選択"
		'改ページキー
		apstrSql = apstrSql & xPage
		apstrSql = apstrSql & ",2 AS 作業順序"
		apstrSql = apstrSql & "  FROM SVA_ABC分析"
		apstrSql = apstrSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		'条件フラグON時、店舗(または地区業態)コードを条件に含める
		If CLng(apintAddJyoken) = 1 Then
			If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
				apstrSql = apstrSql & " AND 地区業態CD = " & apstrSelectTenpoCd
			Else
				apstrSql = apstrSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR," & xField &  "CD),5)) = " & apstrSelectTenpoCd & " "
			End If
		End If
		'Wk未作成時、抽出条件はﾊﾟﾗﾒｰﾀでわたってきた日付
 		If CLng(apintWkCreate) = 1 Then
			apstrSql = apstrSql & " AND 作成日時 = '" & apstrSystemDate & "'"
		Else
			apstrSql = apstrSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
		End If
		apstrSql = apstrSql & " GROUP BY SESSIONID,作成日時,企業CD, 企業CDL,企業名称L,企業名称R"
		apstrSql = apstrSql &         ",地区業態CD,地区業態名称,店舗CD,店舗名称,ﾒﾆｭｰ部門KEY, ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
		apstrSql = apstrSql &         ",総合計数量,総合計金額, 総合計原価,総合計粗利"
		apstrSql = apstrSql &         ",RANKA,RANKB,天候"
	End If
	apstrSql = apstrSql & " ORDER BY"
	apstrSql = apstrSql &      "  企業CD"
	apstrSql = apstrSql &      ", 地区業態CD"
	apstrSql = apstrSql &      ", 店舗CD"
	apstrSql = apstrSql &      ", ﾒﾆｭｰ部門KEY"
	'UNION句用
	If CLng(apintPrevTani) > 1 Then
		apstrSql = apstrSql &  ", 作業順序"
	End If
	Select Case apintSort
		Case 1	'金額順
			apstrSql = apstrSql & ", 売価金額 DESC"
			apstrSql = apstrSql & ", 数量 DESC"
			apstrSql = apstrSql & ", 粗利 DESC"
			apstrSql = apstrSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
		Case 2	'数量順
			apstrSql = apstrSql & ", 数量 DESC"
			apstrSql = apstrSql & ", 売価金額 DESC"
			apstrSql = apstrSql & ", 粗利 DESC"
			apstrSql = apstrSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
		Case 3	'粗利順
			apstrSql = apstrSql & ", 粗利 DESC"
			apstrSql = apstrSql & ", 売価金額 DESC"
			apstrSql = apstrSql & ", 数量 DESC"
			apstrSql = apstrSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
	End Select
	If CLng(apintDispMode) = P_CON_MEISAI then
		'明細表示用データ取得
		xResult = cfMkArraySearchData(apstrSql,xCnt,apstrMeisaiData,false)		
		Select Case xResult
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'データ無し処理
				If (apstrSelectTenpoCd = P_CON_TOTALSUM_CD Or CStr(apstrSelectTenpoCd) = CStr(P_CON_FC_ALL)) And apintErrorCd <> 0 Then
				'総合計選択時、かつ対象期間/ﾗﾝｸﾁｪｯｸｴﾗｰで総合計が出力されていない場合
					Call asErrorHTML(apintErrorCd)
				Else
					'総合計以外の場合
					Call asErrorHTML(SQL_DATA_NONE)
				End If
				Exit function
			Case SQL_NG
			'Dbエラー時処理
				Call asErrorHTML(SQL_NG)
				Call csOutputLogTxt(err.number, "afCreateSQL(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
				Exit function
		End Select
	Else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, false)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(SQL_NG)
				Call csOutputLogTxt(err.number, "afCreateSQL(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error",apstrPgID)
				Exit function
			Case SQL_DATA_NONE
				'データ無し
				apintError = SQL_DATA_NONE
				Call asErrorHTML(SQL_DATA_NONE)
				Exit function
		End Select
	End If

	afCreateSQL = True

End function
%>

<%
Sub asCreateHeaderStr(xTenkoCd) 
'************************************************************************
'*  関数名　　: Sub asCreateHeaderStr()
'*  機能概要　: SVA_ABC分析の総合計データ更新
'*  引数　　　: xTenkoCd : 天気コード
'*  備考　　　: 
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
Dim xTenko

	'ヘッダ「対象期間」の文言を作成する
	'条件が「日」でFROMとTOが同じなら天気を表示
	if CLng(apintJyoken) = 3 and apstrSelectTenpoCd <> P_CON_TOTALSUM_CD and _
	   (CLng(apintOutKei) <> 2 or CLng(apintTenpoTan) = 3 ) then
	    if apstrDateT = apstrDateF then
		  select case xTenkoCd
		  case "0"
		   	  xTenko = " 天候：未入力"
		  case "1"
		   	  xTenko = " 天候：晴"
		  case "2"
			  xTenko = " 天候：曇"
		  case "3"
			  xTenko = " 天候：雨"
		  case "4"
			  xTenko = " 天候：雪"
		  case else
			  xTenko = " 天候：その他"
		  end select
		  apstrMeisaiHeader = apstrMeisaiHeader & xTenko
	    end if
	end if

End Sub
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*          　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************
	Dim xSql
	Dim xPage
	Dim xobjSvf		'帳票エンジン
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintPrevTani
		Case 1		'メニュー別
			xobjSvf.pLayoutFileName = "tar160_1.xml"
		Case Else	'部門別, グループ別
			xobjSvf.pLayoutFileName = "tar160_2.xml"
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'項目追加
	xobjSvf.AddItemAssign "FC直営CD", CStr(P_CON_FC_CHOKUEI)
	xobjSvf.AddItemAssign "FC設定なしCD", CStr(P_CON_FC_NONE)
	xobjSvf.AddItemAssign "FC店計CD", CStr(P_CON_FC_ALL)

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
			SubPdfWin = window.open('../tar160/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
			// 詳細分析ボタンを表示(wk未作成時のみ)
			if ('<%=apintWkCreate%>' == '0'){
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
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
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
Function afGetDummyTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetDummyTenpoCd() 
'*  機能概要　: 店舗CD取得(地区・業態・直営/FC AND 合計のみ時)
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*          　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xTblNm
Dim xFieldNm
Dim xData()

	afGetDummyTenpoCd = False
	
	If CLng(apintTenpoTan) = 1 Then
		xTblNm   = "M_地区"
		xFieldNm = "地区CD"
	ElseIf CLng(apintTenpoTan) = 2 Then
		xTblNm   = "M_業態"
		xFieldNm = "業態CD"
	Else
		xTblNm   = ""
		xFieldNm = ""
	End If
	
	xSql = "SELECT M_店舗.店舗CD "
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql &                cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, 0, apstrKiten, cstr(Request("selKigyoList")), apstrTenpoData)
	xSql = xSql & "            ) WK_店舗選択 "
	xSql = xSql & "    ON WK_店舗選択.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	If xTblNm <> "" And xFieldNm <> "" Then
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "       (SELECT 企業CD "
		xSql = xSql & "             , " & xFieldNm
		xSql = xSql & "          FROM " & xTblNm
		xSql = xSql & "         WHERE 企業CD = " & apMeisaiKigyoCd
		xSql = xSql & "           AND " & xFieldNm  & " = " & apMeisaiTenpoCd
		xSql = xSql & "       ) WK_地区業態 "
		xSql = xSql & "    ON WK_地区業態.企業CD = M_店舗.企業CD "
		xSql = xSql & "   AND WK_地区業態." & xFieldNm & " = M_店舗." & xFieldNm
	Else
		If CLng(apMeisaiTenpoCd) = P_CON_FC_ALL Then
			xSql = xSql & " WHERE " & apstrCommonFcSql & " <> 0 "
		Else
			xSql = xSql & " WHERE " & apstrCommonFcSql & " = " & apMeisaiTenpoCd
		End If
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
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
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
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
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
Sub asMakeKensakuInfoHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: xErr: ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*          　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xSelTitle
Dim xDivHeight    
Dim xLinkTitle    'リンク遷移先名称
Dim xDispLink     '遷移先リンク表示切替
Dim xDispPDFTbl   'PDFﾎﾞﾀﾝ領域表示切替
Dim xDispPDFAll   'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF      'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo 'PDF(店舗ﾛｸﾞｲﾝ時)ﾎﾞﾀﾝ表示切替
	
	'出力順表示設定
	If CLng(apintSort) = 1 Then
		xSort = "金額順"
	ElseIf CLng(apintSort) = 2 Then
		xSort = "数量順"
	Else
		xSort = "粗利順"
	End If
	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn  = "hidden"
	apblnNextBtn  = "hidden"
	apblnBtnTable = "display:none;"

	If CLng(Request("tenpoKbn")) = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		For xIdx = 0 To ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
			If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
			'★出力区分:直営/FC別 And 出力内容:合計のみ★
				'単純に、地区業態CDをセット
				xVal = apstrSelTenpoData(0,xIdx)
			End If
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next

		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			apblnBackBtn = "visible"
		End If 
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < Ubound(apstrSelTenpoData, 2) Then
			apblnNextBtn = "visible"
		End If
	End If

	If apblnBackBtn = "visible" or apblnNextBtn = "visible" Then
		apblnBtnTable = "display:block;"
	End If

	'セレクトボックスタイトルを設定
	xSelTitle = "店舗名"
	'地区or業態or直営/FC 合計のみの場合は、セレクトボックス内容は地区or業態or直営/FC
	If CLng(apintOutKei) = 2 Then
		If CLng(apintTenpoTan) = 1 Then
			xSelTitle = "地区名"
		End If
		If CLng(apintTenpoTan) = 2 Then
			xSelTitle = "業態名"
		End If
		If CLng(apintTenpoTan) = 4 Then
			xSelTitle = "企業名"
		End If
	End If

	If apstrLinkURL <> "" Then
		xDispLink = "display:block;"
	Else
		xDispLink = "display:none;"
	End If

	'ﾘﾝｸｷｬﾌﾟｼｮﾝ設定
	xLinkTitle = ""
	If apstrLinkURL = P_CON_PAGE_TAF100 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF100
	ElseIf apstrLinkURL = P_CON_PAGE_TAF130 Then
		xLinkTitle = P_CON_PAGE_TITLE_TAF130
	End If

	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFAll   = "display:none;"
	xDispPDF      = "display:none;"
	xDispPDFTbl   = "display:none;"
	xDispPDFTenpo = "display:none;"
	'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
	If CLng(Request("tenpoKbn")) = 1 And apDataFlg = True Then
	    If Ubound(apstrSelTenpoData, 2) > 0 Then
		    xDispPDFAll = "display:block;"
	    End If
	End If
	'ｴﾗｰ発生時(検索データ無し時も)、ﾎﾞﾀﾝは表示しない
	If xErr = 0 Then
		If CLng(Request("tenpoKbn")) = 1 Then
			'本部ﾛｸﾞｲﾝ時は「選択店舗PDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'店舗ﾛｸﾞｲﾝ時は「店舗PDF」ﾎﾞﾀﾝ
			xDispPDFTenpo = "display:block;"
		End If
	End If
	'PDF出力ﾎﾞﾀﾝ表示領域の切替
	If xDispPDFAll = "display:block;" Or xDispPDF = "display:block;" Or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If

	xDivHeight = "35px"
	If CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2 Then
		xDivHeight = "55px"
	End If

	'全データ存在ﾌﾗｸﾞ
	Dim xDataExistFlg
	xDataExistFlg = 0
	If apDataFlg = True Then
		xDataExistFlg = 1
	End If
	
	'ﾃﾞｰﾀ存在時、ﾍｯﾀﾞ文言に天候を付与(ﾃﾞｰﾀなしｴﾗｰ時以外のみ)
	If xErr = 0 Then
		Call asCreateHeaderStr(apstrMeisaiData(P_CON_COL_TENKO_CD, 0))
	End If
	
	'対象日ﾍｯﾀﾞ
	Dim xTaisyobi
	xTaisyobi = apstrMeisaiHeader
	
	'総合計でﾁｪｯｸｴﾗｰの場合、日付を表示しない
	If apstrSelectTenpoCd = P_CON_TOTALSUM_CD And apintErrorCd <> 0  Then
		xTaisyobi = ""
	End If
%>

<%' ページ遷移用hidden %>
	<input type="hidden" name="hidSelPos"       value="<%=xSelectIdx%>">
	<input type="hidden" name="hidDataExistFlg" value="<%=xDataExistFlg%>">
	<input type="hidden" name="hidErrorCd"      value="<%=apintErrorCd%>">
<%' 前へ / 次へボタン %>
	<br>
	<div style="width:850px;">
	<table style="<%=apblnBtnTable%>">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
			 onclick="asjBtnMovePage('0');" style="visibility:<%=apblnBackBtn%>" />
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_left" id="btnNextData" alt="次のデータ"
			 onclick="asjBtnMovePage('1');" style="visibility:<%=apblnNextBtn%>" />
		</td>
	</tr>
	</table>

<%' 検索条件表示部 %>
	<div class="divMeisaiFrame" style="width:900px;">
	<table>
	<tr>
		<td class="cell_left" width="60px">対象日</td>
		<td class="cell_left" width="10px">：</td>
		<td class="cell_left" width="490px"><%=xTaisyobi%></td>
		<td class="cell_left" width="60px">出力順</td>
		<td class="cell_left" width="10px">：</td>
		<td class="cell_left"><%=xSort%></td>
	</tr>
<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
	Dim xKigyoTitle
	xKigyoTitle = "企業名(R)"
	If CLng(apintFcKbn) = 2 Then
		xKigyoTitle = "企業名(E)"
	End If
	
	If CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2 Then 
%>
	<tr>
		<td class="cell_left" width="60px"><%=xKigyoTitle%></td>
		<td class="cell_left" width="10px">：</td>
		<td class="cell_left" colspan="4"><%=apstrDispKigyoNm%></td>
	</tr>
<%  End If %>
		  
<% '店舗ログイン時は表示しない
	If CLng(Request("tenpoKbn")) = 1 Then %>
	<tr>
		<td class="cell_left" width="60px"><%=xSelTitle%></td>
		<td class="cell_left" width="10px">：</td>
		<td class="cell_left" colspan="4">
			<select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("00000" & apstrSelTenpoData(0,xIdx), 5)
			If CLng(apintTenpoTan) = 4 And CLng(apintOutKei) = 2 Then
			'★出力区分:直営/FC別 And 出力内容:合計のみ★
				'単純に、地区業態CDをセット
				xVal = apstrSelTenpoData(0,xIdx)
			End If
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then %>
				<option value="<%=xVal%>" selected><%=apstrSelTenpoData(1, xIdx)%></option>
<%			Else %>
				<option value="<%=xVal%>"><%=apstrSelTenpoData(1, xIdx)%></option>
<%			End If %>
<%		Next %>
			</select>
		</td>
	</tr>
<%  Else %>
	<input type="hidden" name="selTenpoMeisai" value="<%=Right("00000000" & apstrKigyoCd, 8) & Right("00000" & apstrTenpoCd, 5)%>">
<%  End If %>
	</table>
	</div>

<%' PDF出力ボタン %>
<%	If xDispPDFTbl <> "display:none;" Then%>
	<br>
	<table style="<%=xDispPDFTbl%>">
	<tr>
<%		If xDispPDFAll <> "display:none;" Then%>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
			 style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" />
		</td>
<%		End If
		If xDispPDF <> "display:none;" Then%>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
			 style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
		</td>
<%		End If
		If xDispPDFTenpo <> "display:none;" Then%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="店舗PDF出力"
			 style="<%=xDispPDFTenpo%>" onclick="asjOutPDFOnClick();" />
		</td>
<%		End If%>
	</tr>
	</table>
<%	End If%>
	</div>
	
<%' リンク表示 %>
<%	If xDispLink <> "display:none;" Then%>
	<table class="tbl_link" style="<%=xDispLink%>">
	<tr>
		<td align="right">
			<a href="#" title="<%=xLinkTitle%>" onsubmit="return false;" onclick="asjLinkOnClick('<%=apstrLinkURL%>');"><%=xLinkTitle%></a>
		</td>
	</tr>
	</table>
<%	Else%>
	<br>
<%	End If%>

<%' 引継用隠し項目 %>
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSelectSysDate%>">
	<input type="hidden" name="hidRdoList"      value="<%=apintOutKei%>">
	<input type="hidden" name="hidKessanM"      value="<%=apstrKessanM%>">
	<input type="hidden" name="hidKessanD"      value="<%=apstrKessanD%>">
	<input type="hidden" name="hidGetdudoFlg"   value="<%=apintGetudoFlg%>">
	<input type="hidden" name="hidNendoFlg"     value="<%=apintNendoFlg%>">
	<input type="hidden" name="hidSumFcCodeFlg" value="<%=apblnSumFcCodeFlg%>">
<%
End Sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*            : Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*          　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*            : Rev 15.5.27 応答なし対応(colgroup削除) by tamura
'************************************************************************
Dim apstrARank       'Aランク表示文字列
Dim apstrBRank		 'Bランク表示文字列
Dim apstrCRank		 'Cランク表示文字列
Dim apstrMenuGNM     'メニューグループ/部門名称
Dim apstrBGColor     '明細背景色
Dim apstrTotalGenRitsu '店舗合計原価率
Dim apstrSumGenRitsu   '部門合計原価率
Dim apstrSumKouseihi  '構成比合計
Dim apstrTotalTitle   '総合計のタイトル

Dim xRankA
Dim xRankB
Dim xIdx
Dim xLoopMax
Dim xCalc
Dim xGetudo
Dim xDateF
Dim xDateT

	'ランク設定
	xRankA = CLng(apstrMeisaiData(P_CON_COL_RANK_A, 0)) + 0.1
	xRankB = CLng(apstrMeisaiData(P_CON_COL_RANK_B, 0)) + 0.1
	
	apstrARank = "0% ～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	apstrBRank = CStr(xRankA) & "% ～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_B, 0)) & "%"
	apstrCRank = CStr(xRankB) & "% ～ 100%"
	
	'ﾒﾆｭｰ部門(ｸﾞﾙｰﾌﾟ)名称の表示可否設定
	If CLng(apintPrevTani) <> 1 Then
		'タイトルの設定
		If CLng(apintPrevTani) = 2 Then
			apstrMenuGNM = "メニュー部門"
		Else
			apstrMenuGNM = "メニューグループ"
		End If
	End If

	'原価率算出(原価/売上*100を小数点第2位で四捨五入)
	xCalc = "0.00"
	If Not IsNull(apstrMeisaiData(P_CON_COL_TOTAL_GENKA, 0)) And Not IsNull(apstrMeisaiData(P_CON_COL_TOTAL_GENKA, 0)) Then
		If CCur(apstrMeisaiData(P_CON_COL_TOTAL_GENKA, 0)) > 0 And CCur(apstrMeisaiData(P_CON_COL_TOTAL_URIAGE, 0)) > 0 Then
			xCalc = CCur(apstrMeisaiData(P_CON_COL_TOTAL_GENKA, 0)) / CCur(apstrMeisaiData(P_CON_COL_TOTAL_URIAGE,0)) * 100
			xCalc = cfRoundFormatNumber(xCalc,2)
		End If
	End If
	apstrTotalGenRitsu = CStr(xCalc) & "%"

	'総合計タイトルの設定
	'出力区分で場合わけ
	Select Case CLng(apintTenpoTan)
		Case 1, 2, 4 '地区 & 業態 & 直営/FC
			'帳票選択=合計のみ 以外は"店舗合計"
			If CLng(apintOutKei) = 1 Then
				apstrTotalTitle = "店　舗　合　計"
			Else
				If CLng(apintTenpoTan) = 1 Then
					apstrTotalTitle = "地　区　合　計"
				ElseIf CLng(apintTenpoTan) = 2 Then
					apstrTotalTitle = "業　態　合　計"
				Else
					apstrTotalTitle = "企　業　合　計"
				End If
			End If
		Case 3 '店舗
			If apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
				'総合計時以外
				apstrTotalTitle = "店　舗　合　計"
			Else
				'総合計時
				apstrTotalTitle = "総　合　計"
			End If
	End Select
%>
<form name="frmMeisai">
<%' 検索条件部作成 %>
	<% Call asMakeKensakuInfoHTML(0) %>

<%' ランク表示 %>
	<table>
	<tr>
		<td>Ａランク ： <%=apstrARank%></td>
		<td width="20px">&nbsp;</td>
		<td>Ｂランク ： <%=apstrBRank%></td>
		<td width="20px">&nbsp;</td>
		<td>Ｃランク ： <%=apstrCRank%></td>
	</tr>
	</table>

<%' 明細部 %>
<!--
	<br>
-->
	<div id="divMeisaiTable" style="width:98%;">
	<table class="tbl_radius tbl_shadow tbl_center">
<%
	Dim xColIdx
	'初期化
	xColIdx = 0
	
	'偶数列と奇数列で背景色を変更する
	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		apstrBGColor = "cell_field_even"
		If xColIdx Mod 2 = 0 Then
			'偶数行は背景色を変更
			apstrBGColor = "cell_field_odd"
		End If %>

<%' メニュー部門/グループ %>
<%		If xColIdx = 0 Then %>

<%			If CLng(apintPrevTani) <> 1 Then %>
	<tr>
		<td colspan="13" class="cell_noborder">&nbsp;</td>
	</tr>
	<tr>
		<td colspan="2"  nowrap>■<%=apstrMenuGNM%>&nbsp;&nbsp;：&nbsp;&nbsp;<%=apstrMeisaiData(P_CON_COL_MENU_B_CD, xIdx)%></td>
		<td colspan="11" nowrap><%=apstrMeisaiData(P_CON_COL_MENU_B_NM, xIdx)%></td>
	</tr>
<%			End If %>
	<tr>
		<td width="45px"  class="cell_header cell_center" nowrap>順位</td>
		<td width="120px" class="cell_header cell_center" nowrap>メニューコード</td>
		<td width="160px" class="cell_header cell_center" nowrap>メニュー名</td>
		<td width="50px"  class="cell_header cell_center" nowrap>原価率</td>
		<td width="50px"  class="cell_header cell_center" nowrap>数量</td>
		<td width="50px"  class="cell_header cell_center" nowrap>売価</td>
		<td width="80px"  class="cell_header cell_center" nowrap>売上金額</td>
		<td width="80px"  class="cell_header cell_center" nowrap>原価</td>
		<td width="80px"  class="cell_header cell_center" nowrap>原価金額</td>
		<td width="80px"  class="cell_header cell_center" nowrap>粗利</td>
		<td width="55px"  class="cell_header cell_center" nowrap>構成比</td>
		<td width="55px"  class="cell_header cell_center" nowrap>累計比</td>
		<td width="60px"  class="cell_header cell_center" nowrap>ランク</td>
	</tr>
<%		End If %>

<%		If CStr(apstrMeisaiData(P_CON_COL_MENU_CD, xIdx)) <> "999999999999999" Then 
			xColIdx = xColIdx + 1 %>
	<tr>
		<%'順位%>
		<td class="<%=apstrBGColor%> cell_right"><%=apstrMeisaiData(P_CON_COL_JYUNI, xIdx)%></td>
		<%'ﾒﾆｭｰCD%>
		<td class="<%=apstrBGColor%> cell_right"><%=apstrMeisaiData(P_CON_COL_MENU_CD, xIdx)%></td>
		<%'ﾒﾆｭｰ名称%>
		<td class="<%=apstrBGColor%> cell_left" nowrap><%=apstrMeisaiData(P_CON_COL_MENU_NM, xIdx)%></td>
		<%'原価率%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_GENKARITUSU, xIdx)*100, 2)%>%</td>
		<%'数量%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_SURYO, xIdx),0)%></td>
		<%'売価%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_BAIKA, xIdx), 0)%></td>
		<%'売上金額%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_BAIKAKIN, xIdx), 0)%></td>
		<%'原価%>
		<td class="<%=apstrBGColor%> cell_right cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_GENKA, xIdx), 0)%></td>
		<%'原価金額%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_GENKAKIN, xIdx), 0)%></td>
		<%'粗利%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_ARARI, xIdx), 0)%></td>
		<%'構成比%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KOUSEIHI, xIdx), 1)%>%</td>
		<%'累計比%>
		<td class="<%=apstrBGColor%> cell_right"><%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_RUIKEIHI, xIdx), 1)%>%</td>
		<%'ランク%>
		<td class="<%=apstrBGColor%> cell_center"><%=apstrMeisaiData(P_CON_COL_RANK, xIdx)%></td>
	</tr>

<%		Else %>
<%' 合計部 %>
	  <%' ﾒﾆｭｰｸﾞﾙｰﾌﾟ/部門合計(ﾒﾆｭｰ別の場合は表示しない) %>
<%			xColIdx = 0
			If CLng(apintPrevTani) <> 1 Then
				'原価率の計算
				apstrSumGenRitsu = "0.00"
				If Not IsNull(apstrMeisaiData(P_CON_COL_SUM_GENKA, xIdx)) And Not IsNull(apstrMeisaiData(P_CON_COL_SUM_URIAGE, xIdx)) Then
					If CCur(apstrMeisaiData(P_CON_COL_SUM_GENKA, xIdx)) > 0  And CCur(apstrMeisaiData(P_CON_COL_SUM_URIAGE, xIdx)) > 0 Then
						xCalc = CCur(apstrMeisaiData(P_CON_COL_SUM_GENKA, xIdx)) / CCur(apstrMeisaiData(P_CON_COL_SUM_URIAGE, xIdx)) * 100
						apstrSumGenRitsu = cfRoundFormatNumber(xCalc, 2)
					End If
				End If
				apstrSumGenRitsu = CStr(apstrSumGenRitsu) & "%"
				
				'構成比の計算
				Dim xSumItem		'合計
				Dim xTotalSumItem	'総合計
				
				'出力順により、構成比の算出対象項目を変える
				Select Case CLng(apintSort)
					Case 1  '金額順
						xSumItem = apstrMeisaiData(P_CON_COL_SUM_URIAGE, xIdx)
						xTotalSumItem = apstrMeisaiData(P_CON_COL_TOTAL_URIAGE, xIdx)
					Case 2  '数量順
						xSumItem = apstrMeisaiData(P_CON_COL_SUM_SURYO, xIdx)
						xTotalSumItem = apstrMeisaiData(P_CON_COL_TOTAL_SURYO, xIdx)
					Case 3  '粗利順
						xSumItem = apstrMeisaiData(P_CON_COL_SUM_ARARI, xIdx)
						xTotalSumItem = apstrMeisaiData(P_CON_COL_TOTAL_ARARI, xIdx)
				End Select
				
				apstrSumKouseihi = "0.0"
				
				
				If Not IsNull(xSumItem) And Not IsNull(xTotalSumItem) Then
					If CCur(xSumItem) > 0 And CCur(xTotalSumItem) > 0 Then
						xCalc = CCur(xSumItem) / CCur(xTotalSumItem) * 100
						apstrSumKouseihi = cfRoundFormatNumber(xCalc,1)
					End If
				End If
				apstrSumKouseihi = CStr(apstrSumKouseihi) & "%"
%>
	<tr>
		<td class="cell_header" colspan="2"><%=apstrMenuGNM%>合計</td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%=apstrSumGenRitsu%></td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SUM_SURYO, xIdx))%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SUM_URIAGE, xIdx))%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SUM_GENKA, xIdx))%></td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SUM_ARARI, xIdx))%></td>
		<td class="sub_cell_field cell_right"><%=apstrSumKouseihi%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field">&nbsp;</td>
	</tr>
<%			End If %>
<%		End If %>
<%	Next %>
	<%' 店舗合計 %>
	<tr>
		<td class="cell_header cell_center" colspan="3"><%=apstrTotalTitle%></td>
		<td class="sub_cell_field cell_right"><%=apstrTotalGenRitsu%></td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_TOTAL_SURYO, 0))%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_TOTAL_URIAGE, 0))%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_TOTAL_GENKA, 0))%></td>
		<td class="sub_cell_field cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_TOTAL_ARARI, 0))%></td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field">&nbsp;</td>
		<td class="sub_cell_field">&nbsp;</td>
	</tr>
	</table>
	</div>
</form>
  
<!-- 明細検索条件の設定 -->
<% Call asSetMeisaiSearchItem() %>

<!-- 詳細分析ﾎﾞﾀﾝを表示する -->
<script language="javascript">
<!--
	// 詳細分析ボタンを表示
	asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
	
	// 地区別・業態別の場合、店舗ﾏﾙﾁ選択の初期値に業態/地区に紐付く
	// 店舗のINDEXを設定する
	if ('<%=CLng(apintTenpoTan)%>' != '3' && '<%=apstrTenpoIndex%>' != ''){
		frmKensaku.hidSelTenpo.value = '<%=apstrTenpoIndex%>';
	}
	
	// 検索条件Cookie保存
	asjSetCookieForPageMove();
-->
</script>
<%
End Sub
%>

<%
Sub asErrorHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*            : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xMsg  'エラーメッセージ

	Select Case xErr
		Case SQL_DATA_NONE
		'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case SQL_DATA_DEL
			'「ユーザによりデータが削除されています<br>検索をやり直してください」
			xMsg = MSG_ERR002
		Case 1
			'「企業マスタより決算月・決算日を取得できませんでした」
				xMsg = MSG_INF009
		Case 3
			'「売上基本マスタに必要なデータが存在しませんでした」
			xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
		Case 4
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
			xMsg = MSG_ERR018
		Case 5
			'「ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください」
			xMsg = MSG_ERR019
		Case 6 
			' 「参照期間外です。<br>年度：yyyy、月度：yyyy/mm、日：yyyy/mm/dd以降のデータが参照可能です。」
			xMsg = "参照期間外です。<br>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。"
		Case Else
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	End Select

	If CLng(xErr)<>SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false,apstrSystemDate)
		End If
	End If

	'HTML作成
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	If apHeaderDispFlg = True Then 
		'明細検索条件の設定
		Call asSetMeisaiSearchItem() %>
	<!-- ｴﾗｰ画面ﾌｫｰﾑ開始 -->
		<form name="frmMeisai">
<%
		Call asMakeKensakuInfoHTML(xErr)
	Else %>
		<form name="frmMeisaiErr">
<%	End If %>
	
	<br>
	<table height="50px" width="850px">
	<tr align="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
	</table>
  </form>
  
<%	'DBｴﾗｰ時以外は詳細分析ボタンを表示する(明細表示時のみ)
	If CLng(xErr)<>SQL_NG And CLng(apintDispMode) = P_CON_MEISAI Then %> 
		<script language="javascript">
		<!--
			asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			
			// 地区別・業態別の場合、店舗ﾏﾙﾁ選択の初期値に業態/地区に紐付く
			// 店舗のINDEXを設定する
			if ('<%=CLng(apintTenpoTan)%>' != '3' && '<%=apstrTenpoIndex%>' != ''){
				frmKensaku.hidSelTenpo.value = '<%=apstrTenpoIndex%>';
			}
			
			// 検索条件Cookie保存
			asjSetCookieForPageMove();
		-->
		</script>
<%	End If

End Sub
%>

<%
Sub asSetMeisaiSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetMeisaiSearchItem() 
'*  機能概要　: 明細検索条件(企業CD・店舗CD)を設定する
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'************************************************************************
%>
<script language="javascript">
<!--
	// 出力区分が地区・業態の場合、地区業態CDを隠し項目に設定、店舗CDには
	// その地区・業態のTOP1の店舗CDを設定する(遷移用)
	var jOutKbn = '<%=apintTenpoTan%>';
	var jChohyo = '<%=apintOutKei%>';
	
	if ( (jOutKbn != 3) && jChohyo == 2){
		// 地区計/業態計の場合、選択している企業CD+TOP1の店舗CD
		frmKensaku.hidselMeisaiKigyo.value = '<%=apMeisaiKigyoCd%>';
		frmKensaku.hidselMeisaiTenpo.value  = '<%=apstrDmyTenpoCd%>';
		frmKensaku.hidselMeisaiChiGyo.value = '<%=apMeisaiTenpoCd%>';
			
	} else {
		// 区分店舗、地区・業態の合計以外の場合
		frmKensaku.hidselMeisaiKigyo.value  = '<%=apMeisaiKigyoCd%>';
		frmKensaku.hidselMeisaiTenpo.value  = '<%=apMeisaiTenpoCd%>';
		frmKensaku.hidselMeisaiChiGyo.value = '';
	}
-->
</script>
<%
End Sub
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

	xYearFrom = Request("TaisyoFrom_Year")
	xMonthFrom = right("00" & Request("TaisyoFrom_Month"),2)
	xDayFrom = right("00" & Request("TaisyoFrom_Day"),2)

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