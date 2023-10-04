<!-- crw.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#include FILE="../../../food/common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar380/common_vbscript.asp"-->
<% Response.Buffer = TRUE
'************************************************************************
'*  ファイル名	   : crw.asp
'*  機能概要	   : レポート表示
'*  備考		   :
'*  更新履歴　　　 : Rev 11.7.4   新規作成 by 池松
'*                 : Rev 14.10.21 includeファイルの変更  by 末永
'*                 : Rev 15.6.4   <colgroup>廃止 by 田中
'*                 : Rev 15.7.29  粗利等の合計が絶対値の合計となっている不具合対応(cfChgKingaku廃止) 
'*                 :              構成比が正しく出力されない不具合対応 by tamura
'*                 : Rev 15.12.10 出力パターン２ 時間別の場合、Toの時間まで含まれてしまうバグ修正 by tamura
'*                 : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                 : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*                 : Rev 23.10.4  【保守対応】時間帯が10個指定されている場合に時間帯の並び順が不正になる不具合対応(help-10231) by 田坂
'************************************************************************

'ログイン情報
Dim aplngKigyoCd				'所属企業コード
Dim apintTenpoKbn				'店舗区分
Dim apstrSessionID				'SessionId
Dim apstrSystemDate				'ｼｽﾃﾑ日付
Dim apstrSvrUserId          	'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apFcOwnerKigyoCd			'FCｵｰﾅｰ企業
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分

'明細ﾃﾞｰﾀ情報
Dim apstrMeisaiData()           '明細ﾃﾞｰﾀ
Dim apstrSelTenpoData()			'店舗セレクトボックス用データ
Dim apstrTotalData()            '明細データ(時間帯合計用)
Dim apintTenpoCnt               '店舗セレクトボックス件数

'検索条件
Dim apintJyoken					'検索条件(年度/月度/日)
Dim apintKikan                  '検索条件(単日/範囲)
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apintSort					'ｿｰﾄ順
Dim apstrRankValue				'選択ﾗﾝｸ
Dim apintTimeKbn				'出力区分(時間帯/時間)
Dim apstrselTimeTbl				'時間帯
Dim apstrFromTime				'時間FROM
Dim apstrToTime					'時間To
Dim apstrPrevTime				'出力時間区分
Dim apstrStartTime				'営業開始時間
Dim apintPrevTani				'出力パターン
Dim apintPreKbn					'出力区分
Dim apstrSelTenpo				'店舗選択値
Dim apstrSelMeisai              '地区/業態選択値
Dim apstrSelectTenpoCd          '明細抽出条件店舗CD
Dim apintCyouHyo				'出力内容(地区・業態)
Dim apintSyuturyoku				'出力内容(店舗)
Dim apstrSelKigyoCd				'選択企業コード
Dim apstrSelKigyoNm				'企業名称(ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ時表示)
Dim apstrMeisaiRPTHeader        '対象日(明細表示用)

Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apRankA						'Aランク
Dim apRankB						'Bランク
Dim apGyotai					'業態CD(地区別時、地区CD)
Dim apDmyGyotai					'業態CD(地区別時のみ設定)
Dim apGyotaiTotal				'業態CD(カンマ区切り、合計出力用)
Dim apDataFlg					'データ有無

'ﾚﾎﾟｰﾄ用変数
Dim apstrRPTHeader				'対象日ﾍｯﾀﾞ(ﾚﾎﾟｰﾄﾍｯﾀﾞ)
Dim strWkSql					'ﾃﾞｰﾀ抽出SQL

Dim apintFcKbn					'FC企業区分
Dim apstrKiten					'基点日
Dim apintDispMode				'明細表示ﾓｰﾄﾞ(1:画面, 2:PDF)
Dim apintWkCreate				'Wk作成ﾌﾗｸﾞ
Dim apstrSelectSysDate			'Wk作成日
Dim apstrPGID					'ﾌﾟﾛｸﾞﾗﾑID
Dim apintAddJyoken              '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apMeisaiKigyoCd				'企業CD(引数)
Dim apMeisaiTenpoCd				'店舗CD(引数)
Dim apstrDmyTenpoCd             '地区業態選択時店舗CD(地区・業態のTOP1)
Dim apstrTenpoIndex				'地区別・業態別の場合に紐づく店舗のINDEX

Dim apstrDateF_F				'明細対象期間FROM(日付)
Dim apstrDateT_T				'明細対象期間TO(日付)
Dim apintErrorCd				'総合計出力ｴﾗｰ判定用CD
Dim apHeaderDisp				'検索条件情報表示ﾌﾗｸﾞ

Dim apstrSanshoNendo            '参照年度
Dim apstrSanshoGatudo           '参照月度
Dim apstrSanshoDay              '参照日付
Dim apintOutKbn                 '出力区分(0:企業/1:地区/2:業態/3:店舗)
Dim aparrKigyoCd()              '企業ｺｰﾄﾞ
Dim aplngSelCdList              'ｾﾚｸﾄﾎﾞｯｸｽ選択値(企業/地区/業態/店舗)
Dim apintResult                 '処理結果
Dim apstrSanshoSysDate          '参照年度と比較するためのSYS年度

Const P_CON_MEISAI = "1"        '明細表示(画面)

'DBｶﾗﾑ
Const P_CON_COL_TENKO_CD      = 6   '天候CD
Const P_CON_COL_TIMEZONE_NM   = 8   '時間帯名称
Const P_CON_COL_RANK_A		  = 29  'ランクA
Const P_CON_COL_RANK_B		  = 30  'ランクB
Const P_CON_COL_JYUNI		  = 35	'順位
Const P_CON_COL_MENUGROUPKEY  = 13  'メニューグループKEY
Const P_CON_COL_MENUBUMONCD   = 16  'メニュー部門コード
Const P_CON_COL_MENUBUMONNM   = 17  'メニュー部門名称
Const P_CON_COL_MENU_CD       = 18  'メニューコード
Const P_CON_COL_MENU_NM		  = 19  'メニュー名称
Const P_CON_COL_GENKARITSU    = 20  '原価率
Const P_CON_COL_SURYO	      = 21  '数量
Const P_CON_COL_BAIKA		  = 22  '売価
Const P_CON_COL_BAIKAKIN	  = 23  '売上金額
Const P_CON_COL_GENKA         = 24  '原価
Const P_CON_COL_GENKAKIN      = 25  '原価金額
Const P_CON_COL_ARARI         = 26  '粗利
Const P_CON_COL_SUM_URIAGE    = 28  '売上(部門合計)	
Const P_CON_COL_RANK		  = 33  'ﾗﾝｸ
Const P_CON_COL_RUIKEIHI      = 32  '累計比
Const P_CON_COL_KOUSEIHI      = 31  '構成比
Const P_CON_COL_KEYCD         = 41  '改ページキー

'DBｶﾗﾑ(合計用)
Const P_CON_COL_TOTAL_SURYO    = 0
Const P_CON_COL_TOTAL_ARARI    = 1
Const P_CON_COL_TOTAL_GENKA    = 2
Const P_CON_COL_TOTAL_URIAGE   = 3
Const P_CON_COL_TOTAL_TIMEZONE = 4
Const P_CON_COL_TOTAL_TIMECD   = 5

'総合計時企業CD+店舗CD
Const P_CON_TOTALSUM_CD		   = "9999999999999"

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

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
'*  更新履歴  : Rev 11.7.4 新規作成 by 池松
'*  　　　　  : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　セッション値　取得
	'----------------------------------------------
	aplngKigyoCd	 = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分
	apintFcKbn       = CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSessionID   = session.SessionID					'SESSIONID	
	apstrSystemDate  = cfSetDatetime()						'システム日付
	apstrSvrUserId   = Session("LogonId")					'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrPGID        = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	
	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintTenpoKbn = request("tenpoKbn")					    '店舗区分
	xTemp = replace(Request("selTenpoList")," ","")		'選択店舗ｾｯﾄ
	apstrSelTenpo = xTemp

	'引継企業CD
	If apintFcKbn = 1 Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	
	apintSort = Request("rdoSort")					'ｿｰﾄ順
	apintPrevTani = Request("rdoPrevTani")			'出力ﾊﾟﾀｰﾝ(ﾒﾆｭｰ別/部門別)
	apintTimeKbn = Request("rdoJikanTani")			'出力ﾊﾟﾀｰﾝ(時間帯別/時間別)
	apintPreKbn = Request("rdoTenpoTani")			'出力区分(地区別/業態別/店舗別/総合計)
	apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
	
	If apintTimeKbn = "1" Then
	'時間帯
		apstrselTimeTbl = Request("selTime")		'時間帯	
	Else
	'時間
		apstrFromTime = CCur(Request("selFHour")) + CCur(Request("selFMin")/60)
		apstrToTime = CCur(Request("selTHour")) + CCur(Request("selTMin")/60)
	End If
	apstrStartTime = CCur(left(Request("hidSTime"),2)) + CCur(right(Request("hidSTime"),2)/60)
	apstrPrevTime = Request("prevTime")		'出力時間区分
	
	apstrSelMeisai = Request("selMeisaiList")   '地区/業態/店舗ﾘｽﾄ選択値
	apstrRankValue = Request("selRankList")		'選択ﾗﾝｸ
	apintJyoken = Request("rdoJyoken")			'検索条件(年度/月度/日)
	apintKikan = Request("rdoKikan")			'検索条件(単日/範囲)
	apintSyuturyoku = Request("shuturyokuKbn")  '出力内容(店舗)
	
	'出力区分
	Select Case apintPreKbn
	Case "1"	'地区
		apintCyouHyo = Request("rdoList")
	Case "2"	'業態
		apintCyouHyo = Request("rdoList")
	Case "3"	'店舗(明細)
		If CLng(apintSyuturyoku) = 1 Then
			'総合計のみ
			apintCyouHyo = 2
		Else
			apintCyouHyo = 1
		End If
	End Select

	If apstrSelTenpo = "0" or apintTenpoKbn = 0 Then
		'店舗未選択時は、基点日を条件に追加しない
		apstrKiten = ""
	Else
		'店舗未選択時は、基点日を条件に追加
		apstrKiten = Request("kitenbi")               '基点日
	End If
	
	apintDispMode = Request("dispMode")		 	  '表示ﾓｰﾄﾞ【1:画面明細/2:PDF】
	apintAddJyoken = Request("addJyokenTenpo")    '検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintWkCreate = Request("wkCreateFlg")        'Wk作成ﾌﾗｸﾞ【1:Wk作成する/0：Wk作成しない】
	apstrSelectSysDate = Request("wkCreateDate")  'Wk作成日付
	if cstr(apstrSelectSysDate) = "" then
		'初回起動時はシステム日付を入れる
		apstrSelectSysDate = apstrSystemDate
	end if

	apMeisaiKigyoCd = Request("searchKigyoCd")
	
	'引継出力区分が地区・業態かつ合計の場合、上位CDを設定
	if (CLng(apintPreKbn) = 1 or CLng(apintPreKbn) = 2) and CLng(apintCyouHyo) = 2 then
		apMeisaiTenpoCd = Request("searchJyouiCd")
	else
		apMeisaiTenpoCd = Request("searchTenpoCd")
	end if
	
	If apMeisaiKigyoCd <> "" and apMeisaiTenpoCd <> "" Then
		apstrSelectTenpoCd = cstr(Right("00000000" & apMeisaiKigyoCd, 8)) & _
		                     cstr(Right("00000" & apMeisaiTenpoCd, 5))
	Else
		apstrSelectTenpoCd = ""
	End If
	
	'店舗ｾﾚｸﾄﾎﾞｯｸｽ件数初期化
	apintTenpoCnt = 0
	
	'INSERTﾃﾞｰﾀ有無判定ﾌﾗｸﾞ初期化
	apDataFlg = False
	
	'ｴﾗｰｺｰﾄﾞ初期化
	If Request("totalDataChkError") = "" Then
		apintErrorCd = 0
	Else
		apintErrorCd = CLng(Request("totalDataChkError"))
	End If


	'ｴﾗｰ発生時、検索条件赤枠非表示
	apHeaderDisp = False
	
	'明細用ﾍｯﾀﾞ文言変数初期化
	apstrMeisaiRPTHeader = ""

	'----------------------------------------------
	'参照期間対象ﾁｪｯｸ(管理者以外)
	'----------------------------------------------
    If Trim(Session("ComType")) <> CON_ASPIT Then
        If CLng(apintFcKbn) = SYS_PORTAL_ID_LOGIN_KBN_NORMAL Then
            '本部・店舗
            aplngSelCdList = aplngKigyoCd
            apintOutKbn = 0                 '本部・店舗は企業固定
        Else
            If apstrSelKigyoCd = "0" Then
                aplngSelCdList = apstrSelMeisai
                apintOutKbn = apintPreKbn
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
                    Call asErrorHTML(7)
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
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub

	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSystemDate)
	End If
    
	'明細表示・かつ地区別/業態別の場合、地区/業態に紐づくすべての
	'店舗のINDEXを取得する
	if apintDispMode = P_CON_MEISAI and CLng(apintPreKbn) <> 3 Then
		if not (afGetTenpoIndex) then
			Exit Sub
		end if
	end if
	
	'対象日付ﾍｯﾀﾞ文言作成 + Wk作成
	If afWkCreateExecute = False Then
		Exit Sub
	End If

	'----------------------------------------------
	'明細ﾃﾞｰﾀ取得
	'----------------------------------------------
	If apintDispMode = 1 Then
		'セレクトボックス用店舗データ取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If
	End If
	
	If afGetMeisaiData = False Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'検索結果表示(画面 or PDF)
	'----------------------------------------------
	If apintDispMode = 1 Then
		'明細画面表示
		Call asMakeMeisaiHTML
	Else 
		If (afOpenReportHTML=false) Then
			Exit Sub
		End If
	End If

End Sub
%>

<%
Function afWkCreateExecute()
'************************************************************************
'*  関数名　　: Function afWkCreateExecute() 
'*  機能概要　: Wk作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xTenpoData		'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim xTemp			'Temp
Dim xSelField		'選択条件(フィールド名)
Dim xTblNm          '選択テーブル名
Dim xSql			'SQL文字列
Dim xCnt			'ﾃﾞｰﾀ件数
Dim xIdx			'INDEX
Dim xResult			'処理結果
Dim xTaisyoKigyo()	'対象企業ﾃﾞｰﾀ
Dim xKigyoCd
'対象期間・ﾗﾝｸﾁｪｯｸ用変数
Dim xWk_DateF_F
Dim xWk_DateT_T
Dim xWk_RankA
Dim xWk_RankB
Dim xTotalFlg

	afWkCreateExecute = False
	
	xTotalFlg = True
	
	If apMeisaiKigyoCd <> "" and apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
		'企業が特定されている場合、その企業(総合計時除く)
		xKigyoCd = apMeisaiKigyoCd
	Else
		'企業未特定時は、検索条件で選択された企業
		xKigyoCd = apstrSelKigyoCd
	End If

	'時間帯相違チェック(時間帯別指定・かつ時間帯名称未選択時のみ)
	If apintTimeKbn = 1 and apstrselTimeTbl = "0" Then
		If afChkTimeZone(xKigyoCd) = False Then
			xTotalFlg = False
			'ｴﾗｰｺｰﾄﾞ=0 … 相違ﾁｪｯｸｴﾗｰ以外(DBｴﾗｰなど)の場合、処理終了
			If apintErrorCd = 0 Then
				Exit Function
			End If
			
			'総合計・合計のみの場合、ｴﾗｰで終了
			If CLng(apintCyouHyo) = 2 and apintErrorCd <> 0 Then
				Call asErrorHTML(apintErrorCd)
				Exit Function
			End If
		End If
	End If

	'地区の場合ﾗﾝｸﾁｪｯｸを行う
	select case CLng(apintPreKbn)
	case 1
		xSelField="地区CD"
		if CLng(apintCyouHyo)=2 then
		'地区計表示ﾁｪｯｸ(ﾗﾝｸ)
			xSql = " SELECT 企業CD,地区CD,COUNT(ARANK),COUNT(BRANK)"
			xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) ARANK"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) BRANK"
			xSql = xSql & " FROM M_店舗"
			xSql = xSql & " INNER JOIN M_売上基本 ON M_店舗.企業CD=M_売上基本.企業CD"
			xSql = xSql & " LEFT JOIN M_売上業態基本 ON M_店舗.企業CD=M_売上業態基本.企業CD AND M_店舗.業態CD=M_売上業態基本.業態CD"
			
			'店舗絞込み
			xSql = xSql & " INNER JOIN ("
			xSql = xSql &     cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & " ON "
			xSql = xSql & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
			xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
			
			'地区が選択されている場合、地区での絞り込みを行う
			If CStr(apstrSelMeisai) <> "0" Then
				xSql = xSql & " INNER JOIN " 
				xSql = xSql & "(SELECT 企業CD,地区CD FROM M_地区 "
				xSql = xSql & " WHERE "
			   xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
				xSql = xSql & " ) M_地区 "
				xSql = xSql & " ON "
				xSql = xSql & "  M_地区.企業CD = M_店舗.企業CD AND "
				xSql = xSql & "  M_地区.地区CD = M_店舗.地区CD "
			End If

			xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ",IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B)) WK_対象"
			xSql = xSql & " GROUP BY 企業CD,地区CD"
			xSql = xSql & " HAVING COUNT(ARANK)>1 OR COUNT(BRANK)>1"
			xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
			Select Case xResult
			Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理(続行)
			Case SQL_NG
			'Dbエラー時処理
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
				Exit Function
			Case Else
				'ﾗﾝｸﾁｪｯｸｴﾗｰ
				Call asErrorHTML(5)
				Exit Function
			End Select	
		End If
	Case 2
		xTblNm = "M_業態"
		xSelField="業態CD"
	Case 3
		xTblNm = "M_店舗"
		xSelField="店舗CD"
	Case Else
		xSelField=""
	End Select

	If CLng(apintPreKbn)=1 Then
		
		'2011/08/02 by Nishino start 地区の設定取得方法を業態と合わせる
		'表示対象企業取得(企業単位)
		'xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,キーCD"
		'xSql = xSql & " FROM M_企業"
		
		'店舗絞り込み
		'xSql = xSql & "  INNER JOIN ( "
		'xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		'xSql = xSql & "  ) WK_選択店舗 "
		'xSql = xSql & "  ON "
		'xSql = xSql & "  M_企業.企業CD = WK_選択店舗.企業CD "
		
		'If CStr(apstrSelMeisai) <> "0" and CLng(apintPreKbn) <> 4 Then
		'	'地区名称選択あり、且つ、総合計でない場合、地区CDで絞込み
		'	xSql = xSql & " INNER JOIN " 
		'	xSql = xSql & "(SELECT 企業CD FROM M_地区 "
		'	xSql = xSql & " WHERE "
		'   xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
		'	xSql = xSql & " ) M_地区 "
		'	xSql = xSql & " ON M_地区.企業CD = M_企業.企業CD "
		'End If
		
		'If CLng(apintPreKbn)=1 Then		'地区
		'	xSql = xSql & " INNER JOIN"
		'	xSql = xSql & " (SELECT 企業CD,0 キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本 UNION"
		'	'地区計のときは、地区毎にループ
		'	If CLng(apintCyouHyo)=2 And CLng(apintPreKbn)=1 Then
		'		xSql = xSql & "  SELECT M_売上業態基本.企業CD,地区CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本"
		'		xSql = xSql & "  LEFT JOIN M_地区 ON M_売上業態基本.企業CD = M_地区.企業CD) M_基本"
		'	Else  
		'		xSql = xSql & "  SELECT 企業CD,業態CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本) M_基本"			
		'	End If
		'Else					'総合計
		'	xSql = xSql & " INNER JOIN"
		'	xSql = xSql & " (SELECT 企業CD,0 キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本) M_基本"
		'End If
		'xSql = xSql & " ON  M_企業.企業CD=M_基本.企業CD"
		'xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,キーCD "
		'xSql = xSql & " ORDER BY M_企業.企業CD,M_基本.キーCD"
		
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,"
		xSql = xSql & " IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),"
		xSql = xSql & " M_店舗.地区CD"
		
		'地区・店舗明細の場合のみ、業態CD取得
		If CLng(apintCyouHyo)=1 Then
			xSql = xSql & ",M_店舗.業態CD "
		End If
		
		xSql = xSql & " FROM M_企業"
		
		'表示対象店舗絞込み
		xSql = xSql & " INNER JOIN M_店舗 ON M_店舗.企業CD = M_企業.企業CD "
		xSql = xSql & " INNER JOIN ("
		xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & "ON "
		xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		If left(apstrSelMeisai,8)<>"0" And CLng(apintTenpoTan)<>3 Then
			'地区選択ありの場合、且つ、総合計でない場合
			xSql = xSql & " INNER JOIN " 
			xSql = xSql & "(SELECT 企業CD,地区CD FROM M_地区 "
			xSql = xSql & " WHERE "
		   xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
			xSql = xSql & " ) M_地区 "
			xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
		End If

		xSql = xSql & " INNER JOIN M_売上基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上基本.企業CD"
		xSql = xSql & " LEFT JOIN M_売上業態基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上業態基本.企業CD"
		xSql = xSql & " AND M_店舗.業態CD=M_売上業態基本.業態CD"
	
		xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,"
		xSql = xSql & " IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),"
		xSql = xSql & " M_店舗.地区CD"
		'地区・店舗明細の場合のみ、業態CDをｸﾞﾙｰﾌﾟ化条件に含める
		If CLng(apintCyouHyo)=1 Then
			xSql = xSql & ",M_店舗.業態CD "
		End If
		xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.地区CD"
		'地区・店舗明細の場合のみ、業態CDをｸﾞﾙｰﾌﾟ化条件に含める
		If CLng(apintCyouHyo)=1 Then
			xSql = xSql & ",M_店舗.業態CD "
		End If
		'2011/08/02 by Nishino end
		
	Else
		'業態・店舗の場合
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
		xSql = xSql & " FROM M_企業"
		
		'店舗絞り込み
		xSql = xSql & "  INNER JOIN M_店舗 ON M_店舗.企業CD = M_企業.企業CD "
		xSql = xSql & "  INNER JOIN ( "
		xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
		xSql = xSql & "  ) WK_選択店舗 "
		xSql = xSql & "  ON "
		xSql = xSql & "  M_企業.企業CD = WK_選択店舗.企業CD AND "
		xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		If CStr(apstrSelMeisai) <> "0" And CLng(apintPreKbn) = 2 Then
			'名称選択あり、且つ、業態別の場合、業態CDで絞込み
			xSql = xSql & " INNER JOIN " 
			xSql = xSql & "(SELECT 企業CD, " & xSelField & " FROM " & xTblNm & " "
			xSql = xSql & " WHERE "
			xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR," & xSelField & "),4)) IN (" & apstrSelMeisai & ")"
			xSql = xSql & " ) " & xTblNm & " "
			xSql = xSql & " ON " & xTblNm & ".企業CD = M_企業.企業CD AND "
			xSql = xSql & xTblNm & "." & xSelField & " = M_店舗." & xSelField & " "
		End If
		
		xSql = xSql & " INNER JOIN M_売上基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上基本.企業CD"
		xSql = xSql & " LEFT JOIN M_売上業態基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上業態基本.企業CD"
		xSql = xSql & " AND M_店舗.業態CD=M_売上業態基本.業態CD"
		xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称, "
		xSql = xSql & " IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B), M_店舗.業態CD"
		xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD"
	End If
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,False)		
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Exit Function
	End Select
	
	'相違ﾁｪｯｸﾌﾗｸﾞ
	Dim xRankChkFlg
	Dim xKikanChkFlg	

	xRankChkFlg = True
	xKikanChkFlg = True
	apGyotaiTotal = ""

	'対象企業分ループ
	For xIdx=0 To xCnt-1	

		'◆ メイン処理 ◆
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrKessanD = xTaisyoKigyo(1,xIdx)			'決算日
		apstrKessanM = xTaisyoKigyo(2,xIdx)			'決算月
		apintNendoFlg = CLng(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = CLng(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apRankA = xTaisyoKigyo(6,xIdx)				'Aランク
		apRankB = xTaisyoKigyo(7,xIdx)				'Bランク
		
		'地区別の場合、地区・業態CDを渡す
		If CLng(apintPreKbn)=1 Then 
			apGyotai    = xTaisyoKigyo(8,xIdx)		'地区CD
			'地区・店舗明細の場合のみ、業態CDをｸﾞﾙｰﾌﾟ化条件に含める
			If CLng(apintCyouHyo)=1 Then
				apDmyGyotai = xTaisyoKigyo(9,xIdx)	'業態CD
			End If
			
		Else
			apGyotai = xTaisyoKigyo(8,xIdx)			'業態CD
		End If
		
		If CStr(apintPreKbn) = "1" and CLng(apintCyouHyo)=1 Then
			'地区・店舗明細の場合
			If apGyotaiTotal = "" Then
				apGyotaiTotal = apDmyGyotai
			Else
				apGyotaiTotal = apGyotaiTotal & "," & apDmyGyotai
			End If
		Else
			If apGyotaiTotal = "" Then
				apGyotaiTotal = apGyotai
			Else
				apGyotaiTotal = apGyotaiTotal & "," & apGyotai
			End If
		End If
		
		'対象日付・累積日付を取得
		Call asGetHiduke
		
		'明細表示用対象日付の保存
		If apstrMeisaiRPTHeader = "" Then
			apstrMeisaiRPTHeader = apstrRPTHeader
		End If

		'ｻﾞｰ・SVRの場合、自企業と同じ企業日付を設定(存在すれば)
		If CLng(apintFcKbn) = 2 or CLng(apintFcKbn) = 3 Then
			If CStr(apstrSelKigyoCd) = CStr(aplngKigyoCd) Then
				apstrMeisaiRPTHeader = apstrRPTHeader
			End If
		End If

		'企業が特定されている場合は、その企業の対象日
		If apMeisaiKigyoCd <> "" and CStr(apMeisaiKigyoCd) = CStr(Right("00000000" & apstrSelKigyoCd, 8)) Then
			apstrMeisaiRPTHeader = apstrRPTHeader
		End If
		
		'Wk未作成時は、対象期間文言を作成し、抜ける
		If CLng(apintWkCreate) = 0 Then
			afWkCreateExecute = True
			Exit Function
		End If
		
		'対象範囲･ﾗﾝｸ比較
		if xWk_DateF_F<>apstrDateF_F and xWk_DateF_F<>"" then
			xTotalFlg=false
			xKikanChkFlg = False
		end if
		if xWk_DateT_T<>apstrDateT_T and xWk_DateT_T<>"" then
			xTotalFlg=false
			xKikanChkFlg = False
		end if
		if xWk_RankA<>cstr(apRankA) and xWk_RankA<>"" then
			xTotalFlg=false
			xRankChkFlg = False
		end if
		if xWk_RankB<>cstr(apRankB) and xWk_RankB<>"" then
			xTotalFlg=false
			xRankChkFlg = False
		end if
		
		'ﾗﾝｸﾁｪｯｸｴﾗｰ時(業態別時除く)
		If Not(xRankChkFlg) and CLng(apintPreKbn) <> 2 Then
			apintErrorCd = 5
		End If
			
		'対象期間ﾁｪｯｸｴﾗｰ時
		If Not(xKikanChkFlg) Then
			apintErrorCd = 4
		End If
			
		'総合計出力判定(総合計のみ 選択時)
		'総合計出力NGの場合、ｴﾗｰﾒｯｾｰｼﾞを出して終了
		If CLng(apintCyouHyo) = 2 and apintErrorCd <> 0 Then
			Call asErrorHTML(apintErrorCd)
			Exit Function
		End If
	
		'WK作成(店舗明細)
		If CLng(apintSyuturyoku) <> 1 and CLng(apintCyouHyo) <> 2 Then
			'営業開始時間を取得する(店舗明細用)
			If Not(afGetOpenTime(False)) Then
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If
			
			If Not(afCreateWKTbl()) Then	
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If
		End If
		
		'ﾁｪｯｸ対象の対象期間・ﾗﾝｸを保存
		xWk_DateF_F=apstrDateF_F
		xWk_DateT_T=apstrDateT_T
		xWk_RankA=cstr(apRankA)
		xWk_RankB=cstr(apRankB)
	Next
	
	'総合計のWk作成処理(総合計作成対象の場合のみ実行)
	Dim xTempSyuturyoku
	
	If (CLng(apintSyuturyoku) <> 0 or CLng(apintCyouHyo) = 2) and xTotalFlg <> False Then
		xTempSyuturyoku = apintSyuturyoku
		
		'店舗明細+総合計の場合、総合計出力用にﾌﾗｸﾞを更新
		If CLng(apintSyuturyoku) = 2 Then
			apintSyuturyoku = 1
		End If
		
		'営業開始時間の最大を取得する(総合計用)
		If Not(afGetOpenTime(True)) Then
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
		
		If Not(afCreateWKTbl()) Then
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
		
		'総合計出力用に更新したﾌﾗｸﾞを戻す
		apintSyuturyoku = xTempSyuturyoku
	End If
	
	'PDF出力時、1件もINSERT対象がない場合は、ﾃﾞｰﾀ無しｴﾗｰで終了
	If Not(apDataFlg) and CLng(apintDispMode) <> P_CON_MEISAI Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	'WkのUPDATE(合計・ﾗﾝｸほか)
	If Not(afWkUpdate) Then
		Exit Function
	End If

	afWkCreateExecute = True

End Function
%>

<%
Function afChkTimeZone(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afChkTimeZone() 
'*  機能概要　: 時間帯相違チェック
'*  引数　　　: xKigyoCd: 処理対象企業CD
'*  戻り値　　: ﾁｪｯｸOK: True / ﾁｪｯｸNG: False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResult
Dim xIdx
Dim xChkFlg
Dim xOldKey

	afChkTimeZone = False

	'M_時間帯またはM_時間帯業態より時間帯を取得する
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) AS 出力順, "
	xSql = xSql & " ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間) AS 開始時間,"
	xSql = xSql & " ISNULL(M_時間帯業態.開始分, M_時間帯.開始分) AS 開始分, "
	xSql = xSql & " ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間) AS 終了時間, "
	xSql = xSql & " ISNULL(M_時間帯業態.終了分, M_時間帯.終了分) AS 終了分, "
	xSql = xSql & " ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) AS 時間帯名称 "
	xSql = xSql & "FROM M_時間帯 "
	'対象店舗絞込
	xSql = xSql & "INNER JOIN M_店舗 ON M_店舗.企業CD = M_時間帯.企業CD " 
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, xKigyoCd, apstrSelTenpo)
	xSql = xSql & "  ) WK_選択店舗 "
	xSql = xSql & "  ON "
	xSql = xSql & "  M_時間帯.企業CD = WK_選択店舗.企業CD AND "
	xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
	
	'地区の場合は地区で、業態の場合は業態で絞る
	If CLng(apintPreKbn) = 1 and apstrSelMeisai <> "0" Then
		xSql = xSql & " INNER JOIN M_地区 ON "
		xSql = xSql & "	  M_地区.企業CD = M_店舗.企業CD AND "
		xSql = xSql & "	  M_地区.地区CD = M_店舗.地区CD AND "
		xSql = xSql & "   CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+"
		xSql = xSql & "	  RIGHT('0000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & apstrSelMeisai & ")"
	End If
	
	'業態の場合、業態で絞る
	If CLng(apintPreKbn) = 2 and apstrSelMeisai <> "0" Then
		xSql = xSql & " INNER JOIN M_業態 ON "
		xSql = xSql & "	  M_業態.企業CD = M_店舗.企業CD AND "
		xSql = xSql & "	  M_業態.業態CD = M_店舗.業態CD AND "
		xSql = xSql & "   CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+"
		xSql = xSql & "	  RIGHT('0000' + CONVERT(VARCHAR,M_業態.業態CD),4)) IN (" & apstrSelMeisai & ")"
	End If

	xSql = xSql & " LEFT JOIN M_時間帯業態 ON "
    xSql = xSql & "  M_時間帯業態.企業CD = M_店舗.企業CD AND M_時間帯業態.業態CD = M_店舗.業態CD "
    'GROUP BY
    xSql = xSql & "GROUP BY "
    xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順),"
    xSql = xSql & " ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間),"
    xSql = xSql & " ISNULL(M_時間帯業態.開始分, M_時間帯.開始分),"
    xSql = xSql & " ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間),"
    xSql = xSql & " ISNULL(M_時間帯業態.終了分, M_時間帯.終了分),"
    xSql = xSql & " ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称)"	
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,xData,False)		
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Exit Function
	End Select
	
	'同一出力順があれば、重複設定あり(⇒時間帯の設定が異なる)ｴﾗｰ
	xChkFlg = True
	xOldKey = ""
	For xIdx = 0 To Ubound(xData, 2)
		If xOldKey <> "" and CStr(xOldKey) = CStr(xData(0, xIdx)) Then
			xChkFlg = False
		End If
		xOldKey = xData(0, xIdx)
	Next
	
	If xChkFlg = False Then
		apintErrorCd = 6
		Exit Function
	End If
	
	afChkTimeZone = True
	
End Function	
%>


<%
Sub asGetHiduke()
'************************************************************************
'*  関数名　　: Sub asGetHiduke() 
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ/ﾍｯﾀﾞ文言作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************

'対象期間
Dim xYearFrom		'年FROM
Dim xMonthFrom		'月FROM
Dim xDayFrom		'日FROM
Dim xYearTo			'年TO
Dim xMonthTo		'月TO
Dim xDayTo			'日TO
Dim xTempFromF		'FROM(yyyy/mm/dd)		
Dim xTempToF		'TO(yyyy/mm/dd)	
Dim xTempFromT		'FROM(yyyy/mm/dd)	
Dim xTempToT		'TO(yyyy/mm/dd)	

	xYearFrom = Request("selFromYear")
	xMonthFrom = right("00" & Request("selFromMonth"),2)
	xDayFrom = right("00" & Request("selFromDay"),2)
	xYearTo = Request("selToYear")
	xMonthTo = right("00" & Request("selToMonth"),2)
	xDayTo = right("00" & Request("selToDay"),2)
	apstrRPTHeader = ""
	
	Select Case apintJyoken
	'年度指定
	Case "1"
		'対象期間(FROM)の月度と年度を取得
		Call csChangeNendo(xYearFrom,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xTempFromF,xTempToF)
		Call csGetGetudo(xTempFromF,apstrKessanD,apintGetudoFlg,apstrDateF)	'対象期間FROM
		
		If apintKikan = "1" Then
			'単年の場合は、TOにFROMの設定値を入れる
			xYearTo = xYearFrom
		End If
		'対象期間(TO)の月度と年度を取得
		Call csChangeNendo(xYearTo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,xTempFromT,xTempToT)
		Call csGetGetudo(xTempToT,apstrKessanD,apintGetudoFlg,apstrDateT)	'対象期間TO
		
		'ﾍｯﾀﾞ - TOとFROMが同じ場合は、"～" を表示しない
		If apintDispMode <> "1" Then
			'帳票出力時のみ、ﾀｲﾄﾙを印字
			apstrRPTHeader = apstrRPTHeader & "対象年： "
		End If
		apstrRPTHeader = apstrRPTHeader & left(xYearFrom,4) & "年度"
		
		If xYearFrom <> xYearTo Then
			apstrRPTHeader = apstrRPTHeader & " ～ " & left(xYearTo,4) & "年度"
		End If
					     
		apstrRPTHeader = apstrRPTHeader & "　" & _
						 left(xTempFromF,4) & "年" & _
					     mid(xTempFromF,6,2) & "月" & _
					     right(xTempFromF,2) & "日" & _
					     " ～ " & _
					     left(xTempToT,4) & "年" & _
					     mid(xTempToT,6,2) & "月" & _
					     right(xTempToT,2) & "日" 
	'月度指定
	Case "2"		
		apstrDateF = xYearFrom & "/" & xMonthFrom	'対象期間FROM
		Call csGetGetudoDate(apstrDateF,apstrKessanD,apintGetudoFlg,xTempFromF,xTempToF)
		
		If apintKikan = "2" Then
			apstrDateT = xYearTo & "/" & xMonthTo	'対象期間TO
		Else
			'単月の場合は、TOにFROMの設定値を入れる
			apstrDateT = apstrDateF
		End If
		'対象期間(TO)の月度日付を取得
		
		Call csGetGetudoDate(apstrDateT,apstrKessanD,apintGetudoFlg,xTempFromT,xTempToT)
		
		'ﾍｯﾀﾞ - TOとFROMが同じ場合は、"～" を表示しない
		If apintDispMode <> "1" Then
			'帳票出力時のみ、ﾀｲﾄﾙを印字
			apstrRPTHeader = apstrRPTHeader & "対象月： "
		End If
		apstrRPTHeader = apstrRPTHeader & _
						 xYearFrom & "年" & xMonthFrom & "月度"
						 
		If apstrDateT <> apstrDateF Then
			apstrRPTHeader = apstrRPTHeader & " ～ " & xYearTo & "年" & xMonthTo & "月度"
		End If				 
		
		apstrRPTHeader = apstrRPTHeader & _
						 "　" & _
						 left(xTempFromF,4) & "年" & _
				 		 mid(xTempFromF,6,2) & "月" & _
						 right(xTempFromF,2) & "日" & _
						 " ～ " & _
						 left(xTempToT,4) & "年" & _
						 mid(xTempToT,6,2) & "月" & _
						 right(xTempToT,2) & "日"
	'日指定
	Case "3"
		'対象日FROM
		apstrDateF = xYearFrom & "/" & xMonthFrom & "/" & xDayFrom
		
		If apintKikan = "2" Then '対象日TO(範囲指定時のみ設定)
			apstrDateT = xYearTo & "/" & xMonthTo & "/" & xDayTo
		Else
			apstrDateT = apstrDateF
		End If
		
		If apintDispMode <> "1" Then
			'帳票出力時のみ、ﾀｲﾄﾙを印字
			apstrRPTHeader = apstrRPTHeader & "対象日： "
		End If
		
		'ﾍｯﾀﾞ
		'期間が1日の場合はFrom,To表示しない
		'FROM～TOが同じ日は、曜日も表示する
		If apstrDateF = apstrDateT Then
			apstrRPTHeader = apstrRPTHeader & left(apstrDateF,4) & "年" & _
							 mid(apstrDateF,6,2) & "月" & _
							 right(apstrDateF,2) & "日" & _
						     " " & _
						     afGetWeekDay(apstrDateF)
		Else
			apstrRPTHeader = apstrRPTHeader & left(apstrDateF,4) & "年" & _
							 mid(apstrDateF,6,2) & "月" & _
							 right(apstrDateF,2) & "日" & _
							 " ～ " & _
							 left(apstrDateT,4) & "年" & _
							 mid(apstrDateT,6,2) & "月" & _
							 right(apstrDateT,2) & "日"
		End If
	End Select
	
	apstrDateF_F = xTempFromF
	apstrDateF_T = xTempToT
	
End Sub
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiData() 
'*  機能概要　: 明細ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:True / 失敗時:False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'*            : Rev 15.7.29 構成比が正しく出力されない不具合対応 by tamura
'*            : Rev 23.10.4 【保守対応】時間帯が10個指定されている場合に時間帯の並び順が不正になる不具合対応(help-10231) by 田坂
'************************************************************************
Dim xCnt
Dim xSql
Dim xField
	
	afGetMeisaiData = False
	
	
	xField = "店舗CD"
	'地区or業態 合計のみの場合は、地区or業態CDで絞る
	if CLng(apintPreKbn) = 1 or CLng(apintPreKbn) = 2 then
		if CLng(apintCyouHyo) = 2 then
			xField = "上位CD"
		end if
	end if

	'----------------------------------------------
	'  帳票データ抽出用SQL
	'----------------------------------------------
	strWkSql = ""
	strWkSql = strWkSql & " SELECT SVA_時間帯別ABC分析.* "
	strWkSql = strWkSql & "        , '" & apstrRPTHeader & "' AS 対象期間"
	strWkSql = strWkSql & "        , '" & apintsort & "'      AS 出力順"
	strWkSql = strWkSql & "        , '" & apintPreKbn & "'    AS 出力区分"
	strWkSql = strWkSql & "        , '" & apintPrevTani & "'  AS 出力ﾊﾟﾀｰﾝ"
	strWkSql = strWkSql & "        , '" & apintCyouHyo & "'   AS 帳票選択"
	'改ページキー
	If CLng(apintCyouHyo)=2 Then
		'If CLng(apintPreKbn)=4 And apstrSelKigyoCd ="0" Then
		If CLng(apintSyuturyoku)=1 And apstrSelKigyoCd ="0" Then
			'総合計時(企業未選択)
			strWkSql = strWkSql & "     , '99999999999999'"
			strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		Else
			'地区別(業態別)×合計のみ
			strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
			strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		End If
	Else
		Select Case apintPreKbn
			Case 3	'店舗別
				strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				strWkSql = strWkSql & "     + RIGHT('00000' + CONVERT(Varchar,店舗CD), 5)"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
			Case 4	'総合計
				strWkSql = strWkSql & "     , '99999999999999'"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
			Case Else	'地区別,業態別
				strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				strWkSql = strWkSql & "     + RIGHT('0000' + CONVERT(Varchar,上位CD), 4)"
				strWkSql = strWkSql & "     + RIGHT('00000' + CONVERT(Varchar,店舗CD), 5)"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		End Select
	End If
	strWkSql = strWkSql & "        , 売価合計 "
	strWkSql = strWkSql & "        , 数量合計 "
	strWkSql = strWkSql & "        , 粗利合計 "
	strWkSql = strWkSql & "   FROM SVA_時間帯別ABC分析 "
	
	'時間帯ごとの売価合計を抽出(PDF明細で構成比を出すため)
	strWkSql = strWkSql & " LEFT JOIN " 
	strWkSql = strWkSql & "(SELECT "
	strWkSql = strWkSql & " SESSIONID AS WK_SESSION, 作成日時 AS WK_作成日時, 時間帯CD AS WK_時間帯 "
	
	If CLng(apintCyouHyo)=2 Then
		strWkSql = strWkSql & "     , 企業CD AS WK_企業CD "
	Else
		Select Case apintPreKbn
			Case 3	'店舗別
				strWkSql = strWkSql & "     , 企業CD AS WK_企業CD "
				strWkSql = strWkSql & "     , 店舗CD AS WK_店舗CD "
			Case 4	'総合計
				strWkSql = strWkSql & "     , 企業CD AS WK_企業CD "
			Case Else	'地区別,業態別
				strWkSql = strWkSql & "     , 企業CD AS WK_企業CD "
				strWkSql = strWkSql & "     , 上位CD AS WK_上位CD "
				strWkSql = strWkSql & "     , 店舗CD AS WK_店舗CD "
		End Select
	End If	
	
	strWkSql = strWkSql & " ,SUM(売価金額) AS 売価合計, SUM(数量) AS 数量合計, SUM(粗利) AS 粗利合計 "
	strWkSql = strWkSql & " FROM SVA_時間帯別ABC分析 "
	strWkSql = strWkSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	
	'条件フラグON時、店舗コードを条件に含める(総合計時は除く)
	If CLng(apintAddJyoken) = 1 and CLng(apintPreKbn) <> 4 Then
		strWkSql = strWkSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR," & xField & "),5)) = " & apstrSelectTenpoCd & " "
	End If
	
	'Wk未作成時、抽出条件はWk作成日付
	If CLng(apintWkCreate) = 1 Then
		strWkSql = strWkSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	Else
		strWkSql = strWkSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If
	
	strWkSql = strWkSql & " GROUP BY SESSIONID, 作成日時, 時間帯CD "
	
	If CLng(apintCyouHyo)=2 Then
		strWkSql = strWkSql & "     , 企業CD "
	Else
		Select Case apintPreKbn
			Case 3	'店舗別
				strWkSql = strWkSql & "     , 企業CD "
				strWkSql = strWkSql & "     , 店舗CD "
			Case 4	'総合計
				strWkSql = strWkSql & "     , 企業CD "
			Case Else	'地区別,業態別
				strWkSql = strWkSql & "     , 企業CD "
				strWkSql = strWkSql & "     , 上位CD "
				strWkSql = strWkSql & "     , 店舗CD "
		End Select
	End If
	strWkSql = strWkSql & " ) WK_合計 "
	
	strWkSql = strWkSql & " ON WK_合計.WK_SESSION = SVA_時間帯別ABC分析.SESSIONID AND "
    strWkSql = strWkSql & " WK_合計.WK_作成日時 = SVA_時間帯別ABC分析.作成日時 AND "
    strWkSql = strWkSql & " WK_合計.WK_時間帯 = SVA_時間帯別ABC分析.時間帯CD "
	If CLng(apintCyouHyo)=2 Then
    	strWkSql = strWkSql & " AND WK_合計.WK_企業CD = SVA_時間帯別ABC分析.企業CD "
	Else
		Select Case apintPreKbn
			Case 3	'店舗別
		    	strWkSql = strWkSql & " AND WK_合計.WK_企業CD = SVA_時間帯別ABC分析.企業CD "
		    	strWkSql = strWkSql & " AND WK_合計.WK_店舗CD = SVA_時間帯別ABC分析.店舗CD "
			Case 4	'総合計
    	strWkSql = strWkSql & " AND WK_合計.WK_企業CD = SVA_時間帯別ABC分析.企業CD "
			Case Else	'地区別,業態別
		    	strWkSql = strWkSql & " AND WK_合計.WK_企業CD = SVA_時間帯別ABC分析.企業CD "
		    	strWkSql = strWkSql & " AND WK_合計.WK_上位CD = SVA_時間帯別ABC分析.上位CD "
		    	strWkSql = strWkSql & " AND WK_合計.WK_店舗CD = SVA_時間帯別ABC分析.店舗CD "
		End Select
	End If
    
    
    
    

	strWkSql = strWkSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	
	'条件フラグON時、店舗コードを条件に含める
	If CLng(apintAddJyoken) = 1 Then
		strWkSql = strWkSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR," & xField & "),5)) = " & apstrSelectTenpoCd & " "
	End If
	
	'Wk未作成時、抽出条件はWk作成日付
	If CLng(apintWkCreate) = 1 Then
		strWkSql = strWkSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	Else
		strWkSql = strWkSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
	End If
	
	'ランクが選択されている場合は絞り込み
	If apstrRankValue <> "NOSELECT" Then			
		strWkSql = strWkSql & "AND ランク = '" & apstrRankValue & "' "		
	End If			
	strWkSql = strWkSql & " ORDER BY "

	Select Case CLng(apintFcKbn)
		Case "2", "3"
			strWkSql = strWkSql & " CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
		Case Else
			strWkSql = strWkSql & " 企業CD"
	End Select
	
	strWkSql = strWkSql & ",上位CD"
	
	'総合計・合計のみの場合、店舗CDをORDER条件に含めない
	If CLng(apintCyouHyo)<>2 Then
		strWkSql = strWkSql & ",店舗CD"
	End If
	
	strWkSql = strWkSql & ",時間帯CD"
	If apintPrevTani = "2" Then
		strWkSql = strWkSql & ",ﾒﾆｭｰ部門CD,ｸﾞﾙｰﾌﾟKey"
	End If
	Select Case apintsort 
	Case 2		'数量順
		strWkSql = strWkSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD ASC" 
	Case 3		'粗利順
		strWkSql = strWkSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD ASC" 
	Case Else	'金額順
		strWkSql = strWkSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD ASC" 
	End Select	
	
	If CStr(apintDispMode) = P_CON_MEISAI Then
		'明細表示用データ取得	
		Select Case cfMkArraySearchData(strWkSql,xCnt,apstrMeisaiData,False)	
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			If apstrSelectTenpoCd = P_CON_TOTALSUM_CD and apintErrorCd <> 0 Then
				'総合計選択時、かつ対象期間/ﾗﾝｸﾁｪｯｸｴﾗｰで総合計が出力されていない場合
				'検索情報の赤枠は表示
				apHeaderDisp = True
				Call asErrorHTML(apintErrorCd)
			Else
				'総合計以外の場合
				Call asErrorHTML(SQL_DATA_NONE)
			End If
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & strWkSql, "Error",apstrPGID)
			Exit Function
		Case SQL_SUCCESS
			
			'時間帯合計用のデータを取得する
			xSql = "SELECT SUM(数量) , SUM(粗利), SUM(原価金額), SUM(売価金額), 時間帯名称, "
			xSql = xSql & " CONVERT(VARCHAR,企業CD) + CONVERT(VARCHAR,店舗CD) + CONVERT(VARCHAR,FORMAT(時間帯CD,'000')) AS 時間帯CD "
			xSql = xSql & "FROM SVA_時間帯別ABC分析 " 
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
			
			'条件フラグON時、店舗コードを条件に含める
			If CLng(apintAddJyoken) = 1 Then
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('00000' + CONVERT(VARCHAR," & xField & "),5)) = " & apstrSelectTenpoCd & " "
			End If
			
			'Wk未作成時、抽出条件はWk作成日付
			If CLng(apintWkCreate) = 1 Then
				xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
			Else
				xSql = xSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
			End If
			
			'ランクが選択されている場合は絞り込み
			If apstrRankValue <> "NOSELECT" Then			
				xSql = xSql & "AND ランク = '" & apstrRankValue & "' "		
			End If	
	
			xSql = xSql & " GROUP BY 企業CD,店舗CD,時間帯CD, 時間帯名称 " 
			'xSql = xSql & " ORDER BY 企業CD,店舗CD,時間帯CD " 
			
			xSql = xSql & " ORDER BY "
			Select Case CLng(apintFcKbn)
				Case "2", "3"
					xSql = xSql & " CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
				Case Else
					xSql = xSql & " 企業CD"
			End Select
						
			xSql = xSql & " ,店舗CD,時間帯CD "
			
			Select Case cfMkArraySearchData(xSql,xCnt,apstrTotalData,False)	
			Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
				Call asErrorHTML(SQL_DATA_NONE)
				Exit Function
			Case SQL_NG
			'Dbエラー時処理
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
				Exit Function
			End Select
			
			'明細のヘッダ部分を作成(天候)
			Call asGetTankoName(apstrMeisaiData(P_CON_COL_TENKO_CD,0))
			
		End Select
	Else
		'帳票データの存在チェック
		Select Case csIsReportDataExist(strWkSql, False)
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(99)
				Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & strWkSql, "Error",apstrPGID)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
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
'*  機能概要　: 帳票表示(PDF)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xobjSvf		'帳票エンジン
Dim fName
Dim bRunSuccess
Dim iWhichRpt
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	'----------------------------------------------
	'画面出力準備(ｴﾗｰ表示用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'----------------------------------------------
	'  帳票出力処理
	'----------------------------------------------
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintPrevTani
		Case 1		'メニュー別
			xobjSvf.pLayoutFileName = "tar380_1.xml"
		Case Else	'部門別, グループ別
			xobjSvf.pLayoutFileName = "tar380_2.xml"
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = strWkSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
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
			SubPdfWin = window.open('../tar380/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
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
	
	Call CloseAndCleanup()
	
	afOpenReportHTML = True
End Function
%>

<%
function afCreateWKTbl() 
'************************************************************************
'*  関数名　　: afCreateWKTbl()
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4   新規作成 by 池松
'*            : Rev 13.5.7   時間帯が24H設定の場合のバグ修正 by 土井
'*            : Rev 15.12.10 出力パターン２ 時間別の場合、Toの時間まで含まれてしまうバグ修正 by tamura
'************************************************************************
Dim xTblNm		'検索対象テーブル
Dim xUriTblNm	'日別売上F or 月別売上F
Dim xFldNm		'検索対象テーブル検索Key
Dim xSql		'SQL
Dim xField      'SQL(FIELD)
Dim xFieldRate  'SQL(構成比計算項目)
Dim xJoin       'SQL(JOIN句)
Dim xWhere		'SQL(WHERE句)
Dim xGroup      'SQL(GROUP BY句)
Dim xRecCnt		'実行件数
Dim xPrvKbn		'出力時間区分 O:ｵｰﾀﾞｰ,S:精算
Dim xBumonJoin  'ﾒﾆｭｰ部門(JOIN句)
Dim xBumonField 'ﾒﾆｭｰ部門CD
Dim xBumonGroup 'ﾒﾆｭｰ部門(GROUP BY句)
Dim xFTime      'FROMTIME
Dim xTTime      'TOTIME
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R '企業名称R
Dim xstrJoinSql			'帳票表示設定情報取得用の結合SQL
Dim xstrItemTenpoNM		'表示項目名_店舗名称
Dim xSqlJikantai		'時間帯設定取得SQL
Dim xSqlTenpoSelect     '店舗絞込用SQL

On Error Resume Next

	afCreateWKTbl = False	'戻値初期化
	If apstrPrevTime ="0" Then
		'出力時間区分 S:精算
		xPrvKbn = "S"
	Else
		'出力時間区分 O:ｵｰﾀﾞｰ
		xPrvKbn = "O"
	End If
	'検索条件によって使用ﾌｧｲﾙを変更する
	If apintJyoken = "3" Then
		xTblNm = "A_日別時間別ﾒﾆｭｰF"
		xUriTblNm = "A_日別売上F"
		xFldNm = "売上日"
	Else
		xTblNm = "A_月別時間別ﾒﾆｭｰF"
		xUriTblNm = "A_月別売上F"
		xFldNm = "売上年月"
	End If
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, xTblNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPGID)
		Exit Function
	End If
	
	select case apintSort
	case 1
		xFieldRate = xPrvKbn & "売価金額"
	case 2
		xFieldRate = xPrvKbn & "数量"
	case else
		xFieldRate = xPrvKbn & "売価金額 - " & xPrvKbn & "原価金額"
	end select 
	
	if apintPrevTani = "2" then
	'ﾒﾆｭｰ部門別
		xBumonField = "," & xTblNm & ".ﾒﾆｭｰ部門CD," & xTblNm & ".ﾒﾆｭｰ部門名称"
		xBumonField = xBumonField & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xBumonJoin = " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰ部門CD = WK_合計.ﾒﾆｭｰ部門CD "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰ部門名称 = WK_合計.ﾒﾆｭｰ部門名称 "
	end if
	
	
	'時間帯設定値取得用SQL句作成
	'M_時間帯業態にﾃﾞｰﾀがある場合、そちらの設定値を優先する
	xSqlJikantai = xSqlJikantai & " INNER JOIN ( "
	xSqlJikantai = xSqlJikantai & "	 SELECT 企業CD,出力順,時間帯名称,開始時間,開始分,終了時間,終了分"
	xSqlJikantai = xSqlJikantai & "	   FROM M_時間帯 "
	'M_時間帯業態にあるものを除く
	xSqlJikantai = xSqlJikantai & "    WHERE 出力順 NOT IN "
	xSqlJikantai = xSqlJikantai & "    (SELECT 出力順 FROM M_時間帯業態 WHERE "

	If CLng(apintSyuturyoku)=1 or CLng(apintCyouHyo) = 2 Then
		If Request("selKigyoList")<>"0" Then	'企業選択あり
			xSqlJikantai = xSqlJikantai & " 企業CD = " & Request("selKigyoList")
		Else
			xSqlJikantai = xSqlJikantai & " 企業CD = " & apstrSelKigyoCd
		End If
		xSqlJikantai = xSqlJikantai & "	 AND 業態CD IN (" & apGyotaiTotal & ")) "
	Else
		xSqlJikantai = xSqlJikantai & " 企業CD = " & apstrSelKigyoCd
		
		'地区別・店舗明細の場合、apGyotaiには地区CDが入っているため、apDmyGyotaiを設定する
		If CStr(apintPreKbn) = "1" and CLng(apintCyouHyo)=1 Then
			xSqlJikantai = xSqlJikantai & "	 AND 業態CD = " & apDmyGyotai & ") "
		Else
			xSqlJikantai = xSqlJikantai & "	 AND 業態CD = " & apGyotai & ") "
		End If
		xSqlJikantai = xSqlJikantai & "	 AND 企業CD = " & apstrSelKigyoCd & " "
	End If
	
	xSqlJikantai = xSqlJikantai & "	 UNION ( "
	xSqlJikantai = xSqlJikantai & "	 SELECT 企業CD,出力順,時間帯名称,開始時間,開始分,終了時間,終了分"
	xSqlJikantai = xSqlJikantai & "	   FROM M_時間帯業態 "
	
	'合計出力時、業態CDは出力対象の全業態CDが対象
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		xSqlJikantai = xSqlJikantai & "	 WHERE 業態CD IN (" & apGyotaiTotal & "))) M_時間帯 "
	Else
		'地区別・店舗明細の場合、apGyotaiには地区CDが入っているため、apDmyGyotaiを設定する
		If CStr(apintPreKbn) = "1" and CLng(apintCyouHyo)=1 Then
			xSqlJikantai = xSqlJikantai & "	 WHERE 業態CD = " & apDmyGyotai & " "
		Else
			xSqlJikantai = xSqlJikantai & "	 WHERE 業態CD = " & apGyotai & " "
		End If
		xSqlJikantai = xSqlJikantai & "	 AND 企業CD = " & apstrSelKigyoCd & ")) M_時間帯 "
	End If
	
	'過去実績取得のサブクエリに渡すWHERE句
	Dim xSqlWhereUriTbl  '●別売上F用WHERE句
	Dim xSqlWhereTbl	 '●別時間別ﾒﾆｭｰF用WHERE句
	
	xSqlWhereUriTbl = ""
	xSqlWhereTbl = ""
	
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		'総合計時、企業未選択の場合は企業で絞らない
		If Request("selKigyoList")<>"0" Then
			xSqlWhereUriTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xSqlWhereUriTbl = xSqlWhereUriTbl & " AND 企業CD = " & apstrSelKigyoCd & " "
			
			xSqlWhereTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xSqlWhereTbl = xSqlWhereTbl & " AND 企業CD = " & apstrSelKigyoCd & " "
		Else
			xSqlWhereUriTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "' "
			xSqlWhereTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "' "
		End If
	Else
		xSqlWhereUriTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
		xSqlWhereUriTbl = xSqlWhereUriTbl & " AND 企業CD = " & apstrSelKigyoCd & " "

		xSqlWhereTbl = " WHERE " & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
		xSqlWhereTbl = xSqlWhereTbl & " AND 企業CD = " & apstrSelKigyoCd & " "
	End If
	
	'店舗絞り込み用SQL
	xSqlTenpoSelect = ""
	xSqlTenpoSelect = xSqlTenpoSelect & " INNER JOIN (SELECT M_店舗.企業CD,M_店舗.店舗CD "
	If CStr(apintPreKbn) = "1" Then
		'地区別
		xSqlTenpoSelect = xSqlTenpoSelect & ",M_店舗.地区CD"
	ElseIf CStr(apintPreKbn) = "2" Then
		'業態別
		xSqlTenpoSelect = xSqlTenpoSelect & ",M_店舗.業態CD"
	End If
	xSqlTenpoSelect = xSqlTenpoSelect & " FROM M_店舗 "
	xSqlTenpoSelect = xSqlTenpoSelect & "   INNER JOIN( "
	
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		'総合計時、企業未選択の場合は企業で絞らない
		If Request("selKigyoList")<>"0" Then
			xSqlTenpoSelect = xSqlTenpoSelect & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		Else
			xSqlTenpoSelect = xSqlTenpoSelect & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, 0, apstrSelTenpo)
		End If
	Else
		xSqlTenpoSelect = xSqlTenpoSelect & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
	End If
	
	xSqlTenpoSelect = xSqlTenpoSelect & "  ) WK_選択店舗 "
	xSqlTenpoSelect = xSqlTenpoSelect & "  ON "
	xSqlTenpoSelect = xSqlTenpoSelect & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
	xSqlTenpoSelect = xSqlTenpoSelect & "  M_店舗.店舗CD = WK_選択店舗.店舗CD ) M_店舗 "
	xSqlTenpoSelect = xSqlTenpoSelect & " ON "
	xSqlTenpoSelect = xSqlTenpoSelect & "  M_店舗.企業CD = " & xTblNm & ".企業CD AND M_店舗.店舗CD = " & xTblNm & ".店舗CD "
	If apstrSelMeisai <> "0" Then
		If CStr(apintPreKbn) = "1" Then
			'地区別
			xSqlTenpoSelect = xSqlTenpoSelect & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + "
			xSqlTenpoSelect = xSqlTenpoSelect & " RIGHT('0000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ") "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態別
			xSqlTenpoSelect = xSqlTenpoSelect & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + "
			xSqlTenpoSelect = xSqlTenpoSelect & " RIGHT('0000' + CONVERT(VARCHAR,M_店舗.業態CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	End If

	'INSERT文開始
	xSql = "INSERT INTO SVA_時間帯別ABC分析 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",曜日区分"
	xSql = xSql & ",天候"
	xSql = xSql & ",時間帯CD"
	xSql = xSql & ",時間帯名称"
	xSql = xSql & ",上位CD"
	xSql = xSql & ",上位名称"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",ｸﾞﾙｰﾌﾟKey"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & ",ﾒﾆｭｰ部門CD"
	xSql = xSql & ",ﾒﾆｭｰ部門名称"
	xSql = xSql & ",ﾒﾆｭｰCD"
	xSql = xSql & ",ﾒﾆｭｰ名称"
	xSql = xSql & ",原価率"
	xSql = xSql & ",数量"
	xSql = xSql & ",売価"
	xSql = xSql & ",売価金額"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価金額"
	xSql = xSql & ",粗利"
	xSql = xSql & ",対比項目"
	xSql = xSql & ",合計"
	xSql = xSql & ",RANKA"
	xSql = xSql & ",RANKB"
	xSql = xSql & ",構成比"
	xSql = xSql & ",累計比"
	xSql = xSql & ",ランク"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",順位"
	xSql = xSql & ")"

	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSystemDate & "'"
	
	'総合計時のみ、企業CDはALL9の13桁で作成する
	If CLng(apintSyuturyoku) = 1 Then
		xSql = xSql & ",99999999"
	Else
		xSql = xSql & ", " & xTblNm & ".企業CD "
	End If
	
	xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"	'企業CDL
	xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"	'企業名称L

	'曜日区分,天候(日指定で1日のときは天候と曜日区分を取得・総合計時除く)
	If CLng(apintSyuturyoku) <> 1 and apintCyouHyo="1" and apintJyoken = "3" and apstrDateF = apstrDateT Then
		xField = ",A_日別売上F.曜日区分"
		xField = xField & ",A_日別売上F.天候"
		xSql = xSql & xField
		xGroup = xGroup & xField
	Else
		xSql = xSql & ",0"
		xSql = xSql & ",0"
	End If
	If apintTimeKbn = "1" Then
		xSql = xSql & ",M_時間帯.出力順"
		xSql = xSql & ",M_時間帯.時間帯名称 + '(' + RIGHT('00' + CONVERT(varchar,M_時間帯.開始時間),2) + ':' + RIGHT('00' + CONVERT(varchar,M_時間帯.開始分),2) + ' ～ ' + RIGHT('00' + CONVERT(varchar,M_時間帯.終了時間),2) + ':' + RIGHT('00' + CONVERT(varchar,M_時間帯.終了分),2) + ')'"
		xGroup = xGroup & ",M_時間帯.出力順,M_時間帯.時間帯名称,M_時間帯.開始時間,M_時間帯.開始分,M_時間帯.終了時間,M_時間帯.終了分"
	Else
		If CLng(Request("selFHour"))>=24 Then
			xFTime = right("00" & CLng(Request("selFHour"))-24,2) & ":" & Request("selFMin")
		Else
			xFTime = Request("selFHour") & ":" & Request("selFMin")
		End If
		If CLng(Request("selTHour"))>=24 Then
			xTTime = right("00" & CLng(Request("selTHour"))-24,2) & ":" & Request("selTMin")
		Else
			xTTime = Request("selTHour") & ":" & Request("selTMin")
		End If
		xSql = xSql & ",0"
		xSql = xSql & ",'(" & xFTime & " ～ " & xTTime & ")'"
	End If
	
	'地区別
	If CStr(apintPreKbn) = "1" and CLng(apintCyouHyo) <> 2 Then
		'地区別×店舗明細
		xField = ",M_店舗.地区CD"
		xField = xField & ",M_地区.地区名称"
		xField = xField & "," & xTblNm & ".店舗CD"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		If CLng(apGyotai)<>0 Then
			If CLng(apintPreKbn)=1 Then '地区・店舗明細のとき(同地区別業態を考慮し、業態CDでも絞る)
				If CLng(apintCyouHyo)=1 Then 
					xJoin = xJoin & " AND M_店舗.地区CD =" & apGyotai
					xJoin = xJoin & " AND M_店舗.業態CD =" & apDmyGyotai
					xWhere = " AND M_店舗.地区CD =" & apGyotai
				Else
					xJoin = xJoin & " AND M_店舗.地区CD =" & apGyotai
					xWhere = " AND M_店舗.地区CD =" & apGyotai
				End If
			Else
				xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
				xWhere = " AND M_店舗.業態CD =" & apGyotai
			End If
			
			'地区が選択されている場合、地区ｺｰﾄﾞでの絞り込み
			If CStr(apstrSelMeisai) <> "0" Then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ")"
				xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
				xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ")"
			End If
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			'地区が選択されている場合、地区ｺｰﾄﾞでの絞り込み
			If CStr(apstrSelMeisai) <> "0" Then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ")"
				xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
				xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ")"
			End If
		End If

		'店舗の絞込み
		xJoin = xJoin & "  INNER JOIN ( "
		xJoin = xJoin &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		xJoin = xJoin & "  ) WK_選択店舗 "
		xJoin = xJoin & "  ON "
		xJoin = xJoin & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xJoin = xJoin & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		xJoin = xJoin & " LEFT JOIN M_地区 "
		xJoin = xJoin & "  ON M_店舗.企業CD = M_地区.企業CD"
		xJoin = xJoin & " AND M_店舗.地区CD = M_地区.地区CD"
		'xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目, " & xTblNm & ".企業CD,店舗CD "
		xJoin = xJoin & " INNER JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目, " & xTblNm & ".企業CD,店舗CD "
		
		'時間帯での絞り込み
		If apintTimeKbn = "1" Then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			'xJoin = xJoin & " FROM " & xTblNm
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xjoin & xSqlJikantai
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END"
			xJoin = xJoin & "  >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END "   
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			'Rev 13.5.7 edit
			'xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			If apstrselTimeTbl <> "0" Then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
			End If  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		Else  
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			'xJoin = xJoin & " FROM " & xTblNm
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     >= " & apstrFromTime & " "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     < " & apstrToTime & " "
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		End If
		xGroup = xGroup & xField
	End If
	
	'Case "2"	'業態	
	If CStr(apintPreKbn) = "2" and CLng(apintCyouHyo) <> 2 Then
		'業態別×店舗明細
		xField = ",M_店舗.業態CD"
		xField = xField & ",M_業態.業態名称"
		xField = xField & "," & xTblNm & ".店舗CD"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		'業態CDでの絞り込み
		If CLng(apGyotai)<>0 Then
			xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
			xWhere = " AND M_店舗.業態CD =" & apGyotai
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
		End If
		
		'店舗の絞込み
		xJoin = xJoin & "  INNER JOIN ( "
		xJoin = xJoin &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		xJoin = xJoin & "  ) WK_選択店舗 "
		xJoin = xJoin & "  ON "
		xJoin = xJoin & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xJoin = xJoin & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		xJoin = xJoin & " LEFT JOIN M_業態 "
		xJoin = xJoin & "  ON M_店舗.企業CD = M_業態.企業CD"
		xJoin = xJoin & " AND M_店舗.業態CD = M_業態.業態CD"
		'xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		xJoin = xJoin & " INNER JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		
		if apintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xjoin & xSqlJikantai
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "  
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END"
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			'Rev 13.5.7 edit
			'xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if apstrselTimeTbl <> "0" then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			'xJoin = xJoin & " FROM " & xTblNm
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     >= " & apstrFromTime & " "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     < " & apstrToTime & " "
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		end if
		xGroup = xGroup & xField
	End If
	
	'店舗
	If CStr(apintPreKbn) = "3" and CLng(apintSyuturyoku)<>1 Then
		'店舗明細の場合
		xField = ",0"
		xField = xField & ",''"
		xField = xField & "," & xTblNm & ".店舗CD"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		If CLng(apGyotai)<>0 Then
			xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
			xWhere = " AND M_店舗.業態CD =" & apGyotai
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
		End If
		
		'店舗の絞込み
		xJoin = xJoin & "  INNER JOIN ( "
		xJoin = xJoin &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		xJoin = xJoin & "  ) WK_選択店舗 "
		xJoin = xJoin & "  ON "
		xJoin = xJoin & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xJoin = xJoin & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		'xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		xJoin = xJoin & " INNER JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		
		if apintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			'xJoin = xJoin & " FROM " & xTblNm
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xjoin & xSqlJikantai
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END"
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			'Rev 13.5.7
			'xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if apstrselTimeTbl <> "0" then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			xJoin = xJoin & " FROM "
			xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     >= " & apstrFromTime & " "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     < " & apstrToTime & " "
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		end if
		xGroup = xGroup & "," & xTblNm & ".店舗CD"
		xGroup = xGroup & ",M_店舗.店舗名称"
	End If
		
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		'総合計・合計の場合
		If CLng(apintSyuturyoku) = 1 Then
			'総合計時、店舗CDは9の5桁
			xSql = xSql & ",0"
			xSql = xSql & ",''"
			xSql = xSql & ",99999"
			xSql = xSql & ",''"
		Else
			If CStr(apintPreKbn) = "1" Then
				xSql = xSql & ",M_店舗.地区CD"
				xSql = xSql & ",M_地区.地区名称"
			Else
				xSql = xSql & ",M_店舗.業態CD"
				xSql = xSql & ",M_業態.業態名称"
			End If
			xSql = xSql & ",0"
			xSql = xSql & ",''"
		End If
		
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		
		'店舗の絞込み
		xJoin = xJoin & "  INNER JOIN ( "
		If Request("selKigyoList") <> "0" Then
			xJoin = xJoin &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		Else
			xJoin = xJoin &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, 0, apstrSelTenpo)
		End If
		xJoin = xJoin & "  ) WK_選択店舗 "
		xJoin = xJoin & "  ON "
		xJoin = xJoin & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xJoin = xJoin & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		'地区・または業態を条件に追加
		If CStr(apintPreKbn) = "1" Then
			'地区ﾏｽﾀ
			xJoin = xJoin & " LEFT JOIN M_地区 ON "
			xJoin = xJoin & " M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態ﾏｽﾀ
			xJoin = xJoin & " LEFT JOIN M_業態 ON "
			xJoin = xJoin & " M_店舗.企業CD = M_業態.企業CD AND M_店舗.業態CD = M_業態.業態CD "
		End If
		
		If CLng(apintSyuturyoku) = 1 and Request("selKigyoList")="0" Then
			'総合計時、企業未選択の場合は企業CDをGROUP条件に含めない
			'xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目, 99999999 AS 企業CD"
			xJoin = xJoin & " INNER JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目, 99999999 AS 企業CD"
		Else
			'xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD "
			xJoin = xJoin & " INNER JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD "
		End If
		
		If CStr(apintPreKbn) = "1" Then
			'地区ごとにGROUP化
			xJoin = xJoin & " ,M_店舗.地区CD "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態ごとにGROUP化
			xJoin = xJoin & " ,M_店舗.業態CD "
		End If
		
		If apintTimeKbn = "1" Then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			xJoin = xJoin & " FROM "
			If Request("selKigyoList")="0" Then
				'企業未選択の場合は企業CDを含めない
				xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereTbl,False) 
			Else
				xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			End If
			xJoin = xjoin & xSqlJikantai
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END"
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			'Reb 13.5.7 edit
			'xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			If apstrselTimeTbl <> "0" Then
				xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
				xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
			End If
			
			'店舗絞り込み
			xJoin = xJoin & xSqlTenpoSelect
			
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			
			If Request("selKigyoList")<>"0" Then
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			End If
			
			If CLng(apintSyuturyoku) = 1 and Request("selKigyoList")="0" Then
				'総合計時、企業未選択の場合は企業CDをGROUP条件に含めない
				xJoin = xJoin & " GROUP BY M_時間帯.出力順"
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.業態CD "
				End If
				
				xJoin = xJoin & xBumonField & ") WK_合計"
				xJoin = xJoin & " ON M_時間帯.出力順 = WK_合計.出力順 " 
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.地区CD = WK_合計.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.業態CD = WK_合計.業態CD "
				End If
				
			Else
				xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,M_時間帯.出力順"
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.業態CD "
				End If
				
				xJoin = xJoin & xBumonField & ") WK_合計"
				xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
				xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.地区CD = WK_合計.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.業態CD = WK_合計.業態CD "
				End If
				
			End If

			xJoin = xJoin & xBumonJoin
		Else  
			xJoin = xJoin & xBumonField
			'過去実績の参照に対応
			xJoin = xJoin & " FROM "
			If Request("selKigyoList")="0" Then
				'企業未選択の場合は企業CDを含めない
				xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereTbl,False) 
			Else
				xJoin = xJoin & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			End If
			
			'店舗絞り込み
			xJoin = xJoin & xSqlTenpoSelect
			
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
			If Request("selKigyoList")<>"0" Then
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			End If
			
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     >= " & apstrFromTime & " "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & "     < " & apstrToTime & " "
			
			If CLng(apintSyuturyoku) = 1 and Request("selKigyoList")="0" Then
				If apintPrevTani = "2" Then
				'ﾒﾆｭｰ部門別
					xJoin = xJoin & " GROUP BY "
					xJoin = xJoin & xTblNm & ".ﾒﾆｭｰ部門CD," & xTblNm & ".ﾒﾆｭｰ部門名称"
					xJoin = xJoin & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
				End If
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.業態CD "
				End If
				
				xJoin = xJoin & ") WK_合計"
				xJoin = xJoin & " ON 99999999 = WK_合計.企業CD "
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.地区CD = WK_合計.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.業態CD = WK_合計.業態CD "
				End If
				
			Else
				xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD"
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " ,M_店舗.業態CD "
				End If
				
				xJoin = xJoin & xBumonField & ") WK_合計"
				xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
				
				If CStr(apintPreKbn) = "1" Then
					'地区ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.地区CD = WK_合計.地区CD "
				ElseIf CStr(apintPreKbn) = "2" Then
					'業態ごとにGROUP化
					xJoin = xJoin & " AND M_店舗.業態CD = WK_合計.業態CD "
				End If
				
			End If

			xJoin = xJoin & xBumonJoin
		End If
	End If
	'出力区分ごとの処理ここまで
	
	If apintPrevTani = "2" Then
		xSql = xSql & ",CONVERT(varchar," & xTblNm & ".ﾒﾆｭｰ部門CD)+" & xTblNm & ".ﾒﾆｭｰ部門名称+CONVERT(varchar," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)+" & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	Else
		xSql = xSql & ",''"
	End If
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ部門CD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ部門名称"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰCD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ名称"
 	xSql = xSql & ",WK_数量.原価率"
 	xSql = xSql & ",WK_数量.数量"
 	xSql = xSql & ",WK_数量.売価"
 	xSql = xSql & ",WK_数量.売価金額"
 	xSql = xSql & ",WK_数量.原価"
 	xSql = xSql & ",WK_数量.原価金額"
 	xSql = xSql & ",WK_数量.粗利"
 	xSql = xSql & ",WK_数量.対比項目"
	xSql = xSql & ",WK_合計.構成比項目"
	xSql = xSql & "," & apRankA
	xSql = xSql & "," & apRankB
	xSql = xSql & ",0,0,''"
	xSql = xSql & "," & xstrItemKigyoDisp_R & " AS 企業名称R"	'企業名称R
	xSql = xSql & ",0 AS 順位"			'順位
	
	'過去実績に対応
	xSql = xSql & " FROM "
	'企業選択時のみ、企業を絞る
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		'総合計時、企業未選択の場合は企業で絞らない
		If Request("selKigyoList")<>"0" Then
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False)
		Else
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereTbl,False)
		End If 
	Else
		'総合計・合計時以外は企業CDを条件に含む
		xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False)
	End If
	
	'日別売上Fは、天候取得の場合のみJOINする
	If CLng(apintSyuturyoku) <> 1 and apintCyouHyo="1" and apintJyoken = "3" and apstrDateF = apstrDateT Then
		'過去実績に対応
		xSql = xSql & " LEFT JOIN "
		If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
			'総合計時、企業未選択の場合は企業で絞らない
			If Request("selKigyoList")<>"0" Then
				xSql = xSql & cfGetJissekiDataSubQuery(xUriTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereUriTbl,False)
			Else
				xSql = xSql & cfGetJissekiDataSubQuery(xUriTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereUriTbl,False)
			End If 
		Else
			'総合計・合計時以外は企業CDを条件に含む
			xSql = xSql & cfGetJissekiDataSubQuery(xUriTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereUriTbl,False)
		End If
	
		xSql = xSql & " ON " & xTblNm & ".企業CD = " & xUriTblNm & ".企業CD " 
		xSql = xSql & " AND " & xTblNm & ".店舗CD = " & xUriTblNm & ".店舗CD " 
		xSql = xSql & " AND " & xTblNm & "." & xFldNm & " = " & xUriTblNm & "." & xFldNm
	End If
	
	If apintTimeKbn = "1" Then
		xSql = xSql & xSqlJikantai
		xSql = xSql & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END"
		xSql = xSql & " >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END"
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		'Rev 13.5.7 edit
		'xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		If apstrselTimeTbl <> "0" Then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
		End If   
	End If
	'JOIN句
	xSql = xSql & xJoin
	'WK_数量のJOIN句
	'xSql = xSql & "LEFT JOIN (SELECT CASE WHEN SUM(" & xTblNm & "." & xPrvKbn & "売価金額) = 0 THEN 0 ELSE SUM(" & xTblNm & "." & xPrvKbn & "原価金額) / SUM(" & xTblNm & "." & xPrvKbn & "売価金額) * 100 END AS 原価率"
	xSql = xSql & "INNER JOIN (SELECT CASE WHEN SUM(" & xTblNm & "." & xPrvKbn & "売価金額) = 0 THEN 0 ELSE SUM(" & xTblNm & "." & xPrvKbn & "原価金額) / SUM(" & xTblNm & "." & xPrvKbn & "売価金額) * 100 END AS 原価率"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "数量) AS 数量"
	xSql = xSql & ",SUM(" & xTblNm & ".売価) AS 売価"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額) AS 売価金額"
	xSql = xSql & ",SUM(" & xTblNm & ".原価) AS 原価"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "原価金額) AS 原価金額"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額 - " & xTblNm & "." & xPrvKbn & "原価金額) AS 粗利"
	xSql = xSql & ",SUM(" & xTblNm & "." & xFieldRate & ") AS 対比項目"
	If CLng(apintSyuturyoku)=1 or CLng(apintCyouHyo) = 2 Then '総合計・合計
		xSql = xSql & "," & xTblNm & ".企業CD"
	Else
		xSql = xSql & "," & xTblNm & ".企業CD,店舗CD"
	End If
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		If CStr(apintPreKbn) = "1" Then
			'地区ごとにGROUP化
			xSql = xSql & " ,M_店舗.地区CD "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態ごとにGROUP化
			xSql = xSql & " ,M_店舗.業態CD "
		End If
	End If
	
	If apintTimeKbn = "1" Then
		xSql = xSql & " ,M_時間帯.出力順"
		
		'過去実績に対応
		xSql = xSql & " FROM "
		If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
			'総合計時、企業未選択の場合は企業で絞らない
			If Request("selKigyoList")<>"0" Then
				xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			Else
				xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereTbl,False)
			End If 
		Else
			'総合計・合計時以外は企業CDを条件に含む
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
		End If

		xSql = xSql & xSqlJikantai
		xSql = xSql & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END"
		xSql = xSql & " >= CASE WHEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 < " & apstrStartTime & " THEN M_時間帯.開始時間 + M_時間帯.開始分 / 60 + 24 ELSE M_時間帯.開始時間 + M_時間帯.開始分 / 60 END"
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		'Rev 13.5.7 edit
		'xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 < " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & apstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		If apstrselTimeTbl <> "0" Then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_時間帯.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_時間帯.出力順),4)) IN (" & apstrselTimeTbl & ")"
		End If  
		
		If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
			'合計・総合計時、店舗絞込
			xSql = xSql & xSqlTenpoSelect
		End If

		xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
		If CLng(apintSyuturyoku)=1 or CLng(apintCyouHyo) = 2 Then
			If Request("selKigyoList")<>"0" Then	'企業選択あり
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			End If
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,M_時間帯.出力順"
		Else
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
		End If
	Else  
		'過去実績に対応
		xSql = xSql & " FROM "
		If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
			'総合計時、企業未選択の場合は企業で絞らない
			If Request("selKigyoList")<>"0" Then
				xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
			Else
				xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,0,apstrSelTenpo,xSqlWhereTbl,False) 
			End If 
		Else
			'総合計・合計時以外は企業CDを条件に含む
			xSql = xSql & cfGetJissekiDataSubQuery(xTblNm,apstrDateF,apstrDateT,apintFcKbn,aplngKigyoCd,apstrSvrUserId,9,apstrSelKigyoCd,apstrSelTenpo,xSqlWhereTbl,False) 
		End If
		
		If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
			'合計・総合計時、店舗絞込
			xSql = xSql & xSqlTenpoSelect
		End If
		
		
		xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
		If CLng(apintSyuturyoku)=1 or CLng(apintCyouHyo) = 2 Then
			If Request("selKigyoList")<>"0" Then	'企業選択あり
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			End If
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xSql = xSql & "     >= " & apstrFromTime & " "
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xSql = xSql & "     < " & apstrToTime & " "
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD"
		Else
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xSql = xSql & "     >= " & apstrFromTime & " "
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xSql = xSql & "     < " & apstrToTime & " "
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
		End If
	End If
	xSql = xSql & "           ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		If CStr(apintPreKbn) = "1" Then
			'地区ごとにGROUP化
			xSql = xSql & " ,M_店舗.地区CD "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態ごとにGROUP化
			xSql = xSql & " ,M_店舗.業態CD "
		End If
	End If
	
	xSql = xSql & "  ) WK_数量 "
	xSql = xSql & " ON " & xTblNm & ".企業CD = WK_数量.企業CD " 

	If CLng(apintSyuturyoku)<>1 and CLng(apintCyouHyo) = 1 Then
		xSql = xSql & " AND " & xTblNm & ".店舗CD = WK_数量.店舗CD " 
	End If
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = WK_数量.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_数量.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ部門CD = WK_数量.ﾒﾆｭｰ部門CD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ部門名称 = WK_数量.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰCD = WK_数量.ﾒﾆｭｰCD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ名称 = WK_数量.ﾒﾆｭｰ名称 "
	If apintTimeKbn = "1" Then
		xSql = xSql & " AND M_時間帯.出力順 = WK_数量.出力順 " 
	End If
	
	If CLng(apintSyuturyoku) = 1 or CLng(apintCyouHyo) = 2 Then
		If CStr(apintPreKbn) = "1" Then
			'地区ごとにGROUP化
			xSql = xSql & " AND M_店舗.地区CD = WK_数量.地区CD "
		ElseIf CStr(apintPreKbn) = "2" Then
			'業態ごとにGROUP化
			xSql = xSql & " AND M_店舗.業態CD = WK_数量.業態CD "
		End If
	End If
	
	'帳票設定用SQL
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	If CLng(apintSyuturyoku)=1 or CLng(apintCyouHyo) = 2 Then
		If Request("selKigyoList")<>"0" Then	'企業選択あり
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
		End If
	Else
		xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & xWhere
	If apintTimeKbn = "2" Then
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		xSql = xSql & "     >= " & apstrFromTime & " "
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 < " & apstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		xSql = xSql & "     < " & apstrToTime & " "
	End if
	
	'地区・業態合計の場合、地区CD(業態CD)をWHERE条件に追加
	If CLng(apintCyouHyo) = 2 and CStr(apintPreKbn) <> "3" Then
		If apstrSelMeisai <> "0" Then
			If CStr(apintPreKbn) = "1" Then
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + "
				xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & apstrSelMeisai & ")"
			Else
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + "
				xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,M_店舗.業態CD),4)) IN (" & apstrSelMeisai & ")"
			End If
		End If
	End If

	objConn.execute xSql,xRecCnt
	
	If err.number <> 0 Then
		Call csOutputLogTxt(err.number, "afCreateWKTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Call asErrorHTML(99)
		Exit Function
	End If
			
	If xRecCnt <> 0 Then
		'明細データあり
		apDataFlg = True
	End If
	
	'戻値設定
	afCreateWKTbl = True
	
end function
%>

<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  機能概要　: SVA_時間帯別ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'*            : Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTemp
Dim xTempData()
	
	afWkUpdate = false
	
	xSql = "SELECT SESSIONID,作成日時,企業CD,時間帯CD,上位CD,店舗CD"								' 0～ 5列
	xSql = xSql & ",ｸﾞﾙｰﾌﾟKey,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"	' 6～12列
	xSql = xSql & ",数量,売価金額,原価金額,対比項目,合計,RANKA,RANKB"								'13～19列
	xSql = xSql & " FROM SVA_時間帯別ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	
	'地区・業態合計出力時、店舗CDはORDER順に含めない
	If CLng(apintPreKbn) <> 3 and CLng(apintCyouHyo) = 2 Then
		xSql = xSql & " ORDER BY 企業CD,上位CD,時間帯CD"
	Else
		xSql = xSql & " ORDER BY 企業CD,上位CD,店舗CD,時間帯CD"
	End If
	
	If apintPrevTani = "2" Then
		xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ｸﾞﾙｰﾌﾟKey"
	End If
	Select Case CLng(apintSort) 
	Case 2		'数量順
		xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD ASC"
	Case 3		'粗利順
		xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD ASC"
	Case Else	'金額順
		xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD ASC"
	End Select
	
	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
		Exit Function
	End Select
	
	Dim xTmpKigyoCd
	Dim xTmpTikuGyotaiCd
	Dim xTmpTenpoCd
	Dim xTmpBmnKey
	Dim xTmpJikantaiCd
	Dim xRuikei
	Dim xIdx
	Dim xJuni
	xTmpKigyoCd = 0
	xTmpTikuGyotaiCd = 0
	xTmpTenpoCd = 0
	xTmpBmnKey = 0
	xTmpJikantaiCd = 0
	xRuikei = 0
	xJuni = 0
	For xIdx=0 To xCnt-1
		Dim xBaika
		Dim xGenka
		Dim xKouseiRate
		Dim xRuikeiRate
		Dim xRankText
		
		If CLng(apintPreKbn) <> 3 and CLng(apintCyouHyo) = 2 Then
			'地区・業態合計出力時、ｷｰﾌﾞﾚｲｸ条件に店舗CDを含めない
			If CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
				OR CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(4,xIdx)) _
				OR xTmpBmnKey <> xTempData(6,xIdx) _
				OR CLng(xTmpJikantaiCd) <> CLng(xTempData(3,xIdx)) Then
				xTmpKigyoCd = xTempData(2,xIdx)
				xTmpTikuGyotaiCd = xTempData(4,xIdx)
				xTmpTenpoCd = xTempData(5,xIdx)
				xTmpBmnKey = xTempData(6,xIdx)
				xTmpJikantaiCd = xTempData(3,xIdx)
				xRuikei = 0
				xJuni = 0
			End If
		Else
			'店舗明細の場合、店舗CDを含める
			If CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
				OR CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(4,xIdx)) _
				OR CLng(xTmpTenpoCd) <> CLng(xTempData(5,xIdx)) _
				OR xTmpBmnKey <> xTempData(6,xIdx) _
				OR CLng(xTmpJikantaiCd) <> CLng(xTempData(3,xIdx)) Then
				xTmpKigyoCd = xTempData(2,xIdx)
				xTmpTikuGyotaiCd = xTempData(4,xIdx)
				xTmpTenpoCd = xTempData(5,xIdx)
				xTmpBmnKey = xTempData(6,xIdx)
				xTmpJikantaiCd = xTempData(3,xIdx)
				xRuikei = 0
				xJuni = 0
			End If
		End If
		
		'売価、原価
		If CCur(xTempData(13,xIdx)) = 0 Then
			xBaika = 0
			xGenka = 0
		Else
			xBaika = CCur(xTempData(14,xIdx)) / CCur(xTempData(13,xIdx))
			xGenka = CCur(xTempData(15,xIdx)) / CCur(xTempData(13,xIdx))
		End If
		
		'構成比、累計比
		xRuikei = xRuikei + CCur(xTempData(16,xIdx))
		If CCur(xTempData(17,xIdx)) = 0 Then
			xKouseiRate = 0
			xRuikeiRate = 0
		Else
			xKouseiRate = CCur(xTempData(16,xIdx)) / CCur(xTempData(17,xIdx)) * 100
			xRuikeiRate = xRuikei / CCur(xTempData(17,xIdx)) * 100
		End If

		'ランク
		If xRuiKeiRate < CCur(xTempData(18,xIdx)) Then
			xRankText = "A"
		ElseIf xRuiKeiRate < CCur(xTempData(19,xIdx)) Then
			xRankText = "B"
		Else
			xRankText = "C"
		End If
		
		'順位
		xJuni = xJuni + 1
		
		xSql = "UPDATE SVA_時間帯別ABC分析 SET"
		xSql = xSql & " 売価 = " & xBaika
		xSql = xSql & ",原価 = " & xGenka
		xSql = xSql & ",構成比 = " & xKouseiRate
		xSql = xSql & ",累計比 = " & xRuikeiRate
		xSql = xSql & ",ランク = '" & xRankText & "'"
		xSql = xSql & ",順位 = " & xJuni
		xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & " AND 作成日時 = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)
		xSql = xSql & " AND 時間帯CD = " & xTempData(3,xIdx)
		xSql = xSql & " AND 上位CD = " & xTempData(4,xIdx)
		xSql = xSql & " AND 店舗CD = " & xTempData(5,xIdx)
		xSql = xSql & " AND ｸﾞﾙｰﾌﾟKey = '" & xTempData(6,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & xTempData(7,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = '" & xTempData(8,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ部門CD = " & xTempData(9,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰ部門名称 = '" & xTempData(10,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰCD = '" & xTempData(11,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ名称 = '" & xTempData(12,xIdx) & "'"
		objConn.execute xSql,xTemp
		
		If err<>0 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
		End If
		
		If xTemp<>1 Then
			Call asErrorHTML(99)
			Exit Function
		End If
	Next
	
	afWkUpdate = True
	
End Function
%>

<%
Function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: Function afGetWeekDay(apstrDate) 
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
	
	Select Case WeekDay(apstrDate)
	Case 1
		afGetWeekDay = "(日)"
	Case 2
		afGetWeekDay = "(月)"
	Case 3
		afGetWeekDay = "(火)"
	Case 4
		afGetWeekDay = "(水)"
	Case 5
		afGetWeekDay = "(木)"
	Case 6
		afGetWeekDay = "(金)"
	Case 7
		afGetWeekDay = "(土)"
	End Select		

End Function
%>

<%
Sub asGetTankoName(xTenkoCd)
'************************************************************************
'*  関数名　　: Sub asGetTankoName(xTenkoCd) 
'*  機能概要　: 天候名取得
'*  引数　　　: xTenkoCd : 天候CD
'*  戻り値　　: 天候名
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xTenko

	If isnull(xTenkoCd) Then
		xTenkoCd = ""
	End If

	'月のTOとFROMが同じ場合のみ、天候を表示(単日時のみ)
	If apstrDateF = apstrDateT and _
	   CLng(apintJyoken) = 3 and _
	   apstrSelectTenpoCd <> P_CON_TOTALSUM_CD Then
	
		Select Case CStr(xTenkoCd)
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
		Case Else
			xTenko = " 天候：その他"
		End Select
		apstrMeisaiRPTHeader = apstrMeisaiRPTHeader & xTenko
	End If
End Sub
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xVal
Dim xIdx
Dim xDataExistFlg
Dim xFieldNm
Dim xFieldCd
Dim xOrderCd
Dim xSelKigyo
	
	afGetTenpoData = False
	
	'抽出対象企業CD設定
	xSelKigyo = CStr(Request("selKigyoList"))
	
	'総合計のみ 選択時は、ｾﾚｸﾄﾎﾞｯｸｽ内容は「総合計」のみ
	If CLng(apintSyuturyoku) = 1 Then
		Redim apstrSelTenpoData(3,0)
		apstrSelTenpoData(0,0) = "99999999"
		apstrSelTenpoData(1,0) = "99999"
		apstrSelTenpoData(2,0) = "0"
		apstrSelTenpoData(3,0) = "★総合計★"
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
		
		apintTenpoCnt = 1
		afGetTenpoData = True
		Exit Function
	End If

	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If CLng(apintTenpoKbn) <> 1 Then
		'企業CD8桁0埋め + 店舗CD4桁0埋め
		apMeisaiKigyoCd = Right("00000000" & aplngKigyoCd, 8)
		apMeisaiTenpoCd = Right("00000" & apstrTenpoCd, 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
		apintTenpoCnt = 1
		afGetTenpoData = True
		Exit Function
	End If
	
	'初期化
	xFieldNm = "店舗名称"
	xFieldCd = "店舗CD"
	xOrderCd = "上位CD"
			
	'地区or業態 合計のみの場合は、セレクトボックス内容は地区or業態
	If CLng(apintPreKbn) = 1 or CLng(apintPreKbn) = 2 Then
		If CLng(apintCyouHyo) = 2 Then
			xFieldNm = "上位名称"
			xFieldCd = "上位CD"
			xOrderCd = ""
		End If
	End If
	
	'SQL作成
	xSql = "SELECT * FROM (SELECT 企業CD, " & xFieldCd & ", " 
	
	'店舗名時のみ、上位CDを取得する(ソート条件にするため)
	If xOrderCd <> "" Then
		xSql = xSql & xOrderCd & ", " 
	Else
		'列番号が合わなくなるので、ダミー値を設定
		xSql = xSql & " 0 as ﾀﾞﾐｰ列, "
	End If
	
	xSql = xSql & xFieldNm & " "
	xSql = xSql & " FROM SVA_時間帯別ABC分析 "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSelectSysDate & "'"
	'「総合計」の重複を避ける
	xSql = xSql & " AND 企業CD NOT IN(99999999) "
	xSql = xSql & " GROUP BY 企業CD, 上位CD, "
	
	'店舗名称の場合のみ、店舗CDでソート
	If xOrderCd <> "" Then
		xSql = xSql & " 店舗CD, " 
	End If
	xSql = xSql & xFieldNm & " "
	
	'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
	If CLng(apintSyuturyoku) <> 0 Then
		xSql = xSql & " UNION ( SELECT 99999999 AS 企業CD,99999 AS 店舗CD,0 AS 上位CD,'★総合計★' AS 店舗名称) "
	End If
	
	xSql = xSql & " ) WK_店舗情報 "
	
	'ORDER句
	xSql = xSql & " ORDER BY "
	
	Select Case CLng(apintFcKbn)
	Case "2", "3"
		xSql = xSql & " CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
	Case Else
		xSql = xSql & " 企業CD"
	End Select
	
	xSql = xSql & ",上位CD"
	
	'店舗名称の場合のみ、店舗CDでソート
	If xOrderCd <> "" Then
		xSql = xSql & ",店舗CD "
	End If
	
		
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrSelTenpoData,False)
	Select Case xResult
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyo(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)	
		Exit Function	
	Case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)	
		Exit Function
	End Select
	
	'画面遷移してきた場合、取得した表示対象店舗に
	'その値があるかをﾁｪｯｸ(実績がない場合、1件目のﾃﾞｰﾀを表示する)
	Dim xDispCount
	xDispCount = Request("hidDispCount")
	
	If xDispCount <> "" Then		
		xDataExistFlg = False
		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(0,xIdx), 8) & _
				   Right("00000" & apstrSelTenpoData(1,xIdx), 5)
			If xVal = CStr(apstrSelectTenpoCd) Then
				xDataExistFlg = True
			End If
		Next
	Else
		xDataExistFlg = True
	End If
	
	If xDataExistFlg = False Then
		'実績にﾃﾞｰﾀがない場合、1件目のﾃﾞｰﾀを表示する
		apstrSelectTenpoCd = ""
	End If
	
	
	If CStr(apstrSelectTenpoCd) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apMeisaiKigyoCd = Right("00000000" & apstrSelTenpoData(0,0), 8)
		apMeisaiTenpoCd = Right("00000" & apstrSelTenpoData(1,0), 5)
		apstrSelectTenpoCd = apMeisaiKigyoCd & apMeisaiTenpoCd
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
	
	'地区業態が選択されている、かつ合計のみの場合は、
	'画面遷移用にダミーの店舗CDを取得する(地区・業態のTOP1の店舗CD)
	If (CLng(apintPreKbn) = 1 or CLng(apintPreKbn) = 2) and CLng(apintCyouHyo) = 2 Then
		If Not(afGetDummyTenpoCd) Then
			Exit Function
		End If
	End If
	
	afGetTenpoData = True
End Function
%>

<%
Function afGetDummyTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetDummyTenpoCd() 
'*  機能概要　: 店舗CD取得(地区/業態・合計のみ時)
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xTblNm
Dim xFieldNm
Dim xData()

	afGetDummyTenpoCd = False
	
	if CLng(apintPreKbn) = 1 then
		xTblNm = "M_地区"
		xFieldNm = "地区CD"
	else
		xTblNm = "M_業態"
		xFieldNm = "業態CD"
	end if
	
	xSql = "SELECT M_店舗.店舗CD FROM M_店舗 "
	xSql = xSql & "INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apMeisaiKigyoCd, apstrSelTenpo)
	xSql = xSql & ") WK_店舗選択 "
	xSql = xSql & " ON WK_店舗選択.企業CD = M_店舗.企業CD AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " (SELECT 企業CD, " & xFieldNm & " FROM " & xTblNm
	xSql = xSql & "  WHERE "
	xSql = xSql & "  企業CD = " & apMeisaiKigyoCd & " AND " 
	xSql = xSql &	xFieldNm  & " = " & apMeisaiTenpoCd & ") WK_地区業態 "
	xSql = xSql & " ON "
	xSql = xSql & " WK_地区業態.企業CD = M_店舗.企業CD AND "
	xSql = xSql & " WK_地区業態." & xFieldNm & " = M_店舗." & xFieldNm
	xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD "

	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetDummyTenpoCd(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)	
		exit function	
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)	
		exit function
	end select
	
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
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = False
	
	xSql = "SELECT 企業略称 FROM M_企業 "
	xSql = xSql & " WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		asErrorHTML(SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End Select
	
	apstrSelKigyoNm = xData(0,0)
	
	afGetKigyoNm = True
End Function
%>

<%
Function afGetTenpoIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoIndex() 
'*  機能概要　: 地区別/業態別選択時、紐づく店舗のINDEXを取得する
'*  引数　　　: なし
'*  戻り値　　: 成功時: true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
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
	xTblNm = cfGetTargetMasterTableName(CLng(apintFcKbn))

	'業態CD ⇒ M_店舗 ⇒ MT_店舗選択
	xSql = ""
	xSql = xSql & " SELECT 表示順 FROM " & xTblNm
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " M_店舗 ON M_店舗.企業CD = " & xTblNm & ".表示企業CD AND "
	xSql = xSql & "			  M_店舗.店舗CD = " & xTblNm & ".表示店舗CD "
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, xKiten, xSelKigyo, apstrSelTenpo)
	xSql = xSql & ") WK_店舗選択 "
	xSql = xSql & " ON WK_店舗選択.企業CD = M_店舗.企業CD AND WK_店舗選択.店舗CD = M_店舗.店舗CD "
	
	If CLng(apintPreKbn) = 1 Then
		'地区別
		xSql = xSql & " INNER JOIN M_地区 ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "           AND M_店舗.地区CD = M_地区.地区CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	ElseIf CLng(apintPreKbn) = 2 Then
		'業態別
		xSql = xSql & " INNER JOIN M_業態 ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "           AND M_店舗.業態CD = M_業態.業態CD "
		If apstrSelMeisai <> "0" Then
			xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+"
			xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)) IN (" & apstrSelMeisai & ") "
		End If
	End If
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,False)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetTenpoIndex(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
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

End Function %>

<%
Function afGetOpenTime(xTotalFlg)
'************************************************************************
'*  関数名　　: Sub afGetOpenTime 
'*  機能概要　: 営業開始時間取得
'*  引数　　　: xTotalFlg: True:合計 / False:店舗明細
'*  戻り値　　: 成功時:True / 失敗時:False
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xResulT
Dim xData()
Dim xCnt
Dim xGyotai
Dim xIdx
Dim xTempTime
	
	afGetOpenTime = False
	
	'業態CD設定
	If CLng(apintPreKbn)=1 Then 
		If CLng(apintCyouHyo)=1 Then
			xGyotai = apDmyGyotai
		End If	
	Else
		xGyotai = apGyotai
	End If
	
	xTempTime = "0"
	apstrStartTime = "0"
	
	'ﾏｽﾀから営業開始時間を取得
	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & " ISNULL(M_売上業態基本.出力順0, M_売上基本.出力順0) AS 出力順0, ISNULL(M_売上業態基本.出力順1, M_売上基本.出力順1) AS 出力順1,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順2, M_売上基本.出力順2) AS 出力順2, ISNULL(M_売上業態基本.出力順3, M_売上基本.出力順3) AS 出力順3,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順4, M_売上基本.出力順4) AS 出力順4, ISNULL(M_売上業態基本.出力順5, M_売上基本.出力順5) AS 出力順5,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順6, M_売上基本.出力順6) AS 出力順6, ISNULL(M_売上業態基本.出力順7, M_売上基本.出力順7) AS 出力順7,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順8, M_売上基本.出力順8) AS 出力順8, ISNULL(M_売上業態基本.出力順9, M_売上基本.出力順9) AS 出力順9,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順10, M_売上基本.出力順10) AS 出力順10, ISNULL(M_売上業態基本.出力順11, M_売上基本.出力順11) AS 出力順11,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順12, M_売上基本.出力順12) AS 出力順12, ISNULL(M_売上業態基本.出力順13, M_売上基本.出力順13) AS 出力順13,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順14, M_売上基本.出力順14) AS 出力順14, ISNULL(M_売上業態基本.出力順15, M_売上基本.出力順15) AS 出力順15,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順16, M_売上基本.出力順16) AS 出力順16, ISNULL(M_売上業態基本.出力順17, M_売上基本.出力順17) AS 出力順17,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順18, M_売上基本.出力順18) AS 出力順18, ISNULL(M_売上業態基本.出力順19, M_売上基本.出力順19) AS 出力順19,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順20, M_売上基本.出力順20) AS 出力順20, ISNULL(M_売上業態基本.出力順21, M_売上基本.出力順21) AS 出力順21,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順22, M_売上基本.出力順22) AS 出力順22, ISNULL(M_売上業態基本.出力順23, M_売上基本.出力順23) AS 出力順23,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順24, M_売上基本.出力順24) AS 出力順24, ISNULL(M_売上業態基本.出力順25, M_売上基本.出力順25) AS 出力順25,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順26, M_売上基本.出力順26) AS 出力順26, ISNULL(M_売上業態基本.出力順27, M_売上基本.出力順27) AS 出力順27,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順28, M_売上基本.出力順28) AS 出力順28, ISNULL(M_売上業態基本.出力順29, M_売上基本.出力順29) AS 出力順29,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順30, M_売上基本.出力順30) AS 出力順30, ISNULL(M_売上業態基本.出力順31, M_売上基本.出力順31) AS 出力順31,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順32, M_売上基本.出力順32) AS 出力順32, ISNULL(M_売上業態基本.出力順33, M_売上基本.出力順33) AS 出力順33,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順34, M_売上基本.出力順34) AS 出力順34, ISNULL(M_売上業態基本.出力順35, M_売上基本.出力順35) AS 出力順35,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順36, M_売上基本.出力順36) AS 出力順36, ISNULL(M_売上業態基本.出力順37, M_売上基本.出力順37) AS 出力順37,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順38, M_売上基本.出力順38) AS 出力順38, ISNULL(M_売上業態基本.出力順39, M_売上基本.出力順39) AS 出力順39,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順40, M_売上基本.出力順40) AS 出力順40, ISNULL(M_売上業態基本.出力順41, M_売上基本.出力順41) AS 出力順41,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順42, M_売上基本.出力順42) AS 出力順42, ISNULL(M_売上業態基本.出力順43, M_売上基本.出力順43) AS 出力順43,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順44, M_売上基本.出力順44) AS 出力順44, ISNULL(M_売上業態基本.出力順45, M_売上基本.出力順45) AS 出力順45,"
	xSql = xSql & " ISNULL(M_売上業態基本.出力順46, M_売上基本.出力順46) AS 出力順46, ISNULL(M_売上業態基本.出力順47, M_売上基本.出力順47) AS 出力順47 "
	xSql = xSql & "FROM M_売上基本 "
	
	If xTotalFlg = True Then
		'総合計出力時
		
		'店舗の絞込み
		xSql = xSql & " INNER JOIN M_店舗 ON M_売上基本.企業CD = M_店舗.企業CD "
		xSql = xSql & "  INNER JOIN ( "
		If Request("selKigyoList") <> "0" Then
			xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrSelTenpo)
		Else
			xSql = xSql &      cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, 0, apstrSelTenpo)
		End If
		xSql = xSql & "  ) WK_選択店舗 "
		xSql = xSql & "  ON "
		xSql = xSql & "  M_店舗.企業CD = WK_選択店舗.企業CD AND "
		xSql = xSql & "  M_店舗.店舗CD = WK_選択店舗.店舗CD "
		
		If CStr(apstrSelMeisai) <> "0" Then
			'地区・または業態を条件に追加
			If CStr(apintPreKbn) = "1" Then
				'地区ﾏｽﾀ
				xSql = xSql & " INNER JOIN "	
				xSql = xSql & "(SELECT 企業CD,地区CD FROM M_地区 "
				xSql = xSql & " WHERE "
				xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrSelMeisai & ")"
				xSql = xSql & " ) M_地区 ON "
				xSql = xSql & " M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
			ElseIf CStr(apintPreKbn) = "2" Then
				'業態ﾏｽﾀ
				xSql = xSql & " INNER JOIN "	
				xSql = xSql & "(SELECT 企業CD,業態CD FROM M_業態 "
				xSql = xSql & " WHERE "
				xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,業態CD),4)) IN (" & apstrSelMeisai & ")"
				xSql = xSql & " ) M_業態 ON "
				xSql = xSql & " M_店舗.企業CD = M_業態.企業CD AND M_店舗.業態CD = M_業態.業態CD "
			End If
			
		End If
		
		xSql = xSql & "LEFT JOIN M_売上業態基本 ON "
		xSql = xSql & " M_売上業態基本.企業CD = M_売上基本.企業CD AND M_売上業態基本.業態CD = M_店舗.業態CD "

	Else
		'店舗明細出力時
		xSql = xSql & "LEFT JOIN M_売上業態基本 ON "
		xSql = xSql & " M_売上業態基本.企業CD = M_売上基本.企業CD AND M_売上業態基本.業態CD = " & xGyotai & " "
		xSql = xSql & "WHERE M_売上基本.企業CD = " & apstrSelKigyoCd
	End If

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetOpenTime(kensaku.asp):" & err.Description, "Error", apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apstrStartTime = "0"
	Case Else
		
		If xTotalFlg = True Then
			'総合計出力時
			Dim xCol
			
			For xCol = 0 To Ubound(xData,2)
				For xIdx = 0 To 47
					If CLng(xData(xIdx,xCol))=1 Then
						xTempTime = cfZeroFmt(Int(xIdx/2),2) & ":" & cfZeroFmt((xIdx/2-Int(xIdx/2))*60,2)
						If CCur(apstrStartTime) < CCur(left(xTempTime,2)) + CCur(right(xTempTime,2)/60) Then
							apstrStartTime = CCur(left(xTempTime,2)) + CCur(right(xTempTime,2)/60)
						End If
					End If
				Next
			Next
		Else
			'店舗明細出力時
			For xIdx = 0 To 47
				If CLng(xData(xIdx,0))=1 Then
					xTempTime = cfZeroFmt(Int(xIdx/2),2) & ":" & cfZeroFmt((xIdx/2-Int(xIdx/2))*60,2)
					If CCur(apstrStartTime) < CCur(left(xTempTime,2)) + CCur(right(xTempTime,2)/60) Then
						apstrStartTime = CCur(left(xTempTime,2)) + CCur(right(xTempTime,2)/60)
					End If
				End If
			Next
		End If
	End Select
	
	afGetOpenTime = True
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xSelTitle
Dim xBtnBack      '前へﾎﾞﾀﾝ表示切替
Dim xBtnNext	  '次へﾎﾞﾀﾝ表示切替
DIm xDispBtnTbl   '前へ/次へﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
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
	xBtnBack = "hidden"
	xBtnNext = "hidden"
	xDispBtnTbl = "display:none;"

	If CLng(apintTenpoKbn) = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		For xIdx = 0 To Ubound(apstrSelTenpoData, 2)
			xVal = Right("00000000" & apstrSelTenpoData(0,xIdx), 8) & Right("00000" & apstrSelTenpoData(1,xIdx), 5)
			If CStr(xVal) = CStr(apstrSelectTenpoCd) Then 
				xSelectIdx = xIdx
			End If
		Next
	
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xBtnBack = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < Ubound(apstrSelTenpoData, 2) Then
			xBtnNext = "visible"
		End If
		
		If xBtnNext = "visible" or xBtnBack = "visible" Then
			xDispBtnTbl = "display:block;"
		End If
	End if
	
	'セレクトボックスタイトルを設定
	xSelTitle = "店舗名"
	
	'地区or業態 合計のみの場合は、セレクトボックス内容は地区or業態
	If CLng(apintCyouHyo) = 2 Then
		If CLng(apintPreKbn) = 1 Then
			xSelTitle = "地区名"
		ElseIf CLng(apintPreKbn) = 2 Then
			xSelTitle = "業態名"
		End If
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTbl = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	
	'総合計の場合、「全店舗」ﾎﾞﾀﾝのみを表示する
	'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
	If CLng(apintTenpoKbn) = 1 Then
	    If CLng(apintTenpoCnt) > 1 Then
		    xDispPDFAll = "display:block;"
	    End If
	End If
			
	'総合計選択時にｴﾗｰ発生の場合、選択ﾃﾞｰﾀﾎﾞﾀﾝは表示しない
	If apstrSelectTenpoCd <> P_CON_TOTALSUM_CD or _
	   (apstrSelectTenpoCd = P_CON_TOTALSUM_CD and apintErrorCd = 0) Then
		If CLng(apintTenpoKbn) = 1 Then 
			'本部ﾛｸﾞｲﾝ時は「選択店舗PDF」ﾎﾞﾀﾝ
			xDispPDF = "display:block;"
		Else
			'店舗ﾛｸﾞｲﾝ時は「店舗PDF」ﾎﾞﾀﾝ
			xDispPDFTenpo = "display:block;"
		End If
	End If
	
	'PDF出力ﾎﾞﾀﾝ表示領域の切替
	If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	'対象日ﾍｯﾀﾞ
	Dim xTaisyobi
	xTaisyobi = apstrMeisaiRPTHeader
	
	'総合計で相違ﾁｪｯｸｴﾗｰの場合、日付を表示しない
	If apstrSelectTenpoCd = P_CON_TOTALSUM_CD and apintErrorCd <> 0 Then
		xTaisyobi = ""
	End If
%>

<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
	<input type="hidden" name="hidErrorCd" value="<%=apintErrorCd%>">
	
<!-- 前へ / 次へボタン-->
  <br>
  <div style="width:860px;">
	<table style="<%=xDispBtnTbl%>;">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%=xBtnBack%>" />
	    </td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_left" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%=xBtnNext%>" />
	  </td></tr>
	</table>

<!-- 検索条件表示部 -->
	  <div class="divMeisaiFrame">
		<table>
		  <tr>
		    <td width="60px">対象日</td>
		    <td width="490px">：&nbsp;&nbsp; <%=xTaisyobi%></td>
		    <td width="50px">出力順</td>
		    <td>：&nbsp;&nbsp; <%=xSort%></td>
		  </tr>
<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
	Dim xKigyoTitle
	xKigyoTitle = "企業名(R)"
	
	if CLng(apintFcKbn) = 2 then
		xKigyoTitle = "企業名(E)"
	end if
	
	If CLng(apintPreKbn) <> 4 and (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) Then 
%>
		  <tr>
		    <td width="60px"><%=xKigyoTitle%></td>
		    <td colspan="3">：&nbsp;&nbsp; <%=apstrSelKigyoNm%></td>
		  </tr>
<%  End If %>
		  
<% '店舗ログイン時、総合計選択時は明細の店舗セレクトボックスを表示しない
	If CLng(apintTenpoKbn) = 1 then %>
		  <tr>
			<td width="60px"><%=xSelTitle%></td>
		    <td colspan="3">：&nbsp;&nbsp;
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				for xIdx = 0 to ubound(apstrSelTenpoData, 2) 
					xVal = Right("00000000" & apstrSelTenpoData(0,xIdx), 8) & Right("00000" & apstrSelTenpoData(1,xIdx), 5)
					if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
						<option value="<%=xVal%>" selected>
						  <%=apstrSelTenpoData(3, xIdx)%></option>
<%                  else %>
				        <option value="<%=xVal%>">
				          <%=apstrSelTenpoData(3, xIdx)%></option>
<%                  end if %>
<%              next %>
			  </select>
		    </td>
		  </tr>
<%  else %>
	<input type="hidden" name="selTenpoMeisai" value="<%=Right("00000000" & aplngKigyoCd, 8) & Right("00000" & apstrTenpoCd, 5)%>">
<%  end if %>
		</table>
	</div>

<!-- PDF出力ボタン-->	
	<br>
	<table style="<%=xDispPDFTbl%>">
	  <tr>
	    <td>
		  <img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button img_left" id="btnOutPDFAll" alt="全店舗PDF出力"
	           style="<%=xDispPDFAll%>" onclick="asjOutPDFAllOnClick();" />
	    </td><td>
	      <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button img_left" id="btnOutPDF" alt="選択店舗PDF出力"
	           style="<%=xDispPDF%>" onclick="asjOutPDFOnClick();" />
	    </td><td>
	      <img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button img_left" id="btnOutPDFForTenpo" alt="店舗PDF出力"
	           style="<%=xDispPDFTenpo%>" onclick="asjOutPDFOnClick();" />
	  </td></tr>
	</table>
  </div>
	
	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSelectSysDate%>">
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
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'*            : Rev 15.6.4 <colgroup>廃止 by 田中
'*            : Rev 15.7.29 粗利等の合計が絶対値の合計となっている不具合対応 by tamura
'*            : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
Dim xRankA
Dim xRankB
Dim xstrRankA
Dim xstrRankB
Dim xstrRankC
Dim xSumGenRitsu
Dim xSumKouseihi
Dim xPageChange
Dim xTimeChange
'メニュー部門合計用
Dim xSumSuryo
Dim xSumGenKin
Dim xSumArari
Dim xSumUriKin
Dim xTotalGenRitsu


	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSystemDate)
	End If

	'----------------------------------------------
	'HTML表示開始
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'ランク設定
	xRankA = CLng(apstrMeisaiData(P_CON_COL_RANK_A, 0)) + 0.1
	xRankB = CLng(apstrMeisaiData(P_CON_COL_RANK_B, 0)) + 0.1
	
	xstrRankA = "0% ～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_A, 0)) & "%"
	xstrRankB = CStr(xRankA) & "% ～ " & CStr(apstrMeisaiData(P_CON_COL_RANK_B, 0)) & "%"
	xstrRankC = CStr(xRankB) & "% ～ 100%"
	
	'総合計タイトルの設定
	apstrTotalTitle = "時　間　帯　合　計"
	
	'初期値設定
	xPageChange = False  '改ページフラグ
	xTimeChange = True
	xSumSuryo = 0		 '数量
	xSumGenKin = 0		 '原価金額
	xSumArari = 0		 '粗利
	xSumUriKin = 0       '売上金額
%>
  <form name="frmMeisai">
<!-- 検索条件部作成 -->
	<%  '検索条件部出力
		Call asMakeKensakuInfoHTML() %>
<!-- ランク表示 -->
    <br>
    <a name="page_top">&nbsp;</a>
	<table>
	  <tr>
	    <td>Ａランク ： <%=xstrRankA%></td>
	    <td width="20px">&nbsp;</td>
	    <td>Ｂランク ： <%=xstrRankB%></td>
	    <td width="20px">&nbsp;</td>
	    <td>Ｃランク ： <%=xstrRankC%></td>
	  </tr>
	</table>

<%  '先頭へ戻る リンクの表示設定
	Dim xDispPageLink
	xDispPageLink = "display:none;"
	'出力ﾊﾟﾀｰﾝが「時間帯別」かつ時間指定が「選択なし」時のみアンカーリンク表示
	If apstrselTimeTbl = "0" and apintTimeKbn = 1 Then
		xDispPageLink = "display:block;"
	End If
%>

<!-- リンク表示 -->
<%  If xDispPageLink = "display:block;" Then %>
<%		For xIdx = 0 To Ubound(apstrTotalData, 2)  %>
	<a href="#<%=apstrTotalData(P_CON_COL_TOTAL_TIMECD, xIdx)%>">
	<%=apstrTotalData(P_CON_COL_TOTAL_TIMEZONE, xIdx)%></a>
	&nbsp;&nbsp;&nbsp;&nbsp;
	<% if (xIdx + 1) Mod 5 = 0 Then %> <br> <% End If %>
<%		Next %>	
<%	End If %>

<!-- 明細部 -->
	<br>
	<div id="divMeisaiTable" style="width:98%;">
	<table class="tbl_radius tbl_shadow tbl_center">
<%  
	Dim xColIdx      '部門コードでの改ページ
	Dim xColTimeIdx  '時間帯での改ページ
	 
	'初期化
	xColIdx = 0
	xColTimeIdx = 0
	
	'偶数列と奇数列で背景色を変更する
	For xIdx = 0 To UBound(apstrMeisaiData, 2)
		apstrBGColor = "cell_field_even"
		If xColIdx Mod 2 = 0 Then
			'偶数行は背景色を変更
			apstrBGColor = "cell_field_odd"
		End If
%>

<!-- 時間帯 -->
<%  '時間帯での改ページのみ表示
	If xTimeChange = True Then %>
		<tr>
	      <td width="965px" colspan="13" class="cell_noborder">
	      　　<a name="<%=apstrTotalData(P_CON_COL_TOTAL_TIMECD, xColTimeIdx)%>">&nbsp;</a>
	      </td>
	    </tr>
		<tr>
	      <td width="165px" colspan="2">■時間帯</td>
	      <td width="685px" colspan="9">：&nbsp;&nbsp;<%=apstrTotalData(P_CON_COL_TOTAL_TIMEZONE, xColTimeIdx)%></td>
	      <td width="150px" colspan="2" nowrap>
	        <a href="#page_top" style="<%=xDispPageLink%>">▲ページ先頭へ戻る</a>
	      </td>
	    </tr>
<%  End If %>

<!-- メニュー部門/グループ -->
<%  If xColIdx = 0 or xTimeChange = True Then
      '"部門"時のみ、メニュー部門名称を表示する
	  If CLng(apintPrevTani) = 2 Then 
		If xTimeChange <> True Then %>
	      <tr>
	        <td width="965px"  colspan="13" class="cell_noborder">&nbsp;</td>
	      </tr>
<%		  xTimeChange = False
		End If %>
	    <tr>
	      <td width="165px" colspan="2">■メニュー部門</td>
	      <td width="800px" colspan="11">：&nbsp;&nbsp;<%=apstrMeisaiData(P_CON_COL_MENUBUMONNM, xIdx)%></td>
	    </tr>
<%    End If %>
	  <tr>
	    <td width="45px" class="cell_header cell_center" nowrap>順位</td>
	    <td width="120px" class="cell_header cell_center" nowrap>メニューコード</td>
	    <td width="160px" class="cell_header cell_center" nowrap>メニュー名</td>
	    <td width="50px" class="cell_header cell_center" nowrap>原価率</td>
	    <td width="50px" class="cell_header cell_center" nowrap>数量</td>
	    <td width="50px" class="cell_header cell_center" nowrap>売価</td>
	    <td width="80px" class="cell_header cell_center" nowrap>売上金額</td>
	    <td width="80px" class="cell_header cell_center" nowrap>原価</td>
	    <td width="80px" class="cell_header cell_center" nowrap>原価金額</td>
	    <td width="80px" class="cell_header cell_center" nowrap>粗利</td>
	    <td width="55px" class="cell_header cell_center" nowrap>構成比</td>
	    <td width="55px" class="cell_header cell_center" nowrap>累計比</td>
	    <td width="60px" class="cell_header cell_center" nowrap>ランク</td>
	  </tr>
<%  End If %>
	  
<%  '明細部 -- Sta
	xColIdx = xColIdx + 1 
    
	%>
	  <tr>
	    <!-- 順位 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=apstrMeisaiData(P_CON_COL_JYUNI, xIdx)%></td>
	    <!-- ﾒﾆｭｰCD -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=apstrMeisaiData(P_CON_COL_MENU_CD, xIdx)%></td>
	    <!-- ﾒﾆｭｰ名称 -->
	    <td class="<%=apstrBGColor%> cell_left" nowrap>
	      <%=apstrMeisaiData(P_CON_COL_MENU_NM, xIdx)%></td>
	    <!-- 原価率 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_GENKARITSU, xIdx),1)%>%</td>
	    <!-- 数量 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_SURYO, xIdx),0) %>
		</td>
	    <!-- 売価 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_BAIKA, xIdx),0) %>
	    </td>
	    <!-- 売上金額 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_BAIKAKIN, xIdx),0) %>
	    </td>
	    <!-- 原価 -->
	    <td class="<%=apstrBGColor%> cell_right cell_right">
	      <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_GENKA, xIdx),0)%>
	    </td>
	    <!-- 原価金額 -->
	    <td class="<%=apstrBGColor%> cell_right">
		  <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_GENKAKIN, xIdx),0)%>
		</td>
	    <!-- 粗利 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_ARARI, xIdx),0)%>
	    </td>
	    <!-- 構成比 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KOUSEIHI, xIdx),1)%>%</td>
	    <!-- 累計比 -->
	    <td class="<%=apstrBGColor%> cell_right">
	      <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_RUIKEIHI, xIdx),1)%>%</td>
	    <!-- ランク -->
	    <td class="<%=apstrBGColor%> cell_center">
	      <%=apstrMeisaiData(P_CON_COL_RANK, xIdx)%></td>
	  </tr>
	  
<%  
    '合計値の計算
	xSumSuryo  = xSumSuryo + CCur(apstrMeisaiData(P_CON_COL_SURYO, xIdx))
	xSumGenKin = xSumGenKin + CCur(apstrMeisaiData(P_CON_COL_GENKAKIN, xIdx))
	xSumArari  = xSumArari + CCur(apstrMeisaiData(P_CON_COL_ARARI, xIdx))
	xSumUriKin = xSumUriKin + CCur(apstrMeisaiData(P_CON_COL_BAIKAKIN, xIdx))

	xPageChange = False
	'メニューグループキーが変わったら改ページ
	If xIdx = Ubound(apstrMeisaiData, 2) Then
		xPageChange = True
	Else  
		If CStr(apstrMeisaiData(P_CON_COL_MENUGROUPKEY, xIdx)) <> CStr(apstrMeisaiData(P_CON_COL_MENUGROUPKEY, xIdx+1)) Then
		    xPageChange = True
		Else
			'メニューグループKEYが同じでも、時間帯が変わる場合は改ページ
			If CStr(apstrMeisaiData(7, xIdx)) <> CStr(apstrMeisaiData(7, xIdx+1)) Then  
			    xPageChange = True
			End If
		End If
	End If
	
	If xPageChange = True Then  
%>
<!-- 合計部 -->
<%	  If CLng(apintPrevTani) = 2 then
		'原価率の計算(原価/売上*100)
		xSumGenRitsu = "0.0"
		If Not isnull(xSumUriKin) Then
			If CCur(xSumGenKin) > 0  and CCur(xSumUriKin) > 0 Then
				xCalc = CCur(xSumGenKin) / CCur(xSumUriKin) * 100
				xSumGenRitsu = cfRoundFormatNumber(xCalc, 1)
			End If
		End If
		xSumGenRitsu = CStr(xSumGenRitsu) & "%"
		
		'構成比の計算
		xSumKouseihi = "0.0"
		
		Dim xTotalItem	'構成比算出(総合計)
		Dim xSumItem	'構成比算出(明細合計)
		
		'構成比算出項目の設定
		Select Case CLng(apintSort)
		Case 1	'金額順
			xTotalItem = apstrTotalData(P_CON_COL_TOTAL_URIAGE, xColTimeIdx)
			xSumItem = xSumUriKin
		Case 2	'数量順
			xTotalItem = apstrTotalData(P_CON_COL_TOTAL_SURYO, xColTimeIdx)
			xSumItem = xSumSuryo
		Case Else	'粗利順
			xTotalItem = apstrTotalData(P_CON_COL_TOTAL_ARARI, xColTimeIdx)
			xSumItem = xSumArari
		End Select 
		
		If Not isnull(xSumItem) and Not isnull(xTotalItem) Then
			If CCur(xSumItem) > 0 and CCur(xTotalItem) > 0 Then
				xCalc = CCur(xSumItem) / CCur(xTotalItem) * 100
				xSumKouseihi = cfRoundFormatNumber(xCalc, 1)
			End If
		End If 
		xSumKouseihi = CStr(xSumKouseihi) & "%" 
%>
		<tr>
			<td width="165px" class="cell_header" colspan="2">メニュー部門合計</td>
			<td width="160px" class="sub_cell_field">&nbsp;</td>
			<td width="50px" class="sub_cell_field cell_right"><%=xSumGenRitsu%></td>
			<td width="50px" class="sub_cell_field cell_right">
			  <%=cfFormatCommaNumber(xSumSuryo,0)%>
			</td>
			<td width="50px" class="sub_cell_field">&nbsp;</td>
			<td width="80px" class="sub_cell_field cell_right">
			  <%=cfFormatCommaNumber(xSumUriKin,0)%>
			</td>
			<td width="80px" class="sub_cell_field">&nbsp;</td>
			<td width="80px" class="sub_cell_field cell_right">
			  <%=cfFormatCommaNumber(xSumGenkin,0)%>
			</td>
			<td width="80px" class="sub_cell_field cell_right">
			  <%=cfFormatCommaNumber(xSumArari,0)%>
			</td>
			<td width="55px" class="sub_cell_field cell_right"><%=xSumKouseihi%></td>
			<td width="55px" class="sub_cell_field">&nbsp;</td>
			<td width="60px" class="sub_cell_field">&nbsp;</td>
		</tr>
<%		'値の初期化
		xColIdx = 0
		xSumSuryo = 0
		xSumGenKin = 0
		xSumArari = 0
		xSumUriKin = 0
	  End If
    End If
    
	xTimeChange = False
	'時間帯が変わったら改ページ
	If xIdx = Ubound(apstrMeisaiData, 2) Then
		xTimeChange = True
	Else
		If CStr(apstrMeisaiData(7, xIdx)) <> CStr(apstrMeisaiData(7, xIdx+1)) Then  
		    xTimeChange = True
		End If
	End If
	
	If xTimeChange = True Then 
		'時間帯合計原価率の計算(原価/売上*100)
		xTotalGenRitsu = "0.0"
		If Not isnull(apstrTotalData(P_CON_COL_TOTAL_URIAGE, xColTimeIdx)) And apstrTotalData(P_CON_COL_TOTAL_GENKA, xColTimeIdx) Then
			If CCur(apstrTotalData(P_CON_COL_TOTAL_URIAGE, xColTimeIdx)) > 0  and _
			   CCur(apstrTotalData(P_CON_COL_TOTAL_GENKA, xColTimeIdx)) > 0 Then
				xCalc = CCur(apstrTotalData(P_CON_COL_TOTAL_GENKA, xColTimeIdx)) / CCur(apstrTotalData(P_CON_COL_TOTAL_URIAGE, xColTimeIdx)) * 100
				xTotalGenRitsu = cfRoundFormatNumber(xCalc, 1)
			End If
		End If
		xTotalGenRitsu = CStr(xTotalGenRitsu) & "%"
%>    
	  <!-- 店舗合計 -->
	  <tr>
		<td width="325px" class="cell_header cell_center" colspan="3"><%=apstrTotalTitle%></td>
		<td width="50px" class="sub_cell_field cell_right"><%=xTotalGenRitsu%></td>
		<td width="50px" class="sub_cell_field cell_right">
		  <%=cfFormatCommaNumber(apstrTotalData(P_CON_COL_TOTAL_SURYO, xColTimeIdx),0)%>
		</td>
		<td width="50px" class="sub_cell_field">&nbsp;</td>
		<td width="80px" class="sub_cell_field cell_right">
		  <%=cfFormatCommaNumber(apstrTotalData(P_CON_COL_TOTAL_URIAGE, xColTimeIdx),0)%>
		</td>
		<td width="80px" class="sub_cell_field">&nbsp;</td>
		<td width="80px" class="sub_cell_field cell_right">
		  <%=cfFormatCommaNumber(apstrTotalData(P_CON_COL_TOTAL_GENKA, xColTimeIdx),0)%>
		</td>
		<td width="80px" class="sub_cell_field cell_right">
		  <%=cfFormatCommaNumber(apstrTotalData(P_CON_COL_TOTAL_ARARI, xColTimeIdx),0)%>
		</td>
		<td width="55px" class="sub_cell_field">&nbsp;</td>
		<td width="55px" class="sub_cell_field">&nbsp;</td>
		<td width="60px" class="sub_cell_field">&nbsp;</td>
	  </tr>
<%  'カウントアップ
	xColTimeIdx = xColTimeIdx + 1 
	End If
  Next %>
	</table>
	</div>
  </form>
 
<!-- 明細検索条件の設定 -->
<% Call asSetMeisaiSearchItem() %>

<!-- 詳細分析ﾎﾞﾀﾝを表示する -->
<script language="javascript">
<!--
	asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
	
	// 地区別・業態別の場合、店舗ﾏﾙﾁ選択の初期値に業態/地区に紐付く
	// 店舗のINDEXを設定する
	if ('<%=CLng(apintPreKbn)%>' != '3' && '<%=apstrTenpoIndex%>' != ''){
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
Sub asErrorHTML(xErrcd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: xErrcd：エラーコード
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'*            : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xMsg  'エラーメッセージ

	'エラー分別
	Select Case xErrcd
		Case SQL_DATA_NONE
			'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case SQL_DATA_DEL
			'ユーザによりデータが削除されています<br>検索をやり直してください"
			xMsg = MSG_ERR002
		Case 3
			'「売上基本マスタに必要なデータが存在しませんでした
			xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
		Case 4
			'対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください
			xMsg = MSG_ERR018
		Case 5
			'ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください
			xMsg = MSG_ERR019
		Case 6
			'時間帯の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください
			xMsg = MSG_ERR029
	    case 7
		    '「参照期間外です。<br>年度：yyyy、月度：yyyy/mm、日：yyyy/mm/dd以降のデータが参照可能です。」
		    xMsg = "参照期間外です。<br>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。"
    '		xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
		Case ELSE
			'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	End Select

	If CLng(xErrcd)<>SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSystemDate)
		End If
	End If
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'明細検索条件の設定
	Call asSetMeisaiSearchItem()
%>
<!-- ｴﾗｰﾒｯｾｰｼﾞ表示HTML作成 -->
	<form name="frmMeisai">
<%  '総合計表示時にｴﾗｰの場合のみ、検索条件赤枠を表示する
	If apHeaderDisp = True Then
		Call asMakeKensakuInfoHTML()
	End If %>
	  <table height="100px" width="860px">
	    <tr align="center">
		  <td nowrap align="center">
			  <span class="forMessage"><% = xMsg %></span>
		  </td>
	    </tr>
      </table>
	</form>

<!-- 詳細分析ﾎﾞﾀﾝを表示する(明細表示時のみ) -->
<% If CLng(xErrcd)<>SQL_NG and cstr(apintDispMode) = P_CON_MEISAI Then %>
		<script language="javascript">
		<!--
			asjSetImgBunsekiDisplay(1);	// 詳細分析ボタン
			
			// 地区別・業態別の場合、店舗ﾏﾙﾁ選択の初期値に業態/地区に紐付く
			// 店舗のINDEXを設定する
			if ('<%=CLng(apintPreKbn)%>' != '3' && '<%=apstrTenpoIndex%>' != ''){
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
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
%>
<script language="javascript">
<!--
	// 出力区分が地区・業態の場合、地区業態CDを隠し項目に設定、店舗CDには
	// その地区・業態のTOP1の店舗CDを設定する(遷移用)
	var jOutKbn = '<%=apintPreKbn%>';
	var jChohyo = '<%=apintCyouHyo%>';
	
	if ( (jOutKbn == 1 || jOutKbn == 2) && jChohyo == 2){
		// 地区計/業態計の場合、選択している企業CD+TOP1の店舗CD
		frmKensaku.hidSelKigyoCd.value = '<%=apMeisaiKigyoCd%>';
		frmKensaku.hidSelTenpoCd.value  = '<%=apstrDmyTenpoCd%>';
		frmKensaku.hidSelJyouiCd.value = '<%=apMeisaiTenpoCd%>';
			
	} else {
		// 区分店舗、地区・業態の合計以外の場合
		frmKensaku.hidSelKigyoCd.value  = '<%=apMeisaiKigyoCd%>';
		frmKensaku.hidSelTenpoCd.value  = '<%=apMeisaiTenpoCd%>';
		frmKensaku.hidSelJyouiCd.value = '';
	}
-->
</script>
<%
End Sub %>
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