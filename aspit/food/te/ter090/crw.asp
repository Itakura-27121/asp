<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      : Rev 12.4.10 新規作成 by 佐藤
'*  更新履歴　      : Rev 12.7.4  勤怠4次ﾌｪｰｽﾞ仕様追加 by 神田
'*  更新履歴　      : Rev 12.10.16 "人時生産性"⇒"人時売上高"に変更。M_FL管理閾値設定を見るように修正。 by 神田
'*  　　　　　　    : Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'*  　　　　　　    : Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 18.2.9  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'*                  : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by  by 鷺山
'*                  : Rev 25.3.31 V2A9-1213 【IO遅延】SQLのチューニングについて(help-13203 ) by 吉田
'************************************************************************
%>
Response.Charset = "Shift_JIS"
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->

<!--#INCLUDE FILE="crw_js.asp"-->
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

Dim apstrPgID				'TER090;通常 TER091;FCｼﾞｰ TER092;FCｻﾞｰ TER093;SVR

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)

Dim apstrReqDateY			'選択対象年(From)
Dim apstrReqDateM			'選択対象月(From)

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


Const P_CON_COL_KIGYOCD = 0			'企業CD
Const P_CON_COL_KIGYONM = 1			'企業名称
Const P_CON_COL_TENPOCD = 2			'店舗CD
Const P_CON_COL_TENPONM = 3			'店舗名称
Const P_CON_COL_KIGYONM_R = 4		'企業名称R
Const P_CON_COL_NENGETSU = 5		'対象年月
Const P_CON_COL_NENGAPPI = 6		'年月日
Const P_CON_COL_YOSAN = 7			'売上予算
Const P_CON_COL_JINKENHI = 8		'人件費
Const P_CON_COL_SHIFUTO_NINZU = 9	'ｼﾌﾄ人数
Const P_CON_COL_SHIFUTO_JIKAN = 10	'ｼﾌﾄ時間
Const P_CON_COL_YOUBI_COLOR = 11	'曜日文字色スタイルクラス名
Const P_CON_COL_KAIPAGE = 12
Const P_CON_COL_SHIKIICHI = 13		'人件費率の閾値
Const P_CON_COL_JIKANHYOJI = 14		'時間表示方法

Const P_CON_TIMEDISP_10 = 1         '10進表示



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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'************************************************************************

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
	apstrReqSelKigyoCd = CStr(Request("selKigyoList"))	'選択企業CD
	apstrReqSelTenpoCd = CStr(Request("selTenpoList"))	'選択店舗CD
	apintAddJyoken     = Request("addJyokenTenpo")		'検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apstrSelectTenpoCd = Request("searchTenpoCd")		'検索対象店舗CD(明細HTML表示時のみ)
	apstrReqDateY      = Request("Taisho_Year")
	apstrReqDateM      = Request("Taisho_Month")
	
	If (apstrReqSelTenpoCd = "0") Or apintTenpoKbn <> 1 Then
	'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrBaseDate = ""
	Else
		apstrBaseDate = Request("hidBaseDate")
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


	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	If CLng(apintWkCreate) = 1 Then
        'ワークテーブルのデータ作成
        If afMakeWk() = False Then
            Exit Sub
        End If
	End If


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = 1 Then
		'セレクトボックス用店舗データ取得
		If Not(afGetTenpoData) Then
			Exit Sub
		End If
		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = True
	End If	
	
	'明細取得SQL作成 & 実行
	If Not (afCreateSQL) Then Exit Sub
		
	If CLng(apintDispMode) = 1 Then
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



Function afMakeWk()
'************************************************************************
'*  関数名　　: Function afMakeWk()
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　: Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 18.2.9  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************
Dim xSql
Dim xDate
Dim xDateFrom	'対象年月初日
Dim xDateTo		'対象年月末日
'帳票表示設定用-sta
Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoCD_R
Dim xItemKigyoDisp_R
Dim xItemTenpoNM
'帳票表示設定用-end
Dim xTemp

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afMakeWk = False

	'対象日付抽出
	xDate = Left(apstrReqDateY, 4) & "年" & CStr(CLng(Right(apstrReqDateM, 2))) & "月"
	xDateFrom = apstrReqDateY & "/" & apstrReqDateM & "/01"
	xDateTo   = DateAdd("d", -1, DateAdd("m", 1, xDateFrom))

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "TEMP_店舗", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoDisp_R _
						, xItemTenpoNM, false) Then
		'エラー
		Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):帳票表示設定取得エラー(" & Err.Description & ")", "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
    
	'** WITH **
	xSql = "WITH CTE_MT_店舗選択表示 AS ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, Trim(CStr(Session("wk_ComCD"))), apstrSvrUserId, 9, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	xSql = xSql & " ) "
	xSql = xSql & " , CTE_M_店舗 AS ( "
	xSql = xSql & "     SELECT"
	xSql = xSql & "         M_店舗.企業CD"
	xSql = xSql & "         , M_店舗.店舗CD"
	xSql = xSql & "         , 店舗名称 "
	xSql = xSql & "     FROM"
	xSql = xSql & "         M_店舗 WITH (NOLOCK)"
	xSql = xSql & "         INNER JOIN CTE_MT_店舗選択表示 AS MT_店舗選択表示 "
	xSql = xSql & "             ON MT_店舗選択表示.企業CD = M_店舗.企業CD "
	xSql = xSql & "             AND MT_店舗選択表示.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " ) "
	xSql = xSql & " , CTE_E_人員配置F AS ( "
	xSql = xSql & "     SELECT"
	xSql = xSql & "         E_人員配置F.企業CD"
	xSql = xSql & "         , E_人員配置F.店舗CD"
	xSql = xSql & "         , 社員CD"
	xSql = xSql & "         , 年月日"
	xSql = xSql & "         , 人件費"
	xSql = xSql & "         , 労働時間"
	xSql = xSql & "         , 勤務区分 "
	xSql = xSql & "     FROM"
	xSql = xSql & "         E_人員配置F WITH (NOLOCK)"
	xSql = xSql & "         INNER JOIN CTE_MT_店舗選択表示 AS MT_店舗選択表示 "
	xSql = xSql & "             ON MT_店舗選択表示.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "             AND MT_店舗選択表示.店舗CD = E_人員配置F.店舗CD "
	xSql = xSql & "     WHERE"
	xSql = xSql & "         年月日 >= '" & xDateFrom & "'"
	xSql = xSql & "         AND 年月日 <= '" & xDateTo & "'"
	xSql = xSql & " ) "
	xSql = xSql & " , CTE_A_日別売上予算F AS ( "
	xSql = xSql & "     SELECT"
	xSql = xSql & "         A_日別売上予算F.企業CD"
	xSql = xSql & "         , A_日別売上予算F.店舗CD"
	xSql = xSql & "         , 売上日"
	xSql = xSql & "         , 金額 "
	xSql = xSql & "     FROM"
	xSql = xSql & "         A_日別売上予算F WITH (NOLOCK)"
	xSql = xSql & "         INNER JOIN CTE_MT_店舗選択表示 AS MT_店舗選択表示 "
	xSql = xSql & "             ON MT_店舗選択表示.企業CD = A_日別売上予算F.企業CD "
	xSql = xSql & "             AND MT_店舗選択表示.店舗CD = A_日別売上予算F.店舗CD "
	xSql = xSql & "     WHERE"
	xSql = xSql & "         売上日 >= '" & xDateFrom & "'"
	xSql = xSql & "         AND 売上日 <= '" & xDateTo & "'"
	xSql = xSql & " ) "
    '** INSERT **
	xSql = xSql & " INSERT INTO SVE_月間ｼﾌﾄ人件費率表 "
	xSql = xSql & " ( SESSIONID "
	xSql = xSql & " , 作成日時 "
	xSql = xSql & " , サーバー名 "
	xSql = xSql & " , 企業CD "
	xSql = xSql & " , 企業CDL "
	xSql = xSql & " , 企業名称L "
	xSql = xSql & " , 店舗CD "
	xSql = xSql & " , 店舗名称 "
	xSql = xSql & " , 企業名称R "
	xSql = xSql & " , 対象年月 "
	xSql = xSql & " , 年月日 "
	xSql = xSql & " , 売上予算 "
	xSql = xSql & " , 人件費 "
	xSql = xSql & " , ｼﾌﾄ人数 "
	xSql = xSql & " , ｼﾌﾄ時間 "
	xSql = xSql & " , 時間表示方法 "
	xSql = xSql & " ) "
	'** SELECT **
	xSql = xSql & " SELECT "
	xSql = xSql & "   '" & apstrSessionID & "'"
	xSql = xSql & " , '" & apstrSysDate & "'"
	xSql = xSql & " , '" & cfGetServerName & "'"
	xSql = xSql & " , TEMP_店舗.企業CD "
	xSql = xSql & " , " & xItemKigyoCD_L
	xSql = xSql & " , " & xItemKigyoNM_L
	xSql = xSql & " , TEMP_店舗.店舗CD "
	xSql = xSql & " , " & xItemTenpoNM & " AS 店舗名称 "
	xSql = xSql & " , " & xItemKigyoDisp_R
	xSql = xSql & " , '" & xDate & "' AS 対象年月 "
	xSql = xSql & " , TEMP_期間.日付 "
	xSql = xSql & " , ISNULL(金額,0) AS 売上予算 "
	'人件費
	xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.金額計算端数 = 0 THEN ROUND(ISNULL(人件費,0) + 0.9,0,1) "	'切上げ
	xSql = xSql & "        WHEN VM_店舗別勤怠設定.金額計算端数 = 1 THEN ROUND(ISNULL(人件費,0),0,1) "		'切捨て
	xSql = xSql & "        WHEN VM_店舗別勤怠設定.金額計算端数 = 2 THEN ROUND(ISNULL(人件費,0),0) "			'四捨五入
	xSql = xSql & "    END AS 人件費 "
	xSql = xSql & " , ISNULL(ｼﾌﾄ人数,0) AS ｼﾌﾄ人数 "
	xSql = xSql & " , ISNULL(ｼﾌﾄ時間,0) AS ｼﾌﾄ時間 "
	xSql = xSql & " , VM_店舗別勤怠設定.時間表示方法 "

	'** FROM **
	xSql = xSql & " FROM (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') TEMP_期間 "
	'** JOIN **
	xSql = xSql & " CROSS JOIN "
	xSql = xSql & "      (SELECT 企業CD,店舗CD,店舗名称 "
	xSql = xSql & "         FROM CTE_M_店舗 AS M_店舗 "
	xSql = xSql & "        WHERE EXISTS ( SELECT A_日別売上予算F.店舗CD "
	xSql = xSql & "                        FROM CTE_A_日別売上予算F AS A_日別売上予算F "
	xSql = xSql & "                        WHERE A_日別売上予算F.企業CD = M_店舗.企業CD "
	xSql = xSql & "                          AND A_日別売上予算F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "                     ) "
	xSql = xSql & "           OR EXISTS ( SELECT E_人員配置F.店舗CD "
	xSql = xSql & "                         FROM CTE_E_人員配置F AS E_人員配置F "
	xSql = xSql & "                         LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "                           ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "                          AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "                         LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "                           ON E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "                          AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "                          AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "                        WHERE  VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                          AND E_人員配置F.企業CD = M_店舗.企業CD "
	xSql = xSql & "                          AND E_人員配置F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "                     ) "
	xSql = xSql & "      ) TEMP_店舗 "
	'** JOIN VM_店舗別勤怠設定 **
	xSql = xSql & "  LEFT JOIN VM_店舗別勤怠設定 WITH (NOLOCK)"
	xSql = xSql & "    ON TEMP_店舗.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "   AND TEMP_店舗.店舗CD = VM_店舗別勤怠設定.店舗CD "
	'** JOIN A_日別売上予算F **
	xSql = xSql & "  LEFT JOIN CTE_A_日別売上予算F AS A_日別売上予算F "
	xSql = xSql & "    ON TEMP_店舗.企業CD = A_日別売上予算F.企業CD "
	xSql = xSql & "   AND TEMP_店舗.店舗CD = A_日別売上予算F.店舗CD "
	xSql = xSql & "   AND TEMP_期間.日付 = A_日別売上予算F.売上日 "
	'** JOIN シフトデータ **
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 店舗CD, 年月日 "
	xSql = xSql & "                  , SUM( CASE WHEN 給与区分 = 0 "
	xSql = xSql & "                              THEN CASE WHEN 合計労働時間 = 0 "
	xSql = xSql & "                                        THEN 人件費 "
	xSql = xSql & "                                        ELSE 人件費 * ｼﾌﾄ時間 / 合計労働時間 "
	xSql = xSql & "                                   END "
	xSql = xSql & "                              ELSE 人件費 "
	xSql = xSql & "                         END ) AS 人件費 "
	xSql = xSql & "                  , SUM(CASE WHEN 勤務区分種別 = 0 THEN 1 ELSE 0 END) AS ｼﾌﾄ人数 "
	xSql = xSql & "                  , SUM(ｼﾌﾄ時間) AS ｼﾌﾄ時間 "
	'E_人員配置F
	xSql = xSql & "               FROM ( SELECT E_人員配置F.企業CD "
	xSql = xSql & "                           , E_人員配置F.店舗CD "
	xSql = xSql & "                           , E_人員配置F.社員CD "
	xSql = xSql & "                           , E_人員配置F.年月日 "
	xSql = xSql & "                           , M_社員.給与区分 "
	xSql = xSql & "                           , "
	If CStr(Session("wk_ComType")) = CON_TENPO Then
	xSql = xSql & "                             CASE WHEN VM_店舗別勤怠設定.人件費表示時給者 = 0 AND M_社員.給与区分 = 2 THEN 0 "
	xSql = xSql & "                                  WHEN VM_店舗別勤怠設定.人件費表示日給者 = 0 AND M_社員.給与区分 = 1 THEN 0 "
	xSql = xSql & "                                  WHEN VM_店舗別勤怠設定.人件費表示月給者 = 0 AND M_社員.給与区分 = 0 THEN 0 "
	xSql = xSql & "                                  ELSE "
	End If
	xSql = xSql & "                                       CASE WHEN wk_月末人件費.月度終了日 IS NULL THEN SUM(E_人員配置F.人件費) + ISNULL(wk_日割人件費.日割人件費,0) "
	xSql = xSql & "                                            WHEN wk_月末人件費.月度終了日 IS NOT NULL THEN SUM(E_人員配置F.人件費) + ISNULL(wk_月末人件費.月末人件費,0) "
	xSql = xSql & "                                        END "
	If CStr(Session("wk_ComType")) = CON_TENPO Then
	xSql = xSql & "                              END "
	End If
	xSql = xSql & "                              AS 人件費 "
	xSql = xSql & "                           , SUM(E_人員配置F.労働時間) AS ｼﾌﾄ時間 "
	xSql = xSql & "                           , WK_合計ｼﾌﾄ.合計労働時間 "
	xSql = xSql & "                           , VM_勤怠基本勤務区分設定.種別 AS 勤務区分種別 "
	xSql = xSql & "                        FROM CTE_E_人員配置F AS E_人員配置F "
	'月末人件費
	xSql = xSql & "                        LEFT JOIN E_月給人件費F AS wk_月末人件費 WITH (NOLOCK)"
	xSql = xSql & "                          ON E_人員配置F.企業CD = wk_月末人件費.企業CD  "
	xSql = xSql & "                         AND E_人員配置F.社員CD = wk_月末人件費.社員CD  "
	xSql = xSql & "                         AND E_人員配置F.年月日 = wk_月末人件費.実績月末日 "
	'日割人件費
	xSql = xSql & "                        LEFT JOIN E_月給人件費F AS wk_日割人件費 WITH (NOLOCK)"
	xSql = xSql & "                          ON E_人員配置F.企業CD = wk_日割人件費.企業CD "
	xSql = xSql & "                         AND E_人員配置F.社員CD = wk_日割人件費.社員CD "
	xSql = xSql & "                         AND E_人員配置F.年月日 >= wk_日割人件費.月度開始日 "
	xSql = xSql & "                         AND E_人員配置F.年月日 <= wk_日割人件費.月度終了日 "
	'M_社員
	xSql = xSql & "                        LEFT JOIN M_社員 WITH (NOLOCK)"
	xSql = xSql & "                          ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "                         AND E_人員配置F.社員CD = M_社員.社員CD "
	'M_勤怠基本
	xSql = xSql & "                        LEFT JOIN VM_店舗別勤怠設定 WITH (NOLOCK)"
	xSql = xSql & "                          ON E_人員配置F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "                         AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & "                        LEFT JOIN VM_勤怠基本勤務区分設定 WITH (NOLOCK)"
	xSql = xSql & "                          ON E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "                         AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "                         AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	'社員・年月日ごとの合計労働時間
	xSql = xSql & "                        LEFT JOIN (SELECT 企業CD,社員CD,年月日,SUM(労働時間) AS 合計労働時間 "
	xSql = xSql & "                                     FROM CTE_E_人員配置F AS E_人員配置F "
	xSql = xSql & "                                    GROUP BY 企業CD,社員CD,年月日) AS WK_合計ｼﾌﾄ "
	xSql = xSql & "                          ON E_人員配置F.企業CD = WK_合計ｼﾌﾄ.企業CD "
	xSql = xSql & "                         AND E_人員配置F.社員CD = WK_合計ｼﾌﾄ.社員CD "
	xSql = xSql & "                         AND E_人員配置F.年月日 = WK_合計ｼﾌﾄ.年月日 "
	xSql = xSql & "                       GROUP BY E_人員配置F.企業CD "
	xSql = xSql & "                              , E_人員配置F.店舗CD "
	xSql = xSql & "                              , E_人員配置F.社員CD "
	xSql = xSql & "                              , E_人員配置F.年月日 "
	xSql = xSql & "                              , M_社員.給与区分 "
	xSql = xSql & "                              , VM_店舗別勤怠設定.人件費表示時給者 "
	xSql = xSql & "                              , VM_店舗別勤怠設定.人件費表示日給者 "
	xSql = xSql & "                              , VM_店舗別勤怠設定.人件費表示月給者 "
	xSql = xSql & "                              , wk_日割人件費.日割人件費 "
	xSql = xSql & "                              , wk_月末人件費.月末人件費 "
	xSql = xSql & "                              , wk_月末人件費.月度終了日 "
	xSql = xSql & "                              , WK_合計ｼﾌﾄ.合計労働時間 "
	xSql = xSql & "                              , VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "                    ) WK_E_人員配置F "
	xSql = xSql & "              GROUP BY 企業CD "
	xSql = xSql & "                     , 店舗CD "
	xSql = xSql & "                     , 年月日 "
	xSql = xSql & "            ) E_人員配置F "
	xSql = xSql & "    ON TEMP_店舗.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "   AND TEMP_店舗.店舗CD = E_人員配置F.店舗CD " 
	xSql = xSql & "   AND TEMP_期間.日付 = E_人員配置F.年月日 "
	'JOIN
	xSql = xSql & xJoinSql

	If cfExecSql(xSql) = False Then
		Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'ワークテーブル作成データの存在チェック
	xSql = "SELECT 企業CD "
	xSql = xSql & " FROM SVE_月間ｼﾌﾄ人件費率表 "
	xSql = xSql & " WHERE SESSIONID  = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND サーバー名 = '" & cfGetServerName & "'"

	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_DATA_NONE
			'該当データ無し時
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select


	afMakeWk = True

End Function
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　: Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  　　　　　: Rev 16.6.02 60進不具合対応 by 佐藤
'************************************************************************
Dim xCnt


	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	If CLng(apintDispMode) = 1 Then
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "   SVE_月間ｼﾌﾄ人件費率表.企業CDL "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業名称L "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.店舗CD "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.店舗名称 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業名称R "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.対象年月 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.年月日 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.売上予算 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.人件費 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ人数 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ時間 "
		'曜日文字色スタイル用クラス名を取得
		apstrSql = apstrSql & " , CASE WHEN M_祝祭日.年月日 IS NOT NULL "
		apstrSql = apstrSql & "        THEN 'colorHoliday' "
		apstrSql = apstrSql & "        ELSE 'colorWeekDay' + CONVERT(varchar, DATEPART(weekday, SVE_月間ｼﾌﾄ人件費率表.年月日)) "
		apstrSql = apstrSql & "    END AS 曜日文字色スタイル "

	Else
		apstrSql = ""
		apstrSql = apstrSql & "SELECT "
		apstrSql = apstrSql & "   SVE_月間ｼﾌﾄ人件費率表.SESSIONID "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.作成日時 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業CD "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業CDL "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業名称L "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.店舗CD "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.店舗名称 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.企業名称R "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.対象年月 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.年月日 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.売上予算 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.人件費 "
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ人数 "
		
		apstrSql = apstrSql & " , ROUND(SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ時間,2) as ｼﾌﾄ時間, "
        apstrSql = apstrSql & cfConvertDecimalToSexagesimalSql("SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ時間","ｼﾌﾄ時間60")
		apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.ｼﾌﾄ時間 as ｼﾌﾄ時間計算用 "

        '【曜日区分】0：平日、1：土曜、2：日曜・祝祭日
		apstrSQL = apstrSQL & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = SVE_月間ｼﾌﾄ人件費率表.[年月日])"
		apstrSQL = apstrSQL & "      THEN '2'"
		apstrSQL = apstrSQL & "      WHEN CAST(DATEPART(w, CAST(SVE_月間ｼﾌﾄ人件費率表.[年月日] AS DATETIME)) AS VARCHAR) = '1'"
		apstrSQL = apstrSQL & "      THEN '2'"
		apstrSQL = apstrSQL & "      WHEN CAST(DATEPART(w, CAST(SVE_月間ｼﾌﾄ人件費率表.[年月日] AS DATETIME)) AS VARCHAR) = '7'"
		apstrSQL = apstrSQL & "      THEN '1'"
		apstrSQL = apstrSQL & "      ELSE '0'"
		apstrSQL = apstrSQL & " END AS 曜日区分"

	End If
	'********  改ページ処理'
	apstrSql = apstrSql & " , RIGHT('00000000' + CONVERT(Varchar,SVE_月間ｼﾌﾄ人件費率表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVE_月間ｼﾌﾄ人件費率表.店舗CD), 4) AS 改ページキー "
	'********  閾値設定'
	apstrSql = apstrSql & " , CASE WHEN WK_閾値店舗設定.企業CD IS NOT NULL THEN WK_閾値店舗設定.総人件費率 "
	apstrSql = apstrSql & "        WHEN WK_閾値業態設定.企業CD IS NOT NULL THEN WK_閾値業態設定.総人件費率 "
	apstrSql = apstrSql & "        WHEN WK_閾値企業設定.企業CD IS NOT NULL THEN WK_閾値企業設定.総人件費率 "
	apstrSql = apstrSql & "        ELSE -1 "
	apstrSql = apstrSql & "   END AS 人件費率閾値 "

    apstrSql = apstrSql & " , SVE_月間ｼﾌﾄ人件費率表.時間表示方法 "

	'** FROM **
	apstrSql = apstrSql & "  FROM SVE_月間ｼﾌﾄ人件費率表 "
	'M_祝祭日マスタをJOIN
	apstrSql = apstrSql & "  LEFT JOIN M_祝祭日 "
	apstrSql = apstrSql & "    ON M_祝祭日.年月日 = SVE_月間ｼﾌﾄ人件費率表.年月日 "
	'閾値マスタをJOIN
	apstrSql = apstrSql & "  LEFT JOIN M_店舗 "
	apstrSql = apstrSql & "    ON SVE_月間ｼﾌﾄ人件費率表.企業CD = M_店舗.企業CD "
	apstrSql = apstrSql & "   AND SVE_月間ｼﾌﾄ人件費率表.店舗CD = M_店舗.店舗CD "
	apstrSql = apstrSql & "  LEFT JOIN M_業態 "
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_業態.企業CD "
	apstrSql = apstrSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	apstrSql = apstrSql & "  LEFT JOIN M_FL管理閾値設定 WK_閾値企業設定 "
	apstrSql = apstrSql & "    ON SVE_月間ｼﾌﾄ人件費率表.企業CD = WK_閾値企業設定.企業CD "
	apstrSql = apstrSql & "   AND WK_閾値企業設定.業態CD = 0 "
	apstrSql = apstrSql & "   AND WK_閾値企業設定.店舗CD = 0 "
	apstrSql = apstrSql & "  LEFT JOIN M_FL管理閾値設定 WK_閾値業態設定 "
	apstrSql = apstrSql & "    ON SVE_月間ｼﾌﾄ人件費率表.企業CD = WK_閾値業態設定.企業CD "
	apstrSql = apstrSql & "   AND WK_閾値業態設定.業態CD = M_業態.業態CD "
	apstrSql = apstrSql & "   AND WK_閾値業態設定.店舗CD = 0 "
	apstrSql = apstrSql & "  LEFT JOIN M_FL管理閾値設定 WK_閾値店舗設定 "
	apstrSql = apstrSql & "    ON SVE_月間ｼﾌﾄ人件費率表.企業CD = WK_閾値店舗設定.企業CD "
	apstrSql = apstrSql & "   AND WK_閾値店舗設定.業態CD = 0 "
	apstrSql = apstrSql & "   AND SVE_月間ｼﾌﾄ人件費率表.店舗CD = WK_閾値店舗設定.店舗CD "

	'** WHERE **
	apstrSql = apstrSql & " WHERE SVE_月間ｼﾌﾄ人件費率表.SESSIONID = '" & apstrSessionID & "' "
	apstrSql = apstrSql & "   AND SVE_月間ｼﾌﾄ人件費率表.作成日時 = '" & apstrSysDate & "' "
	apstrSql = apstrSql & "   AND SVE_月間ｼﾌﾄ人件費率表.サーバー名 = '" & cfGetServerName & "' "

	'------------------------------------------------------
	'明細HTML表示時は、店舗コードを条件に含める
	'------------------------------------------------------
	If (apintAddJyoken = "1") Then
		apstrSql = apstrSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,SVE_月間ｼﾌﾄ人件費率表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVE_月間ｼﾌﾄ人件費率表.店舗CD), 4)) = " & apstrSelectTenpoCd
	End If
	'** ORDER BY **
 	apstrSql = apstrSql & " ORDER BY CASE WHEN SVE_月間ｼﾌﾄ人件費率表.企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE SVE_月間ｼﾌﾄ人件費率表.企業CD END "
	apstrSql = apstrSql & "        , SVE_月間ｼﾌﾄ人件費率表.店舗CD "
	apstrSql = apstrSql & "        , SVE_月間ｼﾌﾄ人件費率表.年月日 "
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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　: Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	xobjSvf.pLayoutFileName = "ter090.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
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
		Call cfSrchWriteEndLog(false, apstrSysDate)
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
			SubPdfWin = window.open('../ter090/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　  : Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	afGetTenpoData = False

	'本部ログイン時以外は店舗セレクト非表示のため、データの取得を行わない
	If CLng(apintTenpoKbn) <> 1 Then
		'企業CD8桁0埋め + 店舗CD4桁0埋め
		apstrSelectTenpoCd = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)
		afGetTenpoData = True
		Exit Function
	End If

	'SQL作成
	xSql = "SELECT 店舗CD, 店舗名称,企業CD FROM SVE_月間ｼﾌﾄ人件費率表 "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND サーバー名 = '" & cfGetServerName & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD, 店舗名称 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoData,False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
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
	If CLng(apintFcKbn) = 1 Or CLng(apintFcKbn) = 2 Then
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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	'初期化
	afGetKigyoNm = False

	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xKigyoCd & " "

	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　: Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************	
Dim xSort
Dim xSelectIdx
Dim xVal
Dim xSelTitle
Dim xDispPDFTbl  'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
Dim xDispPDFAll  'PDF(全店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDF     'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
Dim xDispPDFTenpo'PDF(店舗ログイン用)ﾎﾞﾀﾝ表示切替

	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
	
	
	'次へ/前へボタン表示制御
	'初期化
	apblnBackBtn = "hidden"
	apblnNextBtn = "hidden"
	apblnBtnTable = "display:none;"	
	
	if (CLng(apintTenpoKbn) = 1 or (CLng(apintFcKbn) = 1) or (CLng(apintFcKbn) = 2)) then 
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
		apblnBtnTable = ""
	end if
	
	'セレクトボックスタイトルを設定
	xSelTitle = "店舗名"
		
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'本部ﾛｸﾞｲﾝ時または、対象が2店舗以上の場合、「全店舗」ﾎﾞﾀﾝを表示
	if CLng(apintTenpoKbn) = 1 then
	    if apintTenpoCnt > 0 then
		    xDispPDFAll = ""
	    end if
	end if

	if (apintTenpoCnt >= 0) then
		xDispPDF = ""
	end if
	
	'店舗ﾛｸﾞｲﾝ時はデータ出力ボタンのみ
	if (apintTenpoKbn = 0) then
		xDispPDFTenpo = ""
		xDispPDFAll = "display:none;"
		xDispPDF = "display:none;"
	end if
	
	
	if xDispPDFAll = "" or xDispPDF = "" or xDispPDFTenpo = "" then
		xDispPDFTbl = ""
	end if
	
%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  
  
<div id="divMeisai_jouken" style="width:625px;">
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
		<tr>
			<td width="60px">年月</td>
			<td width="350px">：&nbsp;&nbsp;<%=apstrReqDateY & "年" & apstrReqDateM & "月" %></td>
		</tr>
		<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		if (CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2) then %>
			<tr>
			    <%  if CLng(apintFcKbn) = 1 then %>
					<td>企業名(R)</td>
			    <%  else %>
					<td>企業名(E)</td>
			    <%  end if %>
			    
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  end if %>		  
	<%
	if (CLng(apintTenpoKbn) = 1  or (CLng(apintFcKbn) = 1) or (CLng(apintFcKbn) = 2)) then 
	%>
		<tr>
			<td>店舗名</td>
		    <td colspan="3">：&nbsp;
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
				<%	for xIdx = 0 to apintTenpoCnt
						if CLng(apintTenpoTani) = 4 Then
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
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & apstrTenpoCd, 4)%>">
	<%  end if %>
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
            <td style="<%=xDispPDF%>">
                <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
				onclick="asjOutPDFOnClick();" />
            </td>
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
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　: Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
Dim xJinkenhi_ritsu		'人件費率（日計）
Dim xSeisansei			'人時生産性（日計）
Dim xYosan				'売上予算（累計）
Dim xJinkenhi			'人件費（累計）
Dim xShifuto			'ｼﾌﾄ人数（累計）
Dim xShifuto_Time		'ｼﾌﾄ時間（累計）
Dim xJinkenhi_ritsu_r	'人件費率（累計）
Dim xSeisansei_r		'人時生産性（累計）
Dim xHirituFontClass	'人件費率のフォントクラス


%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
	
<!-- 明細部 -->
	<br>

	<div id="divMeisaiTable">
	
		<table width="950px" class="tbl_radius tbl_shadow tbl_center">
		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center" colspan="2"></td>
			<td class="cell_header cell_center" colspan="6">日&nbsp;&nbsp;&nbsp;&nbsp;計</td>
			<td class="cell_header cell_center" colspan="6">累&nbsp;&nbsp;&nbsp;&nbsp;計</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="40px" nowrap>日付</td>
			<td class="cell_header cell_center" width="40px" nowrap>曜日</td>
			<td class="cell_header cell_center" width="70px" nowrap>売上予算</td>
			<td class="cell_header cell_center" width="70px" nowrap>人件費</td>
			<td class="cell_header cell_center" width="70px"nowrap>人件費率</td>
			<td class="cell_header cell_center" width="70px" nowrap>ｼﾌﾄ人数</td>
			<td class="cell_header cell_center" width="70px" nowrap>ｼﾌﾄ時間</td>
			<td class="cell_header cell_center" width="80px" nowrap>人時売上高</td>
			<td class="cell_header cell_center" width="80px" nowrap>売上予算</td>
			<td class="cell_header cell_center" width="70px" nowrap>人件費</td>
			<td class="cell_header cell_center" width="70px" nowrap>人件費率</td>
			<td class="cell_header cell_center" width="70px" nowrap>ｼﾌﾄ人数</td>
			<td class="cell_header cell_center" width="70px" nowrap>ｼﾌﾄ時間</td>
			<td class="cell_header cell_center" width="80px" nowrap>人時売上高</td>
		</tr>
<% 

		
		xYosan = 0
		xJinkenhi = 0
		xShifuto = 0
		xShifuto_Time = 0

		for xIdx = 0 to ubound(apstrMeisaiData, 2)

		xJinkenhi_ritsu = 0
		xSeisansei = 0
		
		xJinkenhi_ritsu_r = 0
		xSeisansei_r = 0
		
		xYosan = xYosan + ccur(apstrMeisaiData(P_CON_COL_YOSAN, xIdx))
		xJinkenhi = xJinkenhi + ccur(apstrMeisaiData(P_CON_COL_JINKENHI, xIdx))
		xShifuto = xShifuto + clng(apstrMeisaiData(P_CON_COL_SHIFUTO_NINZU, xIdx))
		xShifuto_Time = xShifuto_Time + ccur(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx))
		
		'人件費率(日計)
		if (ccur(apstrMeisaiData(P_CON_COL_YOSAN, xIdx)) <> 0) then
			xJinkenhi_ritsu = cfRoundFormatNumber((ccur(apstrMeisaiData(P_CON_COL_JINKENHI, xIdx)) / ccur(apstrMeisaiData(P_CON_COL_YOSAN, xIdx)) * 100),2)
		else
			xJinkenhi_ritsu = ""
		end if
		
		'人時生産性(日計)
		if (ccur(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx)) <> 0) then
			xSeisansei = cfFormatCommaNumber(cfRoundFormatNumber(ccur(apstrMeisaiData(P_CON_COL_YOSAN, xIdx)) / ccur(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx)),0),0)
		else
			xSeisansei = ""
		end if
		
		'人件費率(累計)
		if (ccur(xYosan) <> 0) then
			xJinkenhi_ritsu_r = cfRoundFormatNumber((ccur(xJinkenhi) / ccur(xYosan) * 100),2)
		else
			xJinkenhi_ritsu_r = ""
		end if

		'人時生産性(累計)
		if (ccur(xShifuto_Time) <> 0) then
			xSeisansei_r = cfFormatCommaNumber(cfRoundFormatNumber(ccur(xYosan) / ccur(xShifuto_Time),0),0)
		else
			xSeisansei_r = ""
		end if		

 %>		
		
		<tr>
		<!-- 日計 -->
			<!-- 日付 -->
			<td class="cell_field cell_center <%= apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xIdx)%>"><%=CLng(right(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx),2))%></td>
			<!-- 曜日 -->
			<td class="cell_field cell_center <%= apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xIdx)%>"><%= WeekDayName(Weekday(apstrMeisaiData(P_CON_COL_NENGAPPI,xIdx)), True) %></td>
			<!-- 売上予算 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_YOSAN, xIdx),0)%></td>
			<!-- 人件費 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_JINKENHI, xIdx),0)%></td>
			<!-- 人件費率 -->
			<%xHirituFontClass = ""
			If CStr(apstrMeisaiData(P_CON_COL_SHIKIICHI, xIdx)) <> "-1" And CStr(xJinkenhi_ritsu) <> "" Then
				If CCur(apstrMeisaiData(P_CON_COL_SHIKIICHI, xIdx)) < CCur(xJinkenhi_ritsu) Then
					xHirituFontClass = "colorHoliday"
				End If
			End If%>
			<td class="cell_field cell_right <%=xHirituFontClass%>"><%=xJinkenhi_ritsu%></td>
			<!-- シフト人数 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_SHIFUTO_NINZU, xIdx),0)%></td>
			<!-- シフト時間 -->
			<td class="cell_field cell_right">
 			<%'時間表示対応
			If (Clng(apstrMeisaiData(P_CON_COL_JIKANHYOJI, xIdx)) = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx),2)%>
            <%
            Else
            '60進表示%>
               <%=cfConvertDecimalToSexagesimal(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx))%>
			<%
            End If
            %>
            </td>

			<!-- 人時生産性 -->
			<td class="cell_field cell_right"><%=xSeisansei%></td>
		<!-- 累計 -->
			<!-- 売上予算 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(xYosan,0)%></td>
			<!-- 人件費 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(xJinkenhi,0)%></td>
			<!-- 人件費率 -->
			<%xHirituFontClass = ""
			If CStr(apstrMeisaiData(P_CON_COL_SHIKIICHI, xIdx)) <> "-1" And CStr(xJinkenhi_ritsu_r) <> "" Then
				If CCur(apstrMeisaiData(P_CON_COL_SHIKIICHI, xIdx)) < CCur(xJinkenhi_ritsu_r) Then
					xHirituFontClass = "colorHoliday"
				End If
			End If%>
			<td class="cell_field cell_right <%=xHirituFontClass%>"><%=xJinkenhi_ritsu_r%></td>
			<!-- シフト人数 -->
			<td class="cell_field cell_right"><%=cfFormatCommaNumber(xShifuto,0)%></td>
			<!-- シフト時間 -->
			<td class="cell_field cell_right">
 			<% '時間表示対応
			If (Clng(apstrMeisaiData(P_CON_COL_JIKANHYOJI, xIdx)) = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <%=cfRoundFormatNumber(xShifuto_Time,2)%>
            <%
            Else
            '60進表示%>
               <%=cfConvertDecimalToSexagesimal(xShifuto_Time)%>
			<%
            End If
            %>                
            
            </td>
			<!-- 人時生産性 -->
			<td class="cell_field cell_right"><%=xSeisansei_r%></td>
		</tr>
			
<%  next %> 

		</table>
	</div>
</form>

<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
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

	if CLng(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center">
            <span style="color: red; font-weight: bold;"><% = xMsg %></span>
		</td></tr>
	</table>
  </form>

<%	

end sub
%>
