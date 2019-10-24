<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      : Rev 12.5.14 新規作成 by 小川
'*  　　　　　　    : Rev 14.11.19 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->		<% '共通SQL定義ファイル %>
<!--#INCLUDE FILE="../../common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
Response.Buffer = TRUE 
'************************************************************************
' ■変数宣言
'************************************************************************
Dim apstrPgID				'TER180;通常 TER181;FCｼﾞｰ
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能)

'画面入力値
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)
Dim apstrReqSelChikuCd		'選択地区CD
Dim apstrReqSelGyotaiCd		'選択業態CD

Dim apstrReqDateY		    '選択対象年
Dim apstrReqDateM		    '選択対象月
Dim apstrReqDateD		    '選択対象日
Dim apstrReqDateFromY		'選択対象年(From)
Dim apstrReqDateFromM		'選択対象月(From)
Dim apstrReqDateFromD		'選択対象日(From)
Dim apstrReqDateToY 		'選択対象年(To)
Dim apstrReqDateToM	    	'選択対象月(To)
Dim apstrReqDateToD		    '選択対象日(To)

Dim apstrReqKikanType		'対象期間タイプ
Dim apstrReqOutputType		'出力区分タイプ

Dim apstrMeisaiData()       '明細表示用取得データ
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL
Dim apintAnalyzeItem	    '分析金額(M_売上基本より取得)
Dim apstrDispKigyoNm		'表示企業名(ジーログイン時)

Const P_CON_COL_KIGYOCD = 0				  '企業CD
Const P_CON_COL_TENPOCD = 1				  '店舗CD
Const P_CON_COL_TENPONM = 2				  '店舗名称
Const P_CON_COL_OUTPUTNM = 3		      '出力区分CD(地区CD or 業態CD)
Const P_CON_COL_OUTPUTCD = 4		      '出力区分名称(地区名 or 業態名)
Const P_CON_COL_URIAGE_KINGAKU = 5		  '売上金額
Const P_CON_COL_KINGAKU = 6		   	      '金額
Const P_CON_COL_KENSAKU = 7		   	      'F/L管理表検索
Const P_CON_COL_SENI = 8				  'シフト入力遷移回数
Const P_CON_COL_MODORI = 9		    	  'F/L管理表戻り回数
Const P_CON_COL_SAIKEISAN = 10	    	  '再計算回数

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
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************

	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID    = Session.SessionID
	apstrSysDate      = cfSetDatetime()
	apstrSvrUserId	  = Session("LogonId")			            'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd	  = Trim(CStr(Session("wk_BrcCD")))		    '店舗CD
	apintFcKbn        = Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能)
	apstrPgID		  = Trim(CStr(SESSION("PROCID")))			'ﾌﾟﾛｸﾞﾗﾑID

	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apstrReqSelKigyoCd  = CStr(Request("selKigyoList"))	        '選択企業CD
	apstrReqSelTenpoCd  = CStr(Request("selTenpoList"))	        '選択店舗CD
	apstrReqSelChikuCd  = CStr(Request("selChikuList"))			'選択地区CD
	apstrReqSelGyotaiCd  = CStr(Request("selGyotaiList"))		'選択業態CD
	apstrReqKikanType   = Request("rdoKikan_Type")              '対象期間タイプ
	apstrReqOutputType  = Request("rdoOutput_Type")             '出力区分タイプ
	
	'対象期間
	if apstrReqKikanType = 0 then
	    apstrReqDateY       = Request("Taisho_Year")
	    apstrReqDateM       = Request("Taisho_Month")
	    apstrReqDateD       = Request("Taisho_Day")
	else
	    apstrReqDateFromY   = Request("Taisho_YearFrom")
	    apstrReqDateFromM   = Request("Taisho_MonthFrom")
	    apstrReqDateFromD   = Request("Taisho_DayFrom")
	    apstrReqDateToY     = Request("Taisho_YearTo")
	    apstrReqDateToM     = Request("Taisho_MonthTo")
	    apstrReqDateToD     = Request("Taisho_DayTo")
	end if
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'分析金額を取得する
	if afGetBunsekiKingaku() = false then
	    exit sub
	end if
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	
	'----------------------------------------------
	'　結果表示処理
	'----------------------------------------------	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub
		
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSysDate)
	end if
		
	'明細作成
	Call asMakeMeisaiHTML
		
end sub
%>

<%
function afGetBunsekiKingaku()
'************************************************************************
'*  関数名　　: afGetBunsekiKingaku() 
'*  機能概要　: M_売上基本から分析金額取得
'*  引数　　　: なし
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'取得件数
Dim xArr()		'取得データ配列

	'初期化
    afGetBunsekiKingaku = False
    apintAnalyzeItem = 0
    
    '■□ M_売上基本取得 □■
    xSql = "SELECT DISTINCT 分析金額 FROM M_売上基本"
    xSql = xSql & " WHERE 企業CD = " & apstrReqSelKigyoCd
    
	Select Case cfMkArraySearchData(xSql,xCnt,xArr,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetBunsekiKingaku(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
			'データ取得成功 ⇒ 取得項目をセット	
			apintAnalyzeItem = xArr(0,0)
		Case SQL_DATA_NONE
		    'データなし ⇒ 1をセット
		    apintAnalyzeItem = 1
	End Select
	    
    afGetBunsekiKingaku = True
	
end function
%>
<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xCnt
Dim xField
Dim xColNm_UriageJ
Dim xTaishoFrom
Dim xTaishoTo
    
    
    '分析金額項目により、取得対象カラム名を設定(売上実績)
	Select Case CStr(apintAnalyzeItem)
		Case "0" '総売上(税込)
			xColNm_UriageJ = "A_日別売上F.総売上 + A_日別売上F.消費税"
		Case "1" '総売上(税抜)
			xColNm_UriageJ = "A_日別売上F.総売上"
		Case "2" '純売上(税込)
			xColNm_UriageJ = "A_日別売上F.純売上 + A_日別売上F.消費税"
		Case "3" '純売上(税抜)
			xColNm_UriageJ = "A_日別売上F.純売上"
	End Select
	
	'企業CD設定値
    '本部ﾛｸﾞｲﾝの場合
	if apintFcKbn = 0 then
	    apstrReqSelKigyoCd = aplngLogonKigyoCd
	else
	    'ｼﾞｰﾛｸﾞｲﾝの場合
	    if apstrReqSelKigyoCd = "" then
	        apstrReqSelKigyoCd = 0
	    end if
	end if
	
	'店舗CD設定値
	if apstrReqSelTenpoCd = "" then
		apstrReqSelTenpoCd = 0
	end If
	
	
	'対象期間設定
	'対象期間が「単日指定」の場合
	if apstrReqKikanType = 0 then
        xTaishoFrom = apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD
        xTaishoTo   = apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD
    else
    '対象期間が「範囲指定」の場合
        xTaishoFrom = apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD
        xTaishoTo   = apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD
    end if
	
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT "
    apstrSQL = apstrSQL & "  M_店舗.企業CD,"
    apstrSQL = apstrSQL & "  M_店舗.店舗CD,"
    apstrSQL = apstrSQL & "  M_店舗.店舗名称 AS 店舗名称,"
    '=== 出力区分により取得する名称を区別 =====
    Select Case apstrReqOutputType
        Case 0  '地区別
            apstrSQL = apstrSQL & "  地区TBL.地区CD,"
            apstrSQL = apstrSQL & "  地区TBL.地区名称 AS 地区名称,"
        Case 1  '業態別
            apstrSQL = apstrSQL & "  業態TBL.業態CD,"
            apstrSQL = apstrSQL & "  業態TBL.業態名称 AS 業態名称,"
        Case 2  '店舗別
            apstrSQL = apstrSQL & "  0 AS ダミー1,"
            apstrSQL = apstrSQL & "  0 AS ダミー2,"
    End Select
    
    apstrSQL = apstrSQL & "  ISNULL(日別売上TBL.総売上 ,0) AS 総売上,"
    apstrSQL = apstrSQL & "  ISNULL(日別予算TBL.金額 ,0) AS 金額,"
    apstrSQL = apstrSQL & "  ISNULL(操作項目0TBL.FL管理表検索,0) AS FL管理表検索,"
    apstrSQL = apstrSQL & "  ISNULL(操作項目1TBL.ｼﾌﾄ入力遷移回数,0) AS ｼﾌﾄ入力遷移回数,"
    apstrSQL = apstrSQL & "  ISNULL(操作項目2TBL.FL管理表戻り回数,0) AS FL管理表戻り回数,"
    apstrSQL = apstrSQL & "  ISNULL(操作項目3TBL.再計算回数,0) AS 再計算回数 "
    apstrSQL = apstrSQL & "FROM M_店舗 "
    apstrSQL = apstrSQL & "  INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "  ) WK_選択店舗"
    apstrSQL = apstrSQL & "  ON  M_店舗.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "  AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
    
    '■総売上を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT A_日別売上F.企業CD, "
    apstrSQL = apstrSQL & "          A_日別売上F.店舗CD, "
    apstrSQL = apstrSQL & "          SUM(" & xColNm_UriageJ & ") AS 総売上 "
    apstrSQL = apstrSQL & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上F", xTaishoFrom, xTaishoTo,  apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrReqSelKigyoCd, apstrReqSelTenpoCd, "", false)
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = A_日別売上F.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = A_日別売上F.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  A_日別売上F.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND A_日別売上F.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE A_日別売上F.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上F.売上日,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上F.売上日,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上F.売上日,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "   GROUP BY A_日別売上F.企業CD,A_日別売上F.店舗CD"
    apstrSQL = apstrSQL & " ) 日別売上TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 日別売上TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 日別売上TBL.店舗CD "
    
    '■金額を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT A_日別売上予算F.企業CD, "
    apstrSQL = apstrSQL & "          A_日別売上予算F.店舗CD, "
    apstrSQL = apstrSQL & "          SUM(金額) AS 金額 "
    apstrSQL = apstrSQL & "   FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", xTaishoFrom, xTaishoTo, apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrReqSelKigyoCd, apstrReqSelTenpoCd, "", false)
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = A_日別売上予算F.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = A_日別売上予算F.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  A_日別売上予算F.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND A_日別売上予算F.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE A_日別売上予算F.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上予算F.売上日,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上予算F.売上日,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(A_日別売上予算F.売上日,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "   GROUP BY A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD"
    apstrSQL = apstrSQL & " ) 日別予算TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 日別予算TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 日別予算TBL.店舗CD "
    
    '■FL管理表検索を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT L_FL管理操作履歴.企業CD, "
    apstrSQL = apstrSQL & "          L_FL管理操作履歴.店舗CD, "
    apstrSQL = apstrSQL & "          COUNT(L_FL管理操作履歴.企業CD) AS FL管理表検索 "
    apstrSQL = apstrSQL & "   FROM L_FL管理操作履歴"
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = L_FL管理操作履歴.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = L_FL管理操作履歴.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  L_FL管理操作履歴.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE L_FL管理操作履歴.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.操作区分 = 0"
    apstrSQL = apstrSQL & "   GROUP BY L_FL管理操作履歴.企業CD,L_FL管理操作履歴.店舗CD"
    apstrSQL = apstrSQL & " )  操作項目0TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 操作項目0TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 操作項目0TBL.店舗CD "
    
    '■ｼﾌﾄ入力遷移回数を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT L_FL管理操作履歴.企業CD, "
    apstrSQL = apstrSQL & "          L_FL管理操作履歴.店舗CD, "
    apstrSQL = apstrSQL & "          COUNT(L_FL管理操作履歴.企業CD) AS ｼﾌﾄ入力遷移回数 "
    apstrSQL = apstrSQL & "   FROM   L_FL管理操作履歴"
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = L_FL管理操作履歴.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = L_FL管理操作履歴.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  L_FL管理操作履歴.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE L_FL管理操作履歴.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.操作区分 = 1"
    apstrSQL = apstrSQL & "   GROUP BY L_FL管理操作履歴.企業CD,L_FL管理操作履歴.店舗CD"
    apstrSQL = apstrSQL & " )  操作項目1TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 操作項目1TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 操作項目1TBL.店舗CD "
    
    '■FL管理表戻り回数を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT L_FL管理操作履歴.企業CD, "
    apstrSQL = apstrSQL & "          L_FL管理操作履歴.店舗CD, "
    apstrSQL = apstrSQL & "          COUNT(L_FL管理操作履歴.企業CD) AS FL管理表戻り回数 "
    apstrSQL = apstrSQL & "   FROM   L_FL管理操作履歴"
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = L_FL管理操作履歴.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = L_FL管理操作履歴.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  L_FL管理操作履歴.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE L_FL管理操作履歴.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.操作区分 = 2"
    apstrSQL = apstrSQL & "   GROUP BY L_FL管理操作履歴.企業CD,L_FL管理操作履歴.店舗CD"
    apstrSQL = apstrSQL & " )  操作項目2TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 操作項目2TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 操作項目2TBL.店舗CD "
    
    '■再計算回数を取得
    apstrSQL = apstrSQL & " LEFT JOIN ( "
    apstrSQL = apstrSQL & "   SELECT L_FL管理操作履歴.企業CD, "
    apstrSQL = apstrSQL & "          L_FL管理操作履歴.店舗CD, "
    apstrSQL = apstrSQL & "          COUNT(L_FL管理操作履歴.企業CD) AS 再計算回数 "
    apstrSQL = apstrSQL & "   FROM   L_FL管理操作履歴"
    apstrSQL = apstrSQL & "     INNER JOIN M_店舗 ON M_店舗.企業CD = L_FL管理操作履歴.企業CD "
    apstrSQL = apstrSQL & "                      AND M_店舗.店舗CD = L_FL管理操作履歴.店舗CD "
    apstrSQL = apstrSQL & "     INNER JOIN ( "
    apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrSysDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
    apstrSQL = apstrSQL & "     ) WK_選択店舗"
    apstrSQL = apstrSQL & "     ON  L_FL管理操作履歴.企業CD = WK_選択店舗.企業CD "
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.店舗CD = WK_選択店舗.店舗CD"
    apstrSQL = apstrSQL & "   WHERE L_FL管理操作履歴.企業CD = " & apstrReqSelKigyoCd
    '=== 日付範囲の区分により取得する対象期間を区別 =====
    if apstrReqKikanType = 0 then
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) = '" & apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD & "'"
    else
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) >= '" & apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD & "'"
        apstrSQL = apstrSQL & "     AND SUBSTRING(L_FL管理操作履歴.操作日時,1,10) <= '" & apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD & "'"
    end if
    apstrSQL = apstrSQL & "     AND L_FL管理操作履歴.操作区分 = 3"
    apstrSQL = apstrSQL & "   GROUP BY L_FL管理操作履歴.企業CD,L_FL管理操作履歴.店舗CD"
    apstrSQL = apstrSQL & " )  操作項目3TBL"
    apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 操作項目3TBL.企業CD "
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = 操作項目3TBL.店舗CD "
    
    '■出力区分毎に名称を取得
    Select Case apstrReqOutputType
        Case 0  '地区別
            apstrSQL = apstrSQL & " LEFT JOIN ("
            apstrSQL = apstrSQL & "     SELECT 企業CD,地区CD,地区名称"
            apstrSQL = apstrSQL & "     FROM M_地区"
            apstrSQL = apstrSQL & "     WHERE 企業CD = " & apstrReqSelKigyoCd
            apstrSQL = apstrSQL & " ) 地区TBL"
            apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 地区TBL.企業CD"
            apstrSQL = apstrSQL & " AND M_店舗.地区CD = 地区TBL.地区CD "
        Case 1  '業態別
            apstrSQL = apstrSQL & " LEFT JOIN ("
            apstrSQL = apstrSQL & "     SELECT 企業CD,業態CD,業態名称"
            apstrSQL = apstrSQL & "     FROM M_業態"
            apstrSQL = apstrSQL & "     WHERE 企業CD = " & apstrReqSelKigyoCd
            apstrSQL = apstrSQL & " ) 業態TBL"
            apstrSQL = apstrSQL & " ON  M_店舗.企業CD = 業態TBL.企業CD"
            apstrSQL = apstrSQL & " AND M_店舗.業態CD = 業態TBL.業態CD "
    End Select
    
    '■WHERE句
    apstrSQL = apstrSQL & "WHERE M_店舗.企業CD = " & apstrReqSelKigyoCd
    '=== 出力区分毎に区別 =====
    Select Case apstrReqOutputType
        Case 0  '地区別
            if apstrReqSelChikuCd <> 0 then
   				apstrSQL = apstrSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区TBL.地区CD),4)) IN (" & apstrReqSelChikuCd & ")"
            else
                'FCｼﾞｰﾛｸﾞｲﾝで、地区選択なしの場合
                'ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業として設定されている店舗の地区CDのみを検索条件とする
                if (cint(apintFcKbn) = 1) then
                    apstrSQL = apstrSQL & " AND   M_店舗.地区CD IN ( "
                    apstrSQL = apstrSQL & " SELECT DISTINCT 地区CD FROM M_店舗 "
                    apstrSQL = apstrSQL & " WHERE  企業CD = " & apstrReqSelKigyoCd
                    apstrSQL = apstrSQL & " AND    FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd & ") "
                end if
            end if
		Case 1  '業態別
		    if apstrReqSelGyotaiCd <> 0 then
		        apstrSQL = apstrSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,業態TBL.業態CD),4)) IN (" & apstrReqSelGyotaiCd & ")"
            else
                'FCｼﾞｰﾛｸﾞｲﾝで、業態選択なしの場合
                'ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業として設定されている店舗の業態CDのみを検索条件とする
                if (cint(apintFcKbn) = 1) then
                    apstrSQL = apstrSQL & " AND   M_店舗.業態CD IN ( "
                    apstrSQL = apstrSQL & " SELECT DISTINCT 業態CD FROM M_店舗 "
                    apstrSQL = apstrSQL & " WHERE  企業CD = " & apstrReqSelKigyoCd
                    apstrSQL = apstrSQL & " AND    FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd & ") "
                end if			
			end if
	End Select
	
	'■ORDER句
    apstrSQL = apstrSQL & "ORDER BY  M_店舗.企業CD,"
    '=== 出力区分毎に区別 =====
    Select Case apstrReqOutputType
        Case 0  '地区別
            apstrSQL = apstrSQL & "  地区TBL.地区CD,"
		Case 1  '業態別
			apstrSQL = apstrSQL & "  業態TBL.業態CD,"
	End Select
	apstrSQL = apstrSQL & "          M_店舗.店舗CD"
	
    '■SQL実行
    Select Case cfMkArraySearchData(apstrSQL, xCnt, apstrMeisaiData, False)
    Case SQL_DATA_NONE
    'データ無し処理
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case SQL_NG
    'Dbエラー時処理
        Call asErrorHTML(SQL_NG)
        Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select
    
    afCreateSQL = True
End function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************	
Dim xKikanStrFrom
Dim xKikanStrTo

	'対象年月日文言生成
	If apstrReqKikanType = 0 Then
        xKikanStrFrom = apstrReqDateY & "年" & apstrReqDateM & "月" &  apstrReqDateD & "日" & _
						"(" & weekdayname(CInt(weekday(apstrReqDateY & "/" & apstrReqDateM & "/" & apstrReqDateD)),True) & ")"
    Else
		'対象期間が「範囲指定」の場合
        xKikanStrFrom = apstrReqDateFromY & "年" & apstrReqDateFromM & "月" &  apstrReqDateFromD & "日" & _
						"(" & weekdayname(CInt(weekday(apstrReqDateFromY & "/" & apstrReqDateFromM & "/" & apstrReqDateFromD)),True) & ")"
        
        xKikanStrTo = apstrReqDateToY & "年" & apstrReqDateToM & "月" &  apstrReqDateToD & "日" & _
						"(" & weekdayname(CInt(weekday(apstrReqDateToY & "/" & apstrReqDateToM & "/" & apstrReqDateToD)),True) & ")"
    End If

	'企業名称取得
	Call asGetKigyoName(apstrReqSelKigyoCd)	
%>
<br>
<!-- 検索条件表示部 -->
  <div style="width:730px;">
	<div class="divKensakuFrame">
	<table>
	<colgroup>
	    <col width="60px">
	    <col width="350px">
	</colgroup>
		<tr>
			<td>対象期間</td>
			<% if apstrReqKikanType = 0 then %>
			    <td>：&nbsp;&nbsp;<%=xKikanStrFrom%></td>
			<% else %>
			    <td>：&nbsp;&nbsp;<%=xKikanStrFrom & " ～ " & xKikanStrTo%></td>
			<% end if %>
		</tr>
		<%  'FCｼﾞｰ時、企業名を表示する
		if (cint(apintFcKbn) = 1) then %>
			<tr>
				<td>企業名(R)</td>
			    <td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
			</tr>
	<%  end if %>
	</table>
	</div>
</div>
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
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xIdx
Dim xTasseiritu          '達成率
Dim xOutputName          'タイトル（地区名称 or 業態名称）
Dim xBkOutputName        'BKタイトル
Dim xCellClass           '明細スタイルクラス
%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
<!-- 明細部 -->
	<br>

	<div id="divMeisaiTable">
	
		<table width="910px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="60px" />
			<col width="150px" />
			<col width="110px" />
			<col width="110px" />
			<col width="120px" />
			<col width="120px" />
			<col width="120px" />
			<col width="120px" />
		</colgroup>

		<tr>
		    <td class="cell_header cell_center" nowrap>店舗CD</td>
			<td class="cell_header cell_center" nowrap>店舗名</td>
			<td class="cell_header cell_center" nowrap>売上金額</td>
			<td class="cell_header cell_center" nowrap>達成率</td>
			<td class="cell_header cell_center" nowrap>F/L管理表検索</td>
			<td class="cell_header cell_center" nowrap>シフト入力遷移回数</td>
			<td class="cell_header cell_center" nowrap>F/L管理表戻り回数</td>
			<td class="cell_header cell_center" nowrap>再計算回数</td>
		</tr>
<%
		'初期値設定
		xIdx = 0
		
		'タイトル設定
		if (apstrReqOutputType = 0) or (apstrReqOutputType = 1) then
			xBkOutputName = apstrMeisaiData(P_CON_COL_OUTPUTCD, 0)
		end if
		
		
		for xIdx = 0 to ubound(apstrMeisaiData, 2)
			
			'初期化
			xTasseiritu = 0
			
			'タイトル
			if (apstrReqOutputType = 0) or (apstrReqOutputType = 1) then
				xOutputName = apstrMeisaiData(P_CON_COL_OUTPUTCD, xIdx)
				
				if (xIdx = 0) or (xBkOutputName <> xOutputName) then
%>
					<tr>
						<!-- タイトル -->
						<td class="cell_field cell_left" colspan="8"><%=xOutputName%></td>
					</tr>
<%
				end if
			end if
			
			'明細の背景色設定
            xCellClass = "cell_field_odd"
            
            If (xIdx - 1) mod 2 = 0 Then
                '偶数行は背景色を変更
                xCellClass = "cell_field_even"
            End If
			
			'達成率
			xTasseiritu = "0.00"
			if (ccur(apstrMeisaiData(P_CON_COL_URIAGE_KINGAKU, xIdx)) <> 0) and (ccur(apstrMeisaiData(P_CON_COL_KINGAKU, xIdx)) <> 0) then
				xTasseiritu = (ccur(apstrMeisaiData(P_CON_COL_URIAGE_KINGAKU, xIdx)) / ccur(apstrMeisaiData(P_CON_COL_KINGAKU, xIdx)) * 100)
				xTasseiritu = cfRoundFormatNumber(xTasseiritu, 2)
			end if
		
 %>
			<tr>
				<!-- 店舗CD -->
				<td class="cell_right <%=xCellClass%>"><%=apstrMeisaiData(P_CON_COL_TENPOCD, xIdx)%></td>
				<!-- 店舗名 -->
				<td class="cell_left <%=xCellClass%>"><%=apstrMeisaiData(P_CON_COL_TENPONM, xIdx)%></td>
				<!-- 売上金額 -->
				<td class="cell_right <%=xCellClass%>"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_URIAGE_KINGAKU, xIdx))%></td>
				<!-- 達成率 -->
				<td class="cell_right <%=xCellClass%>"><%=xTasseiritu%> %</td>
				<!-- F/L管理表検索 -->
				<td class="cell_right <%=xCellClass%>"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_KENSAKU, xIdx))%></td>
				<!-- シフト入力遷移回数 -->
				<td class="cell_right <%=xCellClass%>"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SENI, xIdx))%></td>
				<!-- F/L管理表戻り回数 -->
				<td class="cell_right <%=xCellClass%>"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_MODORI, xIdx))%></td>
				<!-- 再計算回数 -->
				<td class="cell_right <%=xCellClass%>"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SAIKEISAN, xIdx))%></td>
			</tr>
<%
			'タイトル
			if (apstrReqOutputType = 0) or (apstrReqOutputType = 1) then
				xBkOutputName = apstrMeisaiData(P_CON_COL_OUTPUTCD, xIdx)
			end if
			
        next %> 

		</table>
	</div>
</form>

<%
end sub
%>

<%
function asGetKigyoName(xKigyoCd)
'************************************************************************
'*  関数名　　: asGetKigyoName() 
'*  版数　　　: 001
'*  機能概要　: M_企業から対象の企業名称を取得
'*  引数　　　: xKigyoCd : 企業CD
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xSql		'SQL文字列

	'初期化
    asGetKigyoName = False
    apstrDispKigyoNm = ""
    
    '■□ M_企業 □■
    xSql = "SELECT 企業略称 FROM M_企業"
    xSql = xSql & " WHERE 企業CD = " & xKigyoCd
    
    Select Case cfGetSearchData(xSql,apstrDispKigyoNm,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetInitHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			exit function
		Case SQL_SUCCESS
	End Select
	    
    asGetKigyoName = True
	
end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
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
%>
<!-- HTML作成 -->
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