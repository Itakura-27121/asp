<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　		: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　		: Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'*  　　　　　		: Rev 15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*                  : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 21.8.20  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************

%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->


<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%

'ページ遷移時Wk抽出条件
Dim apstrSelectSysDate      'Wk作成日時

Dim apstrPgID				'TER070;通常 TER071;FCｼﾞｰ TER072;FCｻﾞｰ TER073;SVR

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
'-----GER070-----
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrServerName				'ｻｰﾊﾞｰ名
Dim agstrSyainCd				'社員CD
Dim aglngKigyoCd				'引継企業CD
Dim agstrNengetu				'引継年月
Dim agstrNengetuTo				'引継年月To
Dim agstrNengetuFrom			'引継年月From
Dim aglngTenpoCd				'引継店舗CD
Dim agstrAllTenpoData			'全店舗ﾃﾞｰﾀ
Dim aglngSelKigyoCd				'選択企業CD(070:aglngKigyoCd, 071: 0or選択企業, 072:0or選択企業, 073:0)
Dim xKigyoCd					'選択企業CD(企業選択なし(0)時の企業CD カンマ区切り)

Dim agintSearch					'検索条件		0:日別、1:従業員別
Dim agintJugyoinKbn				'従業員区分		0:社員、1:PA、2:全員
Dim agstrYoteiJikan             '申請/予定表示	0:非表示、1:表示
Dim agintDispKbn				'従業員表示区分	0:シフト入力済み従業員(出勤者のみ)、1:シフト入力済み従業員、2:全従業員

dim agstrSyainNm				'社員名称
dim agintStartTime				'企業開始時間
dim agintHasuFlg				'0:切上,1:切捨,2:四捨五入
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ
dim agInsData()                 'ワークテーブル登録用データ◆◆◆
'-----GER070-----

'-----追加分-----
Dim apstrKitenbi					'基点日
Dim apstrTenpobetsuData()			'店舗別勤怠設定取得データ
Dim aglngTenpobetsuCnt				'検索データ総数

Const P_CON_COL_KIGYOCD = 0			'企業CD
Const P_CON_COL_TENPOCD = 1			'店舗CD
Const P_CON_COL_KAISHIJIKAN = 2		'開始時間
Const P_CON_COL_BUNSEKIJIKAN = 3	'分析時間単位
Const P_CON_COL_KINGAKUHASU = 4		'金額計算端数


Dim apstrSql						'明細取得用SQL

Dim aplngNaibuSyainCd               '内部用社員CD

'-----追加分-----

Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	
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
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'*            : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aglngKigyoCd		= CLng(Trim(CStr(Session("Wk_ComCd"))))
	agstrSessionID      = Session.SessionID
    agstrServerName     = cfGetServerName()
	agstrSystemDate     = cfSetDatetime()
	apstrSvrUserId		= Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))		'店舗CD


	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn		= Request("tenpoKbn")					'店舗区分
	apintFcKbn			= Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID			= Trim(CStr(SESSION("PROCID")))
	
	aglngSelKigyoCd		= CStr(Request("selKigyoList"))		'選択企業CD
	aglngTenpoCd		= CStr(Request("selTenpoList"))		'選択店舗CD
	
	agstrSyainCd		= request("txtJyugyoin")			'従業員CD
	
	'対象期間
	agstrNengetuFrom	= Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
	agstrNengetuTo		= Request("YearT") & "/" & Request("MonthT") & "/" & Request("DayT")
	
	agintSearch = CLng(request("rdoSearch"))				'検索条件
	agintJugyoinKbn = CLng(request("rdoJugyoin"))			'従業員区分	
	agstrYoteiJikan = request("rdoShinseiYotei")			'申請/予定表示	
	agintDispKbn = request("rdoDispKbn")					'従業員表示区分
	apstrKitenbi = request("Kitenbi")						'基点日

	'データ取得時アクセスログの出力
    Call csWriteAccessLog("シフト表")

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	

	'■入力チェック(店舗と社員関連)■
    If CStr(agstrSyainCd) <> "" Then
    	aplngNaibuSyainCd = 0 
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aglngSelKigyoCd, agstrSyainCd, aplngNaibuSyainCd) Then 
        	Call asErrorHTML(99)
        	Exit Sub 
        End if
        '内部用社員CD取得できなかった場合のチェック
        if clng(aplngNaibuSyainCd) = 0 then
        	Call asErrorHTML(1)
        	Exit Sub
        end if
    End If

	if not afChkSyain then	
		exit sub
	end if 

%>
<html>

<body>
<script language="javascript">
<!--
	$("#idJyugyoinName").text('<%= agstrSyainNm %>');
//-->
</script>
</body>
</html>

<%	
		
	'■レポート表示■
	select case agintSearch
	'従業員別
	case 1		
		if Not (asOpenRptSyain) then exit sub
	'日別
	case 0	
		if Not (asOpenRptDay) then exit sub
	end select
	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub
	
	'【2：帳票表示】
	if Not(afOpenReportHTML) then exit sub
	
    'データ取得成功時アクセスログの出力
	Call csWriteAccessLogSuccess("シフト表")

end sub
%>
<%
function afChkSyain()
'************************************************************************
'*  関数名　　: afChkSyain() 
'*  版数　　　: 001
'*  機能概要　: 社員・店舗関連ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'************************************************************************
	
	afChkSyain = false
	agstrSyainNm = ""
	
	Dim xKigyoTenpoTbl
	Dim xKigyoLoop
	Dim xIndex
	
	xKigyoCd=""
	xKigyoLoop = 0
	
	
	'全店舗を取得してセットする
	apstrSql = cfGetSelectedTenpoSubQuery(apintFcKbn, aglngKigyoCd, apstrSvrUserId, 9, apstrKitenbi, aglngSelKigyoCd, aglngTenpoCd)
	
	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(1)
		exit function
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "afChkSyain(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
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
	
	'ｼﾞｰ・ｻﾞｰ・SVRログイン時
	if aglngSelKigyoCd = 0 Then
	'企業指定なし
	
		xKigyoTenpoTbl = split(replace(agstrAllTenpoData,"'",""),",")
		
		for xIndex = 0 to ubound(xKigyoTenpoTbl)
			if clng(xKigyoLoop) <> clng(left(Trim(xKigyoTenpoTbl(xIndex)),8)) then
				if (xIndex <> 0) then
					xKigyoCd = xKigyoCd & ","
				end if
			
				xKigyoCd = xKigyoCd & clng(left(Trim(xKigyoTenpoTbl(xIndex)),8))
				xKigyoLoop = clng(left(Trim(xKigyoTenpoTbl(xIndex)),8))
			end if
		next
	
	end if
	
	
	'★社員名取得★
	if aglngTenpoCd = "0" or agstrSyainCd = "" then
	
		'店舗のみ空の場合
		if agstrSyainCd <> "" then	
			
			'M_社員ﾏｽﾀ取得
			apstrSql = "SELECT 氏名 FROM M_社員 "

			if aglngSelKigyoCd <> "0" Then
				apstrSql = apstrSql & " WHERE 企業CD = " & aglngSelKigyoCd
			else
				apstrSql = apstrSql & " WHERE 企業CD IN (" & xKigyoCd & ")"
			end if
            
			apstrSql = apstrSql & " AND 社員CD = " & aplngNaibuSyainCd
			
			if Session("PROCID") <> "TER070" then
				apstrSql = apstrSql & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD),4))"
				apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
				apstrSql = apstrSql & "		OR CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
				apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
				apstrSql = apstrSql & "	) "
			end if

			agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)

			select case agstrResultFlg	
			case SQL_DATA_NONE
				'該当データ無し時
				call asErrorHTML(1)
				exit function
			case SQL_DATA_DEL
				'他ユーザからのデータ削除時
				call asErrorHTML(agstrResultFlg)
				exit function
			case SQL_NG
				'エラー時
				call csOutputLogTxt(err.number, "afChkSyain(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
				call asErrorHTML(agstrResultFlg)
				exit function
			case SQL_SUCCESS
				if not isnull(agstrTblData(0,0)) and agstrTblData(0,0) <> "" then
					if aglngSelKigyoCd <> "0" Then
					'企業指定している場合
						agstrSyainNm = cstr(agstrTblData(0,0))
					else
					'企業指定していない場合
						agstrSyainNm = ""
					end if
				end if 
			end select
		end if 
		afChkSyain = true
		exit function
	end if 
	
	'★店舗・社員関連ﾁｪｯｸ★
	'M_社員ﾏｽﾀ取得
	apstrSql = "SELECT 新店舗開始日,店舗CD,新店舗CD,氏名 FROM M_社員"
	apstrSql = apstrSql & " WHERE 社員CD = " & aplngNaibuSyainCd
	
	if aglngSelKigyoCd <> "0" Then
		apstrSql = apstrSql & " AND 企業CD = " & aglngSelKigyoCd
	else
		apstrSql = apstrSql & " AND 企業CD IN (" & xKigyoCd & ")"
	end if
	
	if Session("PROCID") <> "TER070" then
		apstrSql = apstrSql & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD),4))"
		apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
		apstrSql = apstrSql & "		OR CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
		apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
		apstrSql = apstrSql & "	) "
	end if

	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理⇒画面の社員名を消す
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "afChkSyain(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
		'データが存在する時
		if (aglngSelKigyoCd <> "0" or aglngTenpoCd <> "0") Then
		'企業or店舗を指定している場合
			agstrSyainNm = cstr(agstrTblData(3,0))			'社員名
		else
			agstrSyainNm = ""
		end if
	end select
	
	afChkSyain = true

	
end function
%>

<%
Function asOpenRptSyain()
'************************************************************************
'*  関数名　　: asOpenRptSyain
'*  版数　　　: 001
'*  機能概要　: レポート表示(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim agstrSQL
dim agstrTaishobi   '対象日
dim xIdx
dim xIdx2
dim xIdx3
dim xCount
dim xCount2
dim xYoteiCount
dim xDateDiv
dim xKigyo
dim xTenpo
dim xShain
dim xDay
dim apstrTemp()
dim aglngTotalData1     '検索データ総数◆◆◆
dim aglngTotalData2     '検索データ総数◆◆◆
dim agstrKaisiTime		'開始時間◆◆◆
dim agintBunseki		'分析時間単位◆◆◆
dim agstrJugyoinData1()	'従業員別シフト表データ1◆◆◆
dim agstrJugyoinData2()	'従業員別シフト表データ2◆◆◆
dim agstrJugyoinData3()	'従業員別シフト表データ3◆◆◆
dim agstrKigyo          '企業CD◆◆◆
dim agstrTenpo          '店舗CD◆◆◆
dim agstrShain          '社員CD◆◆◆
dim agstrBusyo          '部署CD◆◆◆

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end

Dim xobjSvf			'帳票エンジン
Dim xCnt			'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xKaisiTime		'開始時間 (HHNN)(判断用)
Dim xSetFromTime	'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime		'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetKaisiTime	'開始時間 (HHNN)(配列セット用)
Dim xHaitiTenpoNm	'配置店舗名称(配列セット用)
Dim xBusyoCd		'部署CD(配列セット用)
Dim xBusyoNm		'部署名称(配列セット用)
Dim xShiftJikanKei	'シフト時間計
Dim xJinkenhiKei	'人件費計
Dim xYoteiKei		'予定時間計
Dim xKeisan1		'一時計算用
Dim xKeisan2		'一時計算用
Dim xKeisan3		'一時計算用
Dim xShiftHaba		'ｼﾌﾄBoxの幅
Dim xMojiByte		'部署名称表示バイト数
Dim xKigyoTenpo		'店舗選択時判断用


	asOpenRptSyain = false
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "A_M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "asOpenRptSyain(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	End If
	
	'レポート表示
	'★★★★ここから★★★★★
       
	'「シフト時間」の取得
	agstrSQL = "SELECT A_M_店舗.企業CD AS 企業CD "
	agstrSQL = agstrSQL & " , M_企業.企業略称 "
	if Session("PROCID") = "TER070" then
		agstrSQL = agstrSQL & " , CASE WHEN A_M_店舗.店舗CD IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN A_M_店舗.店舗CD "
		agstrSQL = agstrSQL & "        ELSE E_人員配置F.店舗CD "
		agstrSQL = agstrSQL & "   END AS 店舗CD表示 "
	else
		agstrSQL = agstrSQL & " , CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN CONVERT(VARCHAR,A_M_店舗.店舗CD) "
		agstrSQL = agstrSQL & "        ELSE E_人員配置F.店舗CD "
		agstrSQL = agstrSQL & "   END AS 店舗CD表示 "
	end if
	agstrSQL = agstrSQL & " , " & xstrItemTenpoNM   & " AS 店舗名称 "
	agstrSQL = agstrSQL & " , E_人員配置F.店舗CD AS 配置店舗CD "
	agstrSQL = agstrSQL & " , M_店舗.店舗名称 AS 配置店舗名称 "
	agstrSQL = agstrSQL & " , E_人員配置F.部署CD AS 配置部署CD "
	agstrSQL = agstrSQL & " , M_部署.部署名称 AS 配置部署名称 "
	agstrSQL = agstrSQL & " , E_人員配置F.社員CD AS 社員CD "
	agstrSQL = agstrSQL & " , M_社員.氏名 AS 社員名称 "
	agstrSQL = agstrSQL & " , M_社員.社員区分 AS 社員区分 "
	agstrSQL = agstrSQL & " , E_人員配置F.年月日 AS 年月日 "
	agstrSQL = agstrSQL & " , E_人員配置F.勤務区分 AS 勤務区分 "
	agstrSQL = agstrSQL & " , E_人員配置F.出勤時間 AS 出勤時間 "
	agstrSQL = agstrSQL & " , E_人員配置F.退勤時間 AS 退勤時間 "
	agstrSQL = agstrSQL & " , E_人員配置F.労働時間 AS 労働時間 "
	'人件費
	if (CStr(Session("wk_ComType")) <> CON_TENPO) then
	'店舗ログイン以外の場合は、人件費を表示
		agstrSQL = agstrSQL & " , E_人員配置F.人件費 "
		agstrSQL = agstrSQL & "    + "
		agstrSQL = agstrSQL & "   ISNULL( CASE WHEN E_人員配置F.年月日 = E_月給人件費F.実績月末日 "
		agstrSQL = agstrSQL & "                THEN E_月給人件費F.月末人件費 "
		agstrSQL = agstrSQL & "                ELSE E_月給人件費F.日割人件費 "
		agstrSQL = agstrSQL & "           END "
		agstrSQL = agstrSQL & "           * "
		agstrSQL = agstrSQL & "           CASE WHEN ISNULL(当日労働時間,0) <> 0 "
		agstrSQL = agstrSQL & "                THEN E_人員配置F.労働時間/当日労働時間 "
		agstrSQL = agstrSQL & "                ELSE 1 "
		agstrSQL = agstrSQL & "           END "
		agstrSQL = agstrSQL & "          , 0) "
		agstrSQL = agstrSQL & "   AS 人件費 "
	else
	'店舗ログインの場合は、条件により人件費は0を表示
		agstrSQL = agstrSQL & " , CASE WHEN M_社員.給与区分 = 2 AND WK_店舗別勤怠設定.人件費表示時給者=0 THEN 0 "
		agstrSQL = agstrSQL & "        WHEN M_社員.給与区分 = 1 AND WK_店舗別勤怠設定.人件費表示日給者=0 THEN 0 "
		agstrSQL = agstrSQL & "        WHEN M_社員.給与区分 = 0 AND WK_店舗別勤怠設定.人件費表示月給者=0 THEN 0 "
		agstrSQL = agstrSQL & "        ELSE "
		agstrSQL = agstrSQL & "             E_人員配置F.人件費 "
		agstrSQL = agstrSQL & "             + "
		agstrSQL = agstrSQL & "             ISNULL( CASE WHEN E_人員配置F.年月日 = E_月給人件費F.実績月末日 "
		agstrSQL = agstrSQL & "                          THEN E_月給人件費F.月末人件費 "
		agstrSQL = agstrSQL & "                          ELSE E_月給人件費F.日割人件費 "
		agstrSQL = agstrSQL & "                     END "
		agstrSQL = agstrSQL & "                     * "
		agstrSQL = agstrSQL & "                     CASE WHEN ISNULL(当日労働時間,0) <> 0 "
		agstrSQL = agstrSQL & "                          THEN E_人員配置F.労働時間/当日労働時間 "
		agstrSQL = agstrSQL & "                          ELSE 1 "
		agstrSQL = agstrSQL & "                     END "
		agstrSQL = agstrSQL & "                    , 0) "
		agstrSQL = agstrSQL & "   END AS 人件費 "
	end if
	agstrSQL = agstrSQL & "," & xstrItemKigyoCD_L
	agstrSQL = agstrSQL & "," & xstrItemKigyoNM_L
	agstrSQL = agstrSQL & "," & xstrItemKigyoDisp_R
	if Session("PROCID") = "TER070" then
		agstrSQL = agstrSQL & " , CASE WHEN A_M_店舗.店舗CD IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN A_M_店舗.店舗CD "
		agstrSQL = agstrSQL &"         ELSE E_人員配置F.店舗CD "
		agstrSQL = agstrSQL &"    END AS 店舗CD表示 " 
		agstrSQL = agstrSQL & " , CASE WHEN A_M_店舗.店舗CD IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN " & xstrItemTenpoNM
		agstrSQL = agstrSQL & "        ELSE M_店舗.店舗名称 "
		agstrSQL = agstrSQL &"    END AS 店舗名称表示 "
	else
		agstrSQL = agstrSQL & " , CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN CONVERT(VARCHAR,A_M_店舗.店舗CD) "
		agstrSQL = agstrSQL &"         ELSE E_人員配置F.店舗CD "
		agstrSQL = agstrSQL &"    END AS 店舗CD表示 "
		agstrSQL = agstrSQL & " , CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "        THEN " & xstrItemTenpoNM
		agstrSQL = agstrSQL & "        ELSE M_店舗.店舗名称 "
		agstrSQL = agstrSQL &"    END AS 店舗名称表示 "
	end if
	agstrSQL = agstrSQL & " , M_社員.表示用社員CD AS 社員CD表示 "
	agstrSQL = agstrSQL & " , M_社員.氏名 AS 社員名称表示 "
	agstrSQL = agstrSQL & " , VM_勤怠基本勤務区分設定.名称 AS 勤務区分名称 "
	agstrSQL = agstrSQL & " , VM_店舗別勤怠設定.開始時間 "
	agstrSQL = agstrSQL & " , WK_店舗別勤怠設定.金額計算端数 "
	'出勤時間並べ替え用ダミー項目
	agstrSQL = agstrSQL & " , CASE WHEN CONVERT(int,left(E_人員配置F.出勤時間,2)) < CONVERT(int,left(VM_店舗別勤怠設定.開始時間,2)) "
	agstrSQL = agstrSQL & "        THEN CONVERT(varchar,CONVERT(int,left(E_人員配置F.出勤時間,2)) + 24) + CONVERT(varchar,right(E_人員配置F.出勤時間,2)) "
	agstrSQL = agstrSQL & "        ELSE replace(E_人員配置F.出勤時間,':','') "
	agstrSQL = agstrSQL & "   END AS 昇順用 "
    agstrSQL = agstrSQL & " , M_社員.表示用社員CD AS 表示用社員CD "
	
	'【E_人員配置F】
	agstrSQL = agstrSQL & " FROM (E_人員配置F LEFT JOIN M_店舗 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_店舗.企業CD AND E_人員配置F.店舗CD = M_店舗.店舗CD))"
	'【E_月給人件費F】
	agstrSQL = agstrSQL & " LEFT JOIN E_月給人件費F"
	agstrSQL = agstrSQL & " ON E_月給人件費F.企業CD = E_人員配置F.企業CD AND E_月給人件費F.社員CD = E_人員配置F.社員CD "
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 >=E_月給人件費F.月度開始日 AND E_人員配置F.年月日 <=E_月給人件費F.月度終了日 "
	'【E_人員配置F】
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,年月日,SUM(労働時間) AS 当日労働時間 FROM E_人員配置F GROUP BY 企業CD,社員CD,年月日) AS 当日配置"
	agstrSQL = agstrSQL & " ON 当日配置.企業CD = E_人員配置F.企業CD AND 当日配置.社員CD = E_人員配置F.社員CD AND 当日配置.年月日 = E_人員配置F.年月日"
	'【M_企業】
	agstrSQL = agstrSQL & " LEFT JOIN M_企業 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_企業.企業CD)"
	'【M_社員】
	agstrSQL = agstrSQL & " LEFT JOIN M_社員 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_社員.企業CD AND E_人員配置F.社員CD = M_社員.社員CD)"
	'【M_部署】
	agstrSQL = agstrSQL & " LEFT JOIN M_部署 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_部署.企業CD AND E_人員配置F.部署CD = M_部署.部署CD)"
	'【M_店舗】
	agstrSQL = agstrSQL & " INNER JOIN M_店舗 as A_M_店舗 ON"
	agstrSQL = agstrSQL & " M_社員.企業CD = A_M_店舗.企業CD "
	agstrSQL = agstrSQL & " AND ((CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
	agstrSQL = agstrSQL & " ELSE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD), 4)) END)= CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4))) "
	'【VM_勤怠基本勤務区分設定】
	agstrSQL = agstrSQL & " LEFT JOIN VM_勤怠基本勤務区分設定 ON"
	agstrSQL = agstrSQL & " E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	agstrSQL = agstrSQL & " AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_勤怠基本勤務区分設定.店舗CD "
	agstrSQL = agstrSQL & " AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	'【VM_店舗別勤怠設定】
	agstrSQL = agstrSQL & " LEFT JOIN VM_店舗別勤怠設定 ON"
	agstrSQL = agstrSQL & " E_人員配置F.企業CD = VM_店舗別勤怠設定.企業CD AND E_人員配置F.店舗CD = VM_店舗別勤怠設定.店舗CD "
	'【VM_店舗別勤怠設定(所属店舗)】
	agstrSQL = agstrSQL & " LEFT JOIN VM_店舗別勤怠設定 WK_店舗別勤怠設定 ON"
	agstrSQL = agstrSQL & " E_人員配置F.企業CD = WK_店舗別勤怠設定.企業CD AND "
	agstrSQL = agstrSQL & " CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = WK_店舗別勤怠設定.店舗CD "
	agstrSQL = agstrSQL & xstrJoinSql
	
	'企業CD + 店舗CD	(選択店舗)
	if Session("PROCID") = "TER070" then
		agstrSQL = agstrSQL & " WHERE (E_人員配置F.店舗CD "
		agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) IN (" & agstrAllTenpoData & "))"
	else
		agstrSQL = agstrSQL & " WHERE (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) "
		agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN "
		agstrSQL = agstrSQL & " RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4) "
		agstrSQL = agstrSQL & " ELSE RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.店舗CD),4) END) "
		agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ")) "
	end if
	'企業CD	(選択企業)
	if aglngSelKigyoCd <> "0" Then
		agstrSQL = agstrSQL & " AND E_人員配置F.企業CD = " & aglngSelKigyoCd
	end if
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 >= '" & agstrNengetuFrom & "'"
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 <= '" & agstrNengetuTo & "'"
	'社員CDの指定
	If agstrSyainCd <> "" Then
		If CLng(agstrSyainCd) <> 0 Then
			agstrSQL = agstrSQL & " AND E_人員配置F.社員CD = " & aplngNaibuSyainCd
			if Session("PROCID") <> "TER070" then
			'属している社員か判断
				agstrSQL = agstrSQL & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.新店舗CD),4))"
				agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ") "
				agstrSQL = agstrSQL & "	OR "
				agstrSQL = agstrSQL & "		CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.店舗CD),4))"
				agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ") "
				agstrSQL = agstrSQL & " ) "
			end if
		End If
	End If
	'従業員区分の指定
	if (agintJugyoinKbn = 0) then
	'社員
		agstrSQL = agstrSQL & " AND M_社員.社員区分 = " & agintJugyoinKbn
	elseif (agintJugyoinKbn = 1) then
	'PA
		agstrSQL = agstrSQL & " AND M_社員.社員区分 <> 0 "
	end if
	agstrSQL = agstrSQL & " ORDER BY A_M_店舗.企業CD,A_M_店舗.店舗CD,表示用社員CD,年月日,昇順用"

	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData1,agstrJugyoinData1,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asOpenRptSyain(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	
	case SQL_DATA_NONE
	'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	
	'予定時間"表示"の場合のみ、予定時間を取得する
	IF agstrYoteiJikan = "1" Then
	
		'「予定時間」の取得（E_ｼﾌﾄ申請Fより）
		agstrSQL = "SELECT "
		agstrSQL = agstrSQL & "   E_ｼﾌﾄ申請F.企業CD, E_ｼﾌﾄ申請F.店舗CD, E_ｼﾌﾄ申請F.社員CD, E_ｼﾌﾄ申請F.年月日 "
		agstrSQL = agstrSQL & " , E_ｼﾌﾄ申請F.勤務区分, E_ｼﾌﾄ申請F.出勤時間, E_ｼﾌﾄ申請F.退勤時間, 勤務区分TBL.種別 "
		'出勤時間並べ替え用ダミー項目
		agstrSQL = agstrSQL & " , CASE WHEN CONVERT(int,left(E_ｼﾌﾄ申請F.出勤時間,2)) < CONVERT(int,left(VM_店舗別勤怠設定.開始時間,2)) "
		agstrSQL = agstrSQL & "        THEN "
		agstrSQL = agstrSQL & "             CONVERT(varchar,CONVERT(int,left(E_ｼﾌﾄ申請F.出勤時間,2)) + 24) + CONVERT(varchar,right(E_ｼﾌﾄ申請F.出勤時間,2))"
		agstrSQL = agstrSQL & "        ELSE "
		agstrSQL = agstrSQL & "             REPLACE(E_ｼﾌﾄ申請F.出勤時間,':','') "
		agstrSQL = agstrSQL & "   END AS 昇順用"

		agstrSQL = agstrSQL & " FROM E_ｼﾌﾄ申請F"
		
		'【VM_勤怠基本勤務区分設定】
		agstrSQL = agstrSQL & " INNER JOIN ( "
		agstrSQL = agstrSQL & "       SELECT 企業CD,店舗CD,区分,種別 "
		agstrSQL = agstrSQL & "         FROM VM_勤怠基本勤務区分設定 "
		agstrSQL = agstrSQL & "            ) 勤務区分TBL "
		agstrSQL = agstrSQL & "    ON E_ｼﾌﾄ申請F.企業CD = 勤務区分TBL.企業CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = 勤務区分TBL.店舗CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.勤務区分 = 勤務区分TBL.区分 "

		agstrSQL = agstrSQL & "  LEFT JOIN VM_店舗別勤怠設定 "
		agstrSQL = agstrSQL & "    ON E_ｼﾌﾄ申請F.企業CD = VM_店舗別勤怠設定.企業CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.店舗CD = VM_店舗別勤怠設定.店舗CD "

		'企業CD + 店舗CD	(選択店舗)
		if Session("PROCID") = "TER070" then
			agstrSQL = agstrSQL & " WHERE E_ｼﾌﾄ申請F.店舗CD "
		else
			agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.店舗CD),4)) "
		end if
		agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
		'企業CD	(選択企業)
		if aglngSelKigyoCd <> "0" Then
			agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.企業CD = " & aglngSelKigyoCd
		end if
		agstrSQL = agstrSQL & " AND 年月日 >= '" & agstrNengetuFrom & "'"
		agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrNengetuTo & "'"
		'社員CDの指定
		IF agstrSyainCd <> "" Then
			IF CLng(agstrSyainCd) <> 0 Then
				agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.社員CD = " & aplngNaibuSyainCd
			End If
		End If
		agstrSQL = agstrSQL & " ORDER BY E_ｼﾌﾄ申請F.企業CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.年月日,昇順用 "
	
		agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData2,agstrJugyoinData2,false)
	
		select case agstrResultFlg	
		case SQL_NG
			'エラー時
			call csOutputLogTxt(err.number, "asOpenRptSyain(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
			call asErrorHTML(agstrResultFlg)
			exit function
		end select
	Else
		aglngTotalData2 = 0
	End If

	'◆◆◆ 取得データの編集 ◆◆◆
	'シフト登録されている従業員配列を作成:agIntJugyoin
	redim agIntJugyoin(17,aglngTotalData1)

	xCount = 0
	
	for xIdx = 0 to aglngTotalData1 - 1
	
		if CLng(agstrJugyoinData1(0,xIdx)) <> CLng(agstrKigyo) or _
		   CLng(agstrJugyoinData1(2,xIdx)) <> CLng(agstrTenpo) or _ 
		   CLng(agstrJugyoinData1(8,xIdx)) <> CLng(agstrShain) then

			'検索条件に店舗CDがあるときは、一致していること 
			If (aglngTenpoCd = "0") Then
				agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)    '企業CD
				agIntJugyoin(1,xCount) = agstrJugyoinData1(2,xIdx)    '店舗CD
				agIntJugyoin(2,xCount) = agstrJugyoinData1(8,xIdx)    '社員CD
				agIntJugyoin(3,xCount) = agstrJugyoinData1(17,xIdx)   '企業CDL
				agIntJugyoin(4,xCount) = agstrJugyoinData1(18,xIdx)   '企業名称L
				agIntJugyoin(5,xCount) = agstrJugyoinData1(19,xIdx)   '企業名称R
				agIntJugyoin(6,xCount) = agstrJugyoinData1(3,xIdx)    '店舗名称
				agIntJugyoin(7,xCount) = agstrJugyoinData1(9,xIdx)    '社員名称
				agIntJugyoin(8,xCount) = agstrJugyoinData1(10,xIdx)   '社員区分
				agIntJugyoin(9,xCount) = agstrJugyoinData1(12,xIdx)   '勤務区分
				agIntJugyoin(10,xCount) = agstrJugyoinData1(20,xIdx)  '店舗CD表示
				agIntJugyoin(11,xCount) = agstrJugyoinData1(21,xIdx)  '店舗名称表示
				agIntJugyoin(12,xCount) = agstrJugyoinData1(22,xIdx)  '社員CD表示
				agIntJugyoin(13,xCount) = agstrJugyoinData1(23,xIdx)  '社員名称表示

				
				agIntJugyoin(15,xCount) = agstrJugyoinData1(25,xIdx)  '開始時間
				agIntJugyoin(16,xCount) = agstrJugyoinData1(26,xIdx)  '金額計算端数

                agIntJugyoin(17,xCount) = agstrJugyoinData1(28,xIdx)    '表示用社員CD
				
				xCount = xCount + 1
			else
			'店舗選択時
				
				if Session("PROCID") = "TER070" then
					aglngTenpoCd = right("0000" & agstrAllTenpoData,4)
					xKigyoTenpo  = right("0000" & agstrJugyoinData1(2,xIdx),4)
				else
					if aglngSelKigyoCd = "0" then
						aglngTenpoCd = replace(agstrAllTenpoData,"'","")
					else
						aglngTenpoCd = right("00000000" & aglngSelKigyoCd,8) & right("0000" & aglngTenpoCd,4)
					end if
					xKigyoTenpo = right("00000000" & agstrJugyoinData1(0,xIdx),8) & right("0000" & agstrJugyoinData1(2,xIdx),4)
				end if
				
				'選択店舗以外の社員は省いている
				if xIdx =0 or aglngTenpoCd = xKigyoTenpo then
					agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)    '企業CD
					agIntJugyoin(1,xCount) = agstrJugyoinData1(2,xIdx)    '店舗CD
					agIntJugyoin(2,xCount) = agstrJugyoinData1(8,xIdx)    '社員CD
					agIntJugyoin(3,xCount) = agstrJugyoinData1(17,xIdx)   '企業CDL
					agIntJugyoin(4,xCount) = agstrJugyoinData1(18,xIdx)   '企業名称L
					agIntJugyoin(5,xCount) = agstrJugyoinData1(19,xIdx)   '企業名称R
					agIntJugyoin(6,xCount) = agstrJugyoinData1(3,xIdx)    '店舗名称
					agIntJugyoin(7,xCount) = agstrJugyoinData1(9,xIdx)    '社員名称
					agIntJugyoin(8,xCount) = agstrJugyoinData1(10,xIdx)   '社員区分
					agIntJugyoin(9,xCount) = agstrJugyoinData1(12,xIdx)   '勤務区分
					agIntJugyoin(10,xCount) = agstrJugyoinData1(20,xIdx)  '店舗CD表示
					agIntJugyoin(11,xCount) = agstrJugyoinData1(21,xIdx)  '店舗名称表示
					agIntJugyoin(12,xCount) = agstrJugyoinData1(22,xIdx)  '社員CD表示
					agIntJugyoin(13,xCount) = agstrJugyoinData1(23,xIdx)  '社員名称表示
					
					agIntJugyoin(15,xCount) = agstrJugyoinData1(25,xIdx)  '開始時間
					agIntJugyoin(16,xCount) = agstrJugyoinData1(26,xIdx)  '金額計算端数

                    agIntJugyoin(17,xCount) = agstrJugyoinData1(28,xIdx)    '表示用社員CD
					
					xCount = xCount + 1
				end if
			end if
			
			agstrKigyo = agstrJugyoinData1(0,xIdx)  '企業CD
			agstrTenpo = agstrJugyoinData1(2,xIdx)  '店舗CD
			agstrShain = agstrJugyoinData1(8,xIdx)  '社員CD
		end if
	next

	
	'表示する社員がいない場合、終了
	if xCount = 0 then
		call asErrorHTML(1)
		exit function
	end if	
	
	xDateDiv = DateDiff("d", agstrNengetuFrom, agstrNengetuTo)
	'配列の初期化
	redim agInsData(79,xDateDiv)

	'0	企業CD
	'1	企業略称　(※使用なし　空が入る)
	'2	店舗CD
	'3	店舗名称  (※SVF使用なし　一応データは入れている)
	'4	社員CD
	'5	社員名称  (※SVF使用なし　一応データは入れている)
	'6	社員区分
	'7	年月日
	'8	勤務区分
	'9	部署CD1
	'10	部署名称1
	'11	予定出勤時間1
	'12	予定退勤時間1
	'13	ｼﾌﾄ出勤時間1
	'14	ｼﾌﾄ退勤時間1
	'15	部署CD2
	'16	部署名称2
	'17	予定出勤時間2
	'18	予定退勤時間2
	'19	ｼﾌﾄ出勤時間2
	'20	ｼﾌﾄ退勤時間2
	'		|
	'63	予定表示不可ﾌﾗｸﾞ
	'64	ｼﾌﾄ表示不可ﾌﾗｸﾞ
	'65	予定時間
	'66	ｼﾌﾄ時間
	'67	人件費
	'68	開始時間
	'69	予定時間表示ﾌﾗｸﾞ
	'70	企業CDL
	'71	企業名称L
	'72	企業名称R
	'73	店舗CD表示
	'74 店舗名称表示
	'75	社員CD表示
	'76	社員名称表示
	
	'77	勤務区分名称
	'78	金額計算端数
    
    '79 表示用社員CD
	
	
	for xIdx3 = 0 to xDateDiv
		agInsData(65,xIdx3) = 0 '予定時間…初期化:0
		agInsData(66,xIdx3) = 0 'シフト時間…初期化:0
		agInsData(67,xIdx3) = 0 '人件費…初期化:0
	next

	Dim xHidukeIndex
	xHidukeIndex = 0
	
	'企業／店舗／従業員ごとに
	for xIdx = 0 to xCount -1
	
		xKigyo=agIntJugyoin(0,xIdx)
		xTenpo=agIntJugyoin(1,xIdx)
		xShain=agIntJugyoin(2,xIdx)
	
        agstrKaisiTime = left(agIntJugyoin(15,xIdx),2)
        xKaisiTime = right("0000" & CLng(agstrKaisiTime) * 100,4)	
		
		for xHidukeIndex = 0 to xDateDiv
			xCnt = 0
			xShiftJikanKei = 0
			xJinkenhiKei = 0
			
			agInsData(0,xHidukeIndex) = agIntJugyoin(0,xIdx) '企業CD
			agInsData(2,xHidukeIndex) = agIntJugyoin(1,xIdx) '店舗CD
			agInsData(3,xHidukeIndex) = agIntJugyoin(6,xIdx) '店舗名称
			agInsData(70,xHidukeIndex) = agIntJugyoin(3,xIdx)'企業CDL
			agInsData(71,xHidukeIndex) = agIntJugyoin(4,xIdx)'企業名称L
			agInsData(72,xHidukeIndex) = agIntJugyoin(5,xIdx)'企業名称R
			agInsData(4,xHidukeIndex) = agIntJugyoin(2,xIdx) '社員CD
			agInsData(5,xHidukeIndex) = agIntJugyoin(7,xIdx) '社員名称
			agInsData(6,xHidukeIndex) = agIntJugyoin(8,xIdx)'社員区分
			agInsData(7,xHidukeIndex) = DateAdd("d", xHidukeIndex, agstrNengetuFrom)'年月日		
			agInsData(68,xHidukeIndex) = agstrKaisiTime       '開始時間	
			agInsData(8,xHidukeIndex) = agIntJugyoin(9,xIdx) '勤務区分
			agInsData(73,xHidukeIndex) = agIntJugyoin(10,xIdx) '店舗CD表示
			agInsData(74,xHidukeIndex) = agIntJugyoin(11,xIdx) '店舗名称表示
			agInsData(75,xHidukeIndex) = agIntJugyoin(12,xIdx) '社員CD表示
			agInsData(76,xHidukeIndex) = agIntJugyoin(13,xIdx) '社員名称表示
			
			agInsData(77,xHidukeIndex) = "公休"					'勤務区分名称(初期値)
			agInsData(78,xHidukeIndex) = agIntJugyoin(16,xIdx) '金額計算端数

            agInsData(79,xHidukeIndex) = agIntJugyoin(17,xIdx) '表示用社員CD
			
			'配列：agstrJugyoinData1
			for xIdx2 = 0 to aglngTotalData1 - 1
			
				'データの日付が日付ループの日付を超えた場合はループを出る。
				if CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
				   CLng(agstrJugyoinData1(2,xIdx2)) = CLng(xTenpo) and _
				   CLng(agstrJugyoinData1(8,xIdx2)) = CLng(xShain) and _
					   DateAdd("d", xHidukeIndex, agstrNengetuFrom) < cDate(agstrJugyoinData1(11,xIdx2)) then
					exit for
				end if
				
				'企業・店舗・社員・年月日が一致した場合
				if  CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
				    CLng(agstrJugyoinData1(2,xIdx2)) = CLng(xTenpo) and _
				    CLng(agstrJugyoinData1(8,xIdx2)) = CLng(xShain) and _
					DateAdd("d", xHidukeIndex, agstrNengetuFrom) = cDate(agstrJugyoinData1(11,xIdx2)) then
						
					'勤務区分名称
					agInsData(77,xHidukeIndex) = agstrJugyoinData1(24,xIdx2)
					
					'出勤時間が空のデータは計算しない
					if (agstrJugyoinData1(13,xIdx2) <> "") then
				
						'値セット
						xSetFromTime = afGetTime(agstrJugyoinData1(13,xIdx2),xKaisiTime,true)
						xSetToTime = afGetTime(agstrJugyoinData1(14,xIdx2),xKaisiTime,false)
						xHaitiTenpoNm = agstrJugyoinData1(5,xIdx2)
						xBusyoCd = agstrJugyoinData1(6,xIdx2)
						xBusyoNm = agstrJugyoinData1(7,xIdx2)
							
						xShiftHaba = ""
						xMojiByte = 0
											
						'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
						if xSetFromTime < xSetToTime then
							if xCnt > 8 then
								agInsData(64,xHidukeIndex) = 1 '表示不可
							else
								agInsData(13 + xCnt*6,xHidukeIndex) = xSetFromTime
								agInsData(14 + xCnt*6,xHidukeIndex) = xSetToTime
								'ｼﾌﾄBox幅
								xShiftHaba = (CLng(left(xSetToTime,2))*120 + CLng(right(xSetToTime,2))*120/60) - (CLng(left(xSetFromTime,2))*120 + CLng(right(xSetFromTime,2))*120/60)
								'部署名称表示バイト数
								xMojiByte = fix(xShiftHaba/26)
								'部署CD1
								agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
								'部署名称1
								if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
								else
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
								end if
							end if
						else
							if xCnt > 8 then
								agInsData(64,xHidukeIndex) = 1 '表示不可
							else
								agInsData(13 + xCnt*6,xHidukeIndex) = xSetFromTime
								agInsData(14 + xCnt*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
								'ｼﾌﾄBox幅
								xShiftHaba = (CLng(left(afGetTime(xKaisiTime,xKaisiTime,false),2))*120 + CLng(right(afGetTime(xKaisiTime,xKaisiTime,false),2))*120/60) - (CLng(left(xSetFromTime,2))*120 + CLng(right(xSetFromTime,2))*120/60)
								'部署名称表示バイト数
								xMojiByte = fix(xShiftHaba/26)
								'部署CD1
								agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
								'部署名称1
								if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
								else
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
								end if
							end if
								
							xCnt = xCnt + 1
							if xCnt > 8 then
								agInsData(64,xHidukeIndex) = 1 '表示不可
							else
								agInsData(13 + xCnt*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
								agInsData(14 + xCnt*6,xHidukeIndex) = xSetToTime
								'ｼﾌﾄBox幅
								xShiftHaba = (CLng(left(xSetToTime,2))*120 + CLng(right(xSetToTime,2))*120/60) - (CLng(left(afGetTime(xKaisiTime,xKaisiTime,true),2))*120 + CLng(right(afGetTime(xKaisiTime,xKaisiTime,true),2))*120/60)
								'部署名称表示バイト数
								xMojiByte = fix(xShiftHaba/26)
								'部署CD1
								agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
								'部署名称1
								if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
								else
									agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
								end if
							end if
						end if

				
						xCnt = xCnt +1
						
						'シフト時間集計
						xShiftJikanKei = xShiftJikanKei + ccur(agstrJugyoinData1(15,xIdx2))
					
					end if
										
					'人件費集計
					xJinkenhiKei = xJinkenhiKei + ccur(agstrJugyoinData1(16,xIdx2))
						
				end if				
				
				
			next
			
			'値セット
			agInsData(66,xHidukeIndex) = ccur(xShiftJikanKei)  'シフト時間
			agInsData(67,xHidukeIndex) = ccur(xJinkenhiKei) '人件費
			
		next
				
		'予定時間"表示"の場合のみ、予定時間を取得する
		IF agstrYoteiJikan = "1" Then
			'対象日に対するデータを配列：agInsDataに格納(予定データ)
			for xHidukeIndex = 0 to xDateDiv
			
				xYoteiCount = 0
				xYoteiKei = 0
			
				xDay = agInsData(7,xHidukeIndex)
				
				xYoteiCount = 0
				if aglngTotalData2 <> 0 then
				
					'配列：agstrJugyoinData2
					for xIdx2 = 0 to aglngTotalData2 - 1
					
						if CLng(agInsData(0,xHidukeIndex)) = CLng(agstrJugyoinData2(0,xIdx2)) and _
						   CLng(agInsData(2,xHidukeIndex)) = CLng(agstrJugyoinData2(1,xIdx2)) and _
						   CLng(agInsData(4,xHidukeIndex)) = CLng(agstrJugyoinData2(2,xIdx2)) and _
						   CDate(agInsData(7,xHidukeIndex)) = CDate(agstrJugyoinData2(3,xIdx2)) then


							'勤務種別(0:出勤 1:欠勤)
							if (agstrJugyoinData2(7,xIdx2) = "1") then
							'欠勤申請データは予定時間を表示しない
								xYoteiCount = 1
								exit for
							else
						
								xSetFromTime = afGetTime(agstrJugyoinData2(5,xIdx2),afTime(agstrKaisiTime),true)
								xSetToTime = afGetTime(agstrJugyoinData2(6,xIdx2),afTime(agstrKaisiTime),false)
							
								if xSetFromTime < xSetToTime then
									
									if xYoteiCount > 8 then
										agInsData(63,xHidukeIndex) = 1
									else
										agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
										agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
									end if
									
									'予定時間集計
									xKeisan1 = 00 - CLng(right(xSetFromTime,2))
									xKeisan2 = 24 - CLng(left(xSetFromTime,2))
									
									if xKeisan1 < 0 then
										xKeisan3 = 1
										xKeisan1 = 60 + xKeisan1
									else
										xKeisan3 = 0
									end if
									
									xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
								else
									if xYoteiCount > 8 then
										agInsData(63,xHidukeIndex) = 1
									else
										agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
										agInsData(12 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
									end if
									
									xYoteiCount = xYoteiCount + 1
									if xYoteiCount > 8 then
										agInsData(46,xIndex) = 1
									else
										agInsData(11 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
										agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
									end if
									
									'予定時間集計
									xKeisan1 = 00 - CLng(right(xSetFromTime,2))
									xKeisan2 = 24 - CLng(left(xSetFromTime,2))
									if xKeisan1 < 0 then
										xKeisan3 = 1
										xKeisan1 = 60 + xKeisan1
									else
										xKeisan3 = 0
									end if
									
									xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
								end if
							
								xYoteiCount = xYoteiCount + 1
						
							end if
						
						end if
					next
				end if
				
				if xYoteiCount = 0 then
				
					'「予定時間」の取得（M_社員より）※E_ｼﾌﾄ申請Fにデータがない場合に使用
					agstrSQL = "SELECT 曜日F.曜日,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始0,M_社員.出勤時間終了0,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始1,M_社員.出勤時間終了1,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始2,M_社員.出勤時間終了2,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始3,M_社員.出勤時間終了3,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始4,M_社員.出勤時間終了4,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始5,M_社員.出勤時間終了5,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始6,M_社員.出勤時間終了6,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始7,M_社員.出勤時間終了7"
					agstrSQL = agstrSQL & " FROM M_社員,"
					agstrSQL = agstrSQL & " (SELECT MAX(曜日) AS 曜日 "
					agstrSQL = agstrSQL & "  FROM (SELECT DATEPART(w,'" & xDay & "') 曜日"
					agstrSQL = agstrSQL & "  UNION SELECT 8 曜日 FROM M_祝祭日"
					agstrSQL = agstrSQL & "  WHERE 年月日 = '" & xDay & "') 曜日F"
					agstrSQL = agstrSQL & " ) 曜日F "
					agstrSQL = agstrSQL & " WHERE M_社員.企業CD = " & agInsData(0,xHidukeIndex)
					agstrSQL = agstrSQL & " AND M_社員.社員CD = " & agInsData(4,xHidukeIndex)
					
					agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrJugyoinData3,false)
					
					select case agstrResultFlg
					case SQL_DATA_NONE
						call asErrorHTML(agstrResultFlg)
						exit function
					case SQL_NG
						call csOutputLogTxt(err.number, "asOpenRptSyain(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
						call asErrorHTML(agstrResultFlg)
					    exit function
					end select
					
					'予定時間セット(1:日,2:月,3:火,4:水,5:木,6:金,7:土,8:祝日)
					if agstrJugyoinData3(1 + 2*CLng(agstrJugyoinData3(0,0) -1),0) <> "" then
					
						xSetFromTime = afGetTime(agstrJugyoinData3(1 + 2*CLng(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),true)
						xSetToTime = afGetTime(agstrJugyoinData3(2 + 2*CLng(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),false)

						if xSetFromTime < xSetToTime then
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
							
							'予定時間集計
							xKeisan1 = 00 - CLng(right(xSetFromTime,2))
							xKeisan2 = 24 - CLng(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
						else
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
							
							xYoteiCount = xYoteiCount + 1
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
							
							'予定時間集計
							xKeisan1 = 00 - CLng(right(xSetFromTime,2))
							xKeisan2 = 24 - CLng(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
						end if

					end if

				end if
				
				agInsData(65,xHidukeIndex) = xYoteiKei
			next
			
		End If
		
		'insert関数を呼ぶ
		if Not(afInsData(agInsData(0,0),agInsData(2,0),agInsData(4,0))) then exit function
		
		'配列の初期化
		redim agInsData(79,xDateDiv)
		for xHidukeIndex = 0 to xDateDiv
			agInsData(65,xHidukeIndex) = 0 '予定時間…初期化:0
			agInsData(66,xHidukeIndex) = 0 'シフト時間…初期化:0
			agInsData(67,xHidukeIndex) = 0 '人件費…初期化:0
		next
		
	next
	
	asOpenRptSyain = true

end Function
%>
<%
Function asOpenRptDay()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim agstrSQL
dim agstrTaishobi   '対象日
dim xIdx
dim xIdx2
dim xIdx3
dim xCount
dim xCount2
dim xYoteiCount
dim xKigyo
dim xTenpo
Dim xBusyo
dim xShain
dim xDay
dim apstrTemp()
dim aglngTotalData1     '検索データ総数◆◆◆
dim aglngTotalData2     '検索データ総数◆◆◆
dim agstrKaisiTime		'開始時間◆◆◆
dim agintBunseki		'分析時間単位◆◆◆
dim agstrJugyoinData1()	'日別シフト表社員データ◆◆◆
dim agstrJugyoinData2()	'従業員別シフト表データ2◆◆◆
dim agstrJugyoinData3()	'従業員別シフト表データ3◆◆◆
dim agstrKigyo          '企業CD◆◆◆
dim agstrTenpo          '店舗CD◆◆◆
dim agstrBusyo          '部署CD◆◆◆
dim agstrShain          '社員CD◆◆◆

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end
Dim xobjSvf			'帳票エンジン
Dim xCnt			'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xKaisiTime		'開始時間 (HHNN)(判断用)
Dim xSetFromTime	'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime		'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetKaisiTime	'開始時間 (HHNN)(配列セット用)
Dim xHaitiTenpoNm	'配置店舗名称(配列セット用)
Dim xBusyoCd		'部署CD(配列セット用)
Dim xBusyoNm		'部署名称(配列セット用)
Dim xShiftJikanKei	'シフト時間計
Dim xYoteiKei		'予定時間計
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xKigyoTenpo		'店舗選択時判断用
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
	
	On Error Resume Next
	
	asOpenRptDay = false
	
	'ワーク削除
	if afDelDataHibetu() = false then
		exit function
	end if
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_社員", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "asOpenRptDay(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	End If
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	'「シフト時間」の取得
	agstrSQL = "SELECT M_社員.企業CD AS 企業CD "
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.企業CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN E_人員配置F.店舗CD "
	agstrSQL = agstrSQL & "        ELSE M_社員.店舗CD "
	agstrSQL = agstrSQL & "   END AS 配置店舗CD "
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.企業CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN M_店舗_人員.店舗名称 "
	agstrSQL = agstrSQL & "        ELSE " & xstrItemTenpoNM
	agstrSQL = agstrSQL & "   END AS 店舗名称 "
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.部署CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN E_人員配置F.部署CD "
	agstrSQL = agstrSQL & "        ELSE M_社員.部署CD "
	agstrSQL = agstrSQL & "   END AS 配置部署CD "
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.部署CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN M_部署_人員.部署名称 "
	agstrSQL = agstrSQL & "        ELSE M_部署.部署名称 "
	agstrSQL = agstrSQL & "   END AS 配置部署名称 "
	agstrSQL = agstrSQL & " , M_社員.社員CD AS 社員CD "
	agstrSQL = agstrSQL & " , M_社員.氏名 AS 社員名称 "
	agstrSQL = agstrSQL & " , M_社員.社員区分 AS 社員区分 "
	agstrSQL = agstrSQL & " , E_人員配置F.年月日 AS 年月日 "
	agstrSQL = agstrSQL & " , E_人員配置F.勤務区分 AS 勤務区分 "
	agstrSQL = agstrSQL & " , E_人員配置F.出勤時間 AS 出勤時間 "
	agstrSQL = agstrSQL & " , E_人員配置F.退勤時間 AS 退勤時間 "
	agstrSQL = agstrSQL & " , E_人員配置F.労働時間 AS 労働時間 "
	agstrSQL = agstrSQL & " , E_人員配置F.人件費 AS 人件費 "
	agstrSQL = agstrSQL & " , " & xstrItemKigyoCD_L
	agstrSQL = agstrSQL & " , " & xstrItemKigyoNM_L
	agstrSQL = agstrSQL & " , " & xstrItemKigyoDisp_R
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.企業CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN E_人員配置F.店舗CD "
	agstrSQL = agstrSQL & "        ELSE M_社員.店舗CD "
	agstrSQL = agstrSQL & "   END AS 配置店舗CD "
	agstrSQL = agstrSQL & " , CASE WHEN E_人員配置F.企業CD IS NOT NULL "
	agstrSQL = agstrSQL & "        THEN M_店舗_人員.店舗名称 "
	agstrSQL = agstrSQL & "        ELSE " & xstrItemTenpoNM
	agstrSQL = agstrSQL & "   END AS 店舗名称 "
	agstrSQL = agstrSQL & " , M_社員.表示用社員CD AS 社員CD表示 "
	agstrSQL = agstrSQL & " , M_社員.氏名 AS 社員名称表示 "
	agstrSQL = agstrSQL & " , VM_店舗別勤怠設定.開始時間 "
	agstrSQL = agstrSQL & " , VM_店舗別勤怠設定.金額計算端数 "
	agstrSQL = agstrSQL & " , VM_店舗別勤怠設定.分析時間単位 "
	'出勤時間並べ替え用ダミー項目
	agstrSQL = agstrSQL & " , CASE WHEN CONVERT(int,left(E_人員配置F.出勤時間,2)) < CONVERT(int,left(VM_店舗別勤怠設定.開始時間,2)) "
	agstrSQL = agstrSQL & "        THEN CONVERT(varchar,CONVERT(int,left(E_人員配置F.出勤時間,2)) + 24) + CONVERT(varchar,right(E_人員配置F.出勤時間,2)) "
	agstrSQL = agstrSQL & "        ELSE replace(E_人員配置F.出勤時間,':','') "
	agstrSQL = agstrSQL & "   END AS 昇順用 "
    agstrSQL = agstrSQL & " , M_社員.表示用社員CD AS 表示用社員CD "
	'【M_社員】
	agstrSQL = agstrSQL & "  FROM ( SELECT 企業CD,社員CD ,社員区分,氏名,入社年月日,退社年月日,表示用社員CD "
	agstrSQL = agstrSQL & "              , CASE WHEN 新店舗開始日 <= '" & agstrNengetuFrom & "' THEN 新部署CD ELSE 部署CD END 部署CD "
	agstrSQL = agstrSQL & "              , CASE WHEN 新店舗開始日 <= '" & agstrNengetuFrom & "' THEN 新店舗CD ELSE 店舗CD END 店舗CD "
	agstrSQL = agstrSQL & "		      FROM M_社員 "
	agstrSQL = agstrSQL & "		  ) M_社員 "
	'【E_人員配置F】
	agstrSQL = agstrSQL & "  LEFT JOIN ( SELECT * FROM E_人員配置F "
	agstrSQL = agstrSQL & "	              WHERE 年月日 = '" & agstrNengetuFrom & "'"
	'企業CD	(選択企業)
	if aglngSelKigyoCd <> "0" Then
		agstrSQL = agstrSQL & "             AND E_人員配置F.企業CD = " & aglngSelKigyoCd
	end if
	if Session("PROCID") = "TER070" then
		agstrSQL = agstrSQL & "             AND 店舗CD IN (" & agstrAllTenpoData & ")"
	else
		agstrSQL = agstrSQL & "             AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD),4))"
		agstrSQL = agstrSQL & "                 IN (" & agstrAllTenpoData & ")"
	end if
	agstrSQL = agstrSQL & "	           ) E_人員配置F "
	agstrSQL = agstrSQL & "    ON M_社員.企業CD = E_人員配置F.企業CD "
	agstrSQL = agstrSQL & "   AND M_社員.社員CD = E_人員配置F.社員CD "
	'【M_店舗】
	agstrSQL = agstrSQL & "  LEFT JOIN M_店舗 AS M_店舗_人員 "
	agstrSQL = agstrSQL & "    ON E_人員配置F.企業CD = M_店舗_人員.企業CD "
	agstrSQL = agstrSQL & "   AND E_人員配置F.店舗CD = M_店舗_人員.店舗CD "
	'【M_部署】
	agstrSQL = agstrSQL & "  LEFT JOIN M_部署 AS M_部署_人員 "
	agstrSQL = agstrSQL & "    ON E_人員配置F.企業CD = M_部署_人員.企業CD "
	agstrSQL = agstrSQL & "   AND E_人員配置F.部署CD = M_部署_人員.部署CD "
	'【M_部署】
	agstrSQL = agstrSQL & "  LEFT JOIN M_部署 "
	agstrSQL = agstrSQL & "    ON M_社員.企業CD = M_部署.企業CD "
	agstrSQL = agstrSQL & "   AND M_社員.部署CD = M_部署.部署CD "
	'【M_店舗】
	agstrSQL = agstrSQL & " INNER JOIN M_店舗 AS A_M_店舗 "
	agstrSQL = agstrSQL & "    ON M_社員.企業CD = A_M_店舗.企業CD "
	agstrSQL = agstrSQL & "   AND M_社員.店舗CD =  A_M_店舗.店舗CD "
	'【VM_勤怠基本勤務区分設定】
	agstrSQL = agstrSQL & "  LEFT JOIN ( SELECT 企業CD, 店舗CD, 区分 "
	agstrSQL = agstrSQL & "                FROM VM_勤怠基本勤務区分設定 "
	agstrSQL = agstrSQL & "	              WHERE 種別 = 0 "
	agstrSQL = agstrSQL & "            ) VM_勤怠基本勤務区分設定 "
	agstrSQL = agstrSQL & "    ON E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	agstrSQL = agstrSQL & "   AND M_社員.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	agstrSQL = agstrSQL & "   AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	'【VM_店舗別勤怠設定】
	agstrSQL = agstrSQL & "  LEFT JOIN VM_店舗別勤怠設定 "
	agstrSQL = agstrSQL & "    ON M_社員.企業CD = VM_店舗別勤怠設定.企業CD "
	agstrSQL = agstrSQL & "   AND M_社員.店舗CD = VM_店舗別勤怠設定.店舗CD "
	agstrSQL = agstrSQL & xstrJoinSql
	'企業CD + 店舗CD	(選択店舗)
	if Session("PROCID") = "TER070" then
		agstrSQL = agstrSQL & " WHERE ( M_社員.店舗CD IN (" & agstrAllTenpoData & ")"
		agstrSQL = agstrSQL & "         OR "
		agstrSQL = agstrSQL & "         E_人員配置F.店舗CD IN (" & agstrAllTenpoData & "))"
	else
		agstrSQL = agstrSQL & " WHERE ( CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD), 4)) "
		agstrSQL = agstrSQL & "          IN (" & agstrAllTenpoData & ") "
		agstrSQL = agstrSQL & "         OR "
		agstrSQL = agstrSQL & "         CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) "
		agstrSQL = agstrSQL & "          IN (" & agstrAllTenpoData & "))  "
	end if
	'企業CD	(選択企業)
	if aglngSelKigyoCd <> "0" Then
		agstrSQL = agstrSQL & "   AND M_社員.企業CD = " & aglngSelKigyoCd
	end if
	'社員CDの指定
	IF (agstrSyainCd <> "") Then
		agstrSQL = agstrSQL & "   AND M_社員.社員CD = " & aplngNaibuSyainCd
			
		if Session("PROCID") <> "TER070" then
		'属している社員か判断
			agstrSQL = agstrSQL & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.店舗CD),4))"
			agstrSQL = agstrSQL & "		 IN (" & agstrAllTenpoData & ") "
		end if
	End If
	'従業員区分の指定
	if (agintJugyoinKbn = 0) then
	'社員
		agstrSQL = agstrSQL & " AND M_社員.社員区分 = " & agintJugyoinKbn
	elseif (agintJugyoinKbn = 1) then
	'PA
		agstrSQL = agstrSQL & " AND M_社員.社員区分 <> 0 "
	end if
	agstrSQL = agstrSQL & " AND M_社員.入社年月日 <= '" & agstrNengetuFrom & "'"
	agstrSQL = agstrSQL & " AND M_社員.退社年月日 >= '" & agstrNengetuFrom & "'"
	'従業員表示区分
	if (agintDispKbn = "0") then
	'シフト入力済み従業員(出勤者のみ)
		agstrSQL = agstrSQL & " AND (E_人員配置F.企業CD IS NOT NULL AND VM_勤怠基本勤務区分設定.企業CD IS NOT NULL) "
	elseif (agintDispKbn = 1) then
	'シフト入力済み従業員
		agstrSQL = agstrSQL & " AND ISNULL(E_人員配置F.勤務区分,2) <> 2 "	'公休以外
	end if
	agstrSQL = agstrSQL & " ORDER BY M_社員.企業CD, IsNull(E_人員配置F.店舗CD, M_社員.店舗CD), IsNull(E_人員配置F.部署CD, M_社員.部署CD), 表示用社員CD, 年月日, 昇順用"
	
	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData1,agstrJugyoinData1,false)
	select case agstrResultFlg
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asOpenRptDay(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function
	case SQL_DATA_NONE
	'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	end select


	'予定時間"表示"の場合のみ、予定時間を取得する
	IF agstrYoteiJikan = "1" Then
		
		'「予定時間」の取得（E_ｼﾌﾄ申請Fより）
		agstrSQL = "SELECT "
		agstrSQL = agstrSQL & "   E_ｼﾌﾄ申請F.企業CD, E_ｼﾌﾄ申請F.店舗CD, E_ｼﾌﾄ申請F.部署CD, E_ｼﾌﾄ申請F.社員CD, E_ｼﾌﾄ申請F.年月日 "
		agstrSQL = agstrSQL & " , E_ｼﾌﾄ申請F.勤務区分, E_ｼﾌﾄ申請F.出勤時間, E_ｼﾌﾄ申請F.退勤時間, 勤務区分TBL.種別 "
		'出勤時間並べ替え用ダミー項目
		agstrSQL = agstrSQL & " , CASE WHEN CONVERT(int,left(E_ｼﾌﾄ申請F.出勤時間,2)) < CONVERT(int,left(VM_店舗別勤怠設定.開始時間,2)) "
		agstrSQL = agstrSQL & "        THEN "
		agstrSQL = agstrSQL & "             CONVERT(varchar,CONVERT(int,left(E_ｼﾌﾄ申請F.出勤時間,2)) + 24) + CONVERT(varchar,right(E_ｼﾌﾄ申請F.出勤時間,2))"
		agstrSQL = agstrSQL & "        ELSE "
		agstrSQL = agstrSQL & "             REPLACE(E_ｼﾌﾄ申請F.出勤時間,':','') "
		agstrSQL = agstrSQL & "   END AS 昇順用"
		
		agstrSQL = agstrSQL & " FROM E_ｼﾌﾄ申請F"
		
		'【VM_勤怠基本勤務区分設定】
		agstrSQL = agstrSQL & " INNER JOIN ( "
		agstrSQL = agstrSQL & "       SELECT 企業CD,店舗CD,区分,種別 "
		agstrSQL = agstrSQL & "         FROM VM_勤怠基本勤務区分設定 "
		agstrSQL = agstrSQL & "            ) 勤務区分TBL "
		agstrSQL = agstrSQL & "    ON E_ｼﾌﾄ申請F.企業CD = 勤務区分TBL.企業CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = 勤務区分TBL.店舗CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.勤務区分 = 勤務区分TBL.区分 "	
		
		agstrSQL = agstrSQL & "  LEFT JOIN VM_店舗別勤怠設定 "
		agstrSQL = agstrSQL & "    ON E_ｼﾌﾄ申請F.企業CD = VM_店舗別勤怠設定.企業CD "
		agstrSQL = agstrSQL & "   AND E_ｼﾌﾄ申請F.店舗CD = VM_店舗別勤怠設定.店舗CD "

		'企業CD + 店舗CD	(選択店舗)
		if Session("PROCID") = "TER070" then
			agstrSQL = agstrSQL & " WHERE E_ｼﾌﾄ申請F.店舗CD "
		else
			agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.店舗CD),4)) "
		end if
		agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
		'企業CD	(選択企業)
		if aglngSelKigyoCd <> "0" Then
			agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.企業CD = " & aglngSelKigyoCd
		end if
		agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.年月日 = '" & agstrNengetuFrom & "'"
		'社員CDの指定
		IF agstrSyainCd <> "" Then
			IF CLng(agstrSyainCd) <> 0 Then
				agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.社員CD = " & aplngNaibuSyainCd
			End If
		End If

		agstrSQL = agstrSQL & " ORDER BY E_ｼﾌﾄ申請F.企業CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.年月日,昇順用 "
		
		agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData2,agstrJugyoinData2,false)
	
		select case agstrResultFlg	
		case SQL_NG
			'エラー時
			call csOutputLogTxt(err.number, "asOpenRptDay(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
			call asErrorHTML(agstrResultFlg)
			exit function
		end select
	Else
		aglngTotalData2 = 0
	End If

	
'◆◆◆ 取得データの編集 ◆◆◆
'シフト登録されている従業員配列を作成:agIntJugyoin
	redim agIntJugyoin(19,aglngTotalData1 -1)

	xCount = 0
	for xIdx = 0 to aglngTotalData1 - 1
		if	CLng(agstrJugyoinData1(0,xIdx)) <> CLng(agstrKigyo) or _
			CLng(agstrJugyoinData1(1,xIdx)) <> CLng(agstrTenpo) or _ 
			CLng(agstrJugyoinData1(5,xIdx)) <> CLng(agstrShain) or _ 
			CLng(agstrJugyoinData1(3,xIdx)) <> CLng(agstrBusyo) then
			
			'検索条件に店舗CDがあるときは、一致していること 
			If (aglngTenpoCd = "0") Then
				agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
				agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
				agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
				agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
				agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
				agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
				agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
				agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
				agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
				agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
				agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
				agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
				agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
				agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
				agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
				agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示
				
				agIntJugyoin(16,xCount) = agstrJugyoinData1(21,xIdx)  '開始時間
				agIntJugyoin(17,xCount) = agstrJugyoinData1(22,xIdx)  '金額計算端数
				agIntJugyoin(18,xCount) = agstrJugyoinData1(23,xIdx)  '分析時間単位

                agIntJugyoin(19,xCount) = agstrJugyoinData1(25,xIdx)  '表示用社員CD
				
				xCount = xCount + 1	
			else
			'店舗選択時				
			
				if Session("PROCID") = "TER070" then
					aglngTenpoCd = right("0000" & agstrAllTenpoData,4)
					xKigyoTenpo = right("0000" & agstrTenpo,4)
					
					if xIdx =0 or Cstr(aglngTenpoCd) = xKigyoTenpo then
						agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
						agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
						agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
						agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
						agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
						agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
						agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
						agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
						agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
						agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
						agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
						agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
						agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
						agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
						agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
						agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示
	
						agIntJugyoin(16,xCount) = agstrJugyoinData1(21,xIdx)  '開始時間
						agIntJugyoin(17,xCount) = agstrJugyoinData1(22,xIdx)  '金額計算端数
						agIntJugyoin(18,xCount) = agstrJugyoinData1(23,xIdx)  '分析時間単位
                        
                        agIntJugyoin(19,xCount) = agstrJugyoinData1(25,xIdx)  '表示用社員CD
	
						xCount = xCount + 1
					end if
				else
					agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
					agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
					agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
					agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
					agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
					agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
					agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
					agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
					agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
					agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
					agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
					agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
					agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
					agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
					agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
					agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示

					agIntJugyoin(16,xCount) = agstrJugyoinData1(21,xIdx)  '開始時間
					agIntJugyoin(17,xCount) = agstrJugyoinData1(22,xIdx)  '金額計算端数
					agIntJugyoin(18,xCount) = agstrJugyoinData1(23,xIdx)  '分析時間単位

                    agIntJugyoin(19,xCount) = agstrJugyoinData1(25,xIdx)  '表示用社員CD

					xCount = xCount + 1
				end if

			end if
			
			agstrKigyo = agstrJugyoinData1(0,xIdx)  '企業CD
			agstrTenpo = agstrJugyoinData1(1,xIdx)  '店舗CD
			agstrBusyo = agstrJugyoinData1(3,xIdx)	'部署CD
			agstrShain = agstrJugyoinData1(5,xIdx)  '社員CD
		end if
	next

	
	'表示する社員がいない場合、終了
	if xCount = 0 then
		call asErrorHTML(1)
		exit function
	end if	
	
	'配列の初期化
	redim agInsData(137,xCount -1)
	'0	企業CD
	'1	店舗CD
	'2	店舗名称
	'3	部署CD
	'4	部署名称
	'5	社員CD
	'6	社員名称
	'7	社員区分
	'9	勤務区分
	'10	予定出勤時間1
	'11	予定退勤時間1
	'12	ｼﾌﾄ出勤時間1
	'13	ｼﾌﾄ退勤時間1
	'14	予定出勤時間2
	'15	予定退勤時間2
	'16	ｼﾌﾄ出勤時間2
	'17	ｼﾌﾄ退勤時間2
	'		|
	'46	予定時間表示不可ﾌﾗｸﾞ
	'47	ｼﾌﾄ時間表示不可ﾌﾗｸﾞ
	'48	予定時間
	'49	ｼﾌﾄ時間
	'50	企業CDL
	'51	企業名称L
	'52	企業名称R
	'53	店舗CD表示
	'54 店舗名称表示
	'55	社員CD表示
	'56	社員名称表示
	'57	必要人時_時間別0
	'58	来客予定人数_時間別0
	'59	売上予算_時間別0
	'60	必要人時_時間別1
	'61	来客予定人数_時間別1
	'62	売上予算_時間別1
	'		|
	'133 売上予算_合計
	'134 人件費

	'135 金額計算端数
	'136 分析時間単位

    '137 表示用社員CD
	

	Dim xIndex
	xIndex = 0

	'企業/店舗/部署/従業員ごとに
	for xIdx = 0 to xCount -1
	
		xKigyo=agIntJugyoin(0,xIdx)
		xTenpo=agIntJugyoin(1,xIdx)
		xBusyo=agIntJugyoin(2,xIdx)
		xShain=agIntJugyoin(3,xIdx)
		
        agstrKaisiTime = left(agIntJugyoin(16,xIdx),2)
        xKaisiTime = right("0000" & CLng(agstrKaisiTime) * 100,4)	

		xCnt = 0
		xShiftJikanKei = 0
			
		agInsData(0,xIndex) = agIntJugyoin(0,xIdx) '企業CD
		agInsData(1,xIndex) = agIntJugyoin(1,xIdx) '店舗CD
		
		agInsData(2,xIndex) = agIntJugyoin(7,xIdx) '店舗名称
		agInsData(3,xIndex) = agIntJugyoin(2,xIdx) '部署CD
		agInsData(4,xIndex) = agIntJugyoin(8,xIdx) '部署名称
		agInsData(50,xIndex) = agIntJugyoin(4,xIdx)'企業CDL
		agInsData(51,xIndex) = agIntJugyoin(5,xIdx)'企業名称L
		agInsData(52,xIndex) = agIntJugyoin(6,xIdx)'企業名称R
		agInsData(5,xIndex) = agIntJugyoin(3,xIdx) '社員CD
		agInsData(6,xIndex) = agIntJugyoin(9,xIdx) '社員名称
		agInsData(7,xIndex) = agIntJugyoin(10,xIdx)'社員区分
		agInsData(8,xIndex) = agstrKaisiTime		'開始時間
		agInsData(9,xIndex) = agIntJugyoin(11,xIdx) '勤務区分
		agInsData(53,xIndex) = agIntJugyoin(12,xIdx) '店舗CD表示
		agInsData(54,xIndex) = agIntJugyoin(13,xIdx) '店舗名称表示
		agInsData(55,xIndex) = agIntJugyoin(14,xIdx) '社員CD表示
		agInsData(56,xIndex) = agIntJugyoin(15,xIdx) '社員名称表示
		
		agInsData(135,xIndex) = agIntJugyoin(17,xIdx) '金額計算端数
		agInsData(136,xIndex) = agIntJugyoin(18,xIdx) '分析時間単位

        agInsData(137,xIndex) = agIntJugyoin(19,xIdx) '表示用社員CD
			
		'配列：agstrJugyoinData1
		for xIdx2 = 0 to aglngTotalData1 - 1


			'企業・店舗・部署・社員が一致した場合
			if	CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
				CLng(agstrJugyoinData1(1,xIdx2)) = CLng(xTenpo) and _
				CLng(agstrJugyoinData1(5,xIdx2)) = CLng(xShain) and _
				CLng(agstrJugyoinData1(3,xIdx2)) = CLng(xBusyo) then
					

				if (agstrJugyoinData1(10,xIdx2) <> "") then
					
					'値セット
					xSetFromTime = afGetTime(agstrJugyoinData1(10,xIdx2),xKaisiTime,true)
					xSetToTime = afGetTime(agstrJugyoinData1(11,xIdx2),xKaisiTime,false)
									
					'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
					if xSetFromTime < xSetToTime then
						if xCnt > 8 then
							agInsData(47,xIndex) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,xIndex) = xSetFromTime
							agInsData(13 + xCnt*4,xIndex) = xSetToTime
						end if
					else
						if xCnt > 8 then
							agInsData(64,xIndex) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,xIndex) = xSetFromTime
							agInsData(13 + xCnt*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
						end if
								
						xCnt = xCnt + 1
						if xCnt > 8 then
							agInsData(47,xIndex) = 1 '表示不可
						else
							agInsData(12 + xCnt*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
							agInsData(13 + xCnt*4,xIndex) = xSetToTime
						end if
					end if
							
							
					xCnt = xCnt +1

				end if
						
				'シフト時間集計
				xShiftJikanKei = xShiftJikanKei + ccur(agstrJugyoinData1(12,xIdx2))
					
			end if

		next
			
		'値セット
		agInsData(49,xIndex) = ccur(xShiftJikanKei)  'シフト時間
			
				
		'予定時間"表示"の場合のみ、予定時間を取得する
		IF agstrYoteiJikan = "1" Then
		
			xYoteiCount = 0
			xYoteiKei = 0				
					
			if aglngTotalData2 <> 0 then
				'配列：agstrJugyoinData2
				for xIdx2 = 0 to aglngTotalData2 - 1
				
					if	CLng(agInsData(0,xIndex)) = CLng(agstrJugyoinData2(0,xIdx2)) and _
						CLng(agInsData(1,xIndex)) = CLng(agstrJugyoinData2(1,xIdx2)) and _
						CLng(agInsData(3,xIndex)) = CLng(agstrJugyoinData2(2,xIdx2)) and _
						CLng(agInsData(5,xIndex)) = CLng(agstrJugyoinData2(3,xIdx2)) then
						
						'勤務種別(0:出勤 1:欠勤)
						if (agstrJugyoinData2(8,xIdx2) = "1") then
						'欠勤申請データは予定時間を表示しない
							xYoteiCount = 1
							exit for
						else
						
							xSetFromTime = afGetTime(agstrJugyoinData2(6,xIdx2),afTime(agstrKaisiTime),true)
							xSetToTime = afGetTime(agstrJugyoinData2(7,xIdx2),afTime(agstrKaisiTime),false)
										
							'-----
							if xSetFromTime < xSetToTime then
								if xYoteiCount > 8 then
									agInsData(46,xIndex) = 1
								else
									agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
									agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
								end if
									
								'予定時間集計
								xKeisan1 = 00 - CLng(right(xSetFromTime,2))
								xKeisan2 = 24 - CLng(left(xSetFromTime,2))
								if xKeisan1 < 0 then
									xKeisan3 = 1
									xKeisan1 = 60 + xKeisan1
								else
									xKeisan3 = 0
								end if
									
								xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
							else
						
								if xYoteiCount > 8 then
									agInsData(46,xIndex) = 1
								else
									agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
									agInsData(11 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
								end if
									
								xYoteiCount = xYoteiCount + 1
								if xYoteiCount > 8 then
									agInsData(46,xIndex) = 1
								else
									agInsData(10 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
									agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
								end if
									
								'予定時間集計
								xKeisan1 = 00 - CLng(right(xSetFromTime,2))
								xKeisan2 = 24 - CLng(left(xSetFromTime,2))
									
								if xKeisan1 < 0 then
									xKeisan3 = 1
									xKeisan1 = 60 + xKeisan1
								else
									xKeisan3 = 0
								end if
									
								xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
							end if
							'-----
														
							xYoteiCount = xYoteiCount + 1
						
						end if
	
					end if
				next
			end if
					
			if xYoteiCount = 0 then
					
				'「予定時間」の取得（M_社員より）※E_ｼﾌﾄ申請Fにデータがない場合に使用
				agstrSQL = "SELECT 曜日F.曜日,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始0,M_社員.出勤時間終了0,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始1,M_社員.出勤時間終了1,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始2,M_社員.出勤時間終了2,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始3,M_社員.出勤時間終了3,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始4,M_社員.出勤時間終了4,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始5,M_社員.出勤時間終了5,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始6,M_社員.出勤時間終了6,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始7,M_社員.出勤時間終了7"
				agstrSQL = agstrSQL & " FROM M_社員,"
				agstrSQL = agstrSQL & " (SELECT MAX(曜日) AS 曜日 "
				agstrSQL = agstrSQL & "  FROM (SELECT DATEPART(w,'" & agstrNengetuFrom & "') 曜日"
				agstrSQL = agstrSQL & "  UNION SELECT 8 曜日 FROM M_祝祭日"
				agstrSQL = agstrSQL & "  WHERE 年月日 = '" & agstrNengetuFrom & "') 曜日F"
				agstrSQL = agstrSQL & " ) 曜日F "
				agstrSQL = agstrSQL & " WHERE M_社員.企業CD = " & agInsData(0,xIndex)
				agstrSQL = agstrSQL & " AND M_社員.社員CD = " & agInsData(5,xIndex)
						
				agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrJugyoinData3,false)
						
		
				select case agstrResultFlg	
				case SQL_DATA_NONE
					call asErrorHTML(agstrResultFlg)
					exit function
				case SQL_NG
					call csOutputLogTxt(err.number, "asOpenRptDay(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
					call asErrorHTML(agstrResultFlg)
				    exit function
				end select
						
				'予定時間セット(1:日,2:月,3:火,4:水,5:木,6:金,7:土,8:祝日)
				if agstrJugyoinData3(1 + 2*CLng(agstrJugyoinData3(0,0) -1),0) <> "" then
					xSetFromTime = afGetTime(agstrJugyoinData3(1 + 2*CLng(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),true)
					xSetToTime = afGetTime(agstrJugyoinData3(2 + 2*CLng(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),false)
					
					'-----
					if xSetFromTime < xSetToTime then
						agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
						agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
						
						'予定時間集計
						xKeisan1 = 00 - CLng(right(xSetFromTime,2))
						xKeisan2 = 24 - CLng(left(xSetFromTime,2))
						if xKeisan1 < 0 then
							xKeisan3 = 1
							xKeisan1 = 60 + xKeisan1
						else
							xKeisan3 = 0
						end if
						
						xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
					else
						agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
						agInsData(11 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
						
						xYoteiCount = xYoteiCount + 1
						agInsData(10 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
						agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
						
						'予定時間集計
						xKeisan1 = 00 - CLng(right(xSetFromTime,2))
						xKeisan2 = 24 - CLng(left(xSetFromTime,2))
						if xKeisan1 < 0 then
							xKeisan3 = 1
							xKeisan1 = 60 + xKeisan1
						else
							xKeisan3 = 0
						end if
						
						xYoteiKei = xYoteiKei + ccur((CLng(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(CLng(left(xSetToTime,2)) * 60 + CLng(right(xSetToTime,2))) / 60)
					end if
					'-----	
				end if

			end if
					
			agInsData(48,xIndex) = xYoteiKei
		End If
		
		xIndex = xIndex + 1
		
	next
	
	
	'insert関数を呼ぶ
	if Not(afInsDataHibetu()) then exit function
	
	
	xKigyo = 0
	xTenpo = 0
	
	for xIdx = 0 to cfArrayCount(agInsData,2) - 1
	
		if ((Clng(xKigyo) <> Clng(agInsData(0,xIdx))) or (Clng(xTenpo) <> Clng(agInsData(1,xIdx)))) then

			xKigyo = agInsData(0,xIdx)
			xTenpo = agInsData(1,xIdx)

			'agInsData(8,xIdx)⇒ 開始時間
			'agInsData(135,xIdx)⇒ 金額計算端数
			'agInsData(136,xIdx) ⇒分析時間単位
		
			'必要人時データセット
			if afSetHituyoNinjiData(agInsData(8,xIdx),agInsData(136,xIdx),xKigyo,xTenpo) = false then	
				exit function
			end if
	
			'来客予定人数・売上予算(千円)データセット
			if afSetFotJikanbetuSumData(agInsData(8,xIdx),xKigyo,xTenpo) = false then	
				exit function
			end if
	
			'合計フッターデータセット
			if afSetFotTenpoSumData(xKigyo,xTenpo,CLng(agInsData(135,xIdx))) = false then	
				exit function
			end if		
		
		end if
	
	next

	asOpenRptDay = true

end function
%>	


<%
function afGetTime(byval xMotoTime,byval xTasiTime,byval xFromFlg)
'************************************************************************
'*  関数名　　: Public Sub afGetTime()
'*  版数　　　: 001
'*  機能概要　: 時間(hh:nn)からﾀｲﾑﾃｰﾌﾞﾙの列を求める
'*  引数　　　: xMotoTime:元時間(hh:nn),xTasiTime:足す時間(hh:nn or hhnn)
'*  戻り値　　: xTime:求める時間(hhnn)
'*  備考　　　: 
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
	
	xRightTime = 0
	xLeftTime = 0
	xKurisage = 0
	
	xRightTime = CLng(right(xMotoTime,2)) - CLng(right(xTasiTime,2))
	if CLng(xRightTime) < 0 then
		xKurisage = 1
		xRightTime = 100 + xRightTime
	end if
	xLeftTime = CLng(left(xMotoTime,2)) - CLng(left(xTasiTime,2)) - CLng(xKurisage)
	
	if xLeftTime < 0 then
		xLeftTime = 24 + CLng(xLeftTime)
	end if	
	
	if CLng(xLeftTime) = 0 and CLng(xRightTime) = 0 then
		if xFromFlg = true then
			afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
		else
			afGetTime = "2400"
		end if
	else
		afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
	end if
    
End function
%>

<%
Function afByteStrGet(strVal,xByte)
'************************************************************************
'*  関数名　　: afByteStrGet()
'*  版数　　　: 001
'*  機能概要　: 文字をバイト数で抽出する関数
'*  引数　　　: strVal:文字列,xByte:抽出するバイト数
'*  戻り値　　: afByteStrGet:バイト切抜き文字列
'*  備考　　　: 
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'************************************************************************
     Dim xIndex
     Dim strChr
     Dim xCntByte
     
     xCntByte=0
     If Trim(strVal) <> "" Then
         For xIndex = 1 To Len(strVal)
              strChr = Mid(strVal, xIndex, 1)
             '２バイト文字は＋２
               If (Asc(strChr) And &HFF00) <> 0 Then
                    xCntByte = xCntByte + 2
               Else
                 xCntByte = xCntByte + 1
            End If
            if xCntByte > xByte then
	   			afByteStrGet = left(strVal,xIndex -1)
	   			exit function
            end if
         Next
    End If
     afByteStrGet = strVal
End Function
%>
<%
function afInsData(xKigyo,xTenpo,xShain)
'************************************************************************
'*  関数名　　: afInsData()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　  : Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim xIdx0
dim agstrTaishobi   '対象日
Dim xIndex

on error resume next

	afInsData = false	'戻値初期化
	
	agstrTaishobi = left(agstrNengetuFrom,4) & "年" & CLng(mid(agstrNengetuFrom,6,2)) & "月" & CLng(mid(agstrNengetuFrom,9,2)) & "日 ～ "
	agstrTaishobi = agstrTaishobi & left(agstrNengetuTo,4) & "年" & CLng(mid(agstrNengetuTo,6,2)) & "月" & CLng(mid(agstrNengetuTo,9,2)) & "日"
	
	'ワークテーブルDELETE
	xStr = "DELETE FROM SVE_従業員別ｼﾌﾄ表 " & _
	       "WHERE 作成日時 = '" & agstrSystemdate & "'" & _
	       "  AND SESSIONID = '" & agstrSessionID & "'" & _
           "  AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'" & _
	       "  AND 企業CD = " & xKigyo & _
	       "  AND 店舗CD = " & xTenpo & _
	       "  AND 社員CD = " & xShain

	objConn.EXECUTE xStr
	
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
        call csOutputLogTxt(err.number, "afInsData(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if


	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1
	
		xStr = "INSERT INTO SVE_従業員別ｼﾌﾄ表 "
		xStr = xStr & "(作成日時,SESSIONID,ｻｰﾊﾞｰ名,対象日,企業CD,"
		
		if agInsData(70,xRow) <> "" then
			xStr = xStr & "企業CDL,"
		end if
		
		xStr = xStr & "企業名称L,店舗CD,店舗名称,企業名称R,"
		xStr = xStr & "社員CD,社員名称,社員区分,年月日,勤務区分,"
		
		for xIndex = 0 to 8
			if agInsData(9 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "部署CD" & (xIndex + 1) & ","
			end if
			if agInsData(10 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "部署名称" & (xIndex + 1) & ","
			end if
			if agInsData(11 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "予定出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(12 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "予定退勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(13 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(14 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ退勤時間" & (xIndex + 1) & ","
			end if
		next
		
		xStr = xStr & "予定表示不可ﾌﾗｸﾞ,ｼﾌﾄ表示不可ﾌﾗｸﾞ,"
		xStr = xStr & "予定時間,ｼﾌﾄ時間,人件費,開始時間,予定時間表示ﾌﾗｸﾞ, "
		xStr = xStr & "店舗CD表示,店舗名称表示,社員CD表示,社員名称表示"		
		xStr = xStr & ",勤務区分名称"
        xStr = xStr & ",表示用社員CD"
		
		xStr = xStr & ")VALUES("
		xStr = xStr & "'" & agstrSystemdate & "',"     '作成日時
		xStr = xStr & "'" & agstrSessionID & "',"      'セッション
		xStr = xStr & "'" & agstrServerName & "',"     'ｻｰﾊﾞｰ名
		xStr = xStr & "'" & agstrTaishobi & "',"       '対象日
		xStr = xStr & agInsData(0,xRow) & ","          '企業CD
		
		if agInsData(70,xRow) <> "" then
			xStr = xStr & agInsData(70,xRow) & ","         '企業CDL
		end if
		
		xStr = xStr & "'" & agInsData(71,xRow) & "',"  '企業名称L
		xStr = xStr & agInsData(2,xRow) & ","          '店舗CD
		xStr = xStr & "'" & agInsData(3,xRow) & "',"   '店舗名称
		xStr = xStr & "'" & agInsData(72,xRow) & "',"  '企業名称R
		xStr = xStr & agInsData(4,xRow) & ","          '社員CD
		xStr = xStr & "'" & agInsData(5,xRow) & "',"   '社員名称
		xStr = xStr & agInsData(6,xRow) & ","          '社員区分
		xStr = xStr & "'" & Format(agInsData(7,xRow),"YYYYMMDD") & "',"   '年月日
		
		xStr = xStr & agInsData(8,xRow) & ","          '勤務区分

		for xIndex = 0 to 8
			if agInsData(9 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(9 + xIndex * 6,xRow) & "',"          '部署CD1
			end if
			if agInsData(10 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(10 + xIndex * 6,xRow) & "',"          '部署名称1
			end if
			if agInsData(11 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(11 + xIndex * 6,xRow) & "',"          '予定出勤時間1
			end if
			if agInsData(12 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(12 + xIndex * 6,xRow) & "',"          '予定退勤時間1
			end if
			if agInsData(13 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(13 + xIndex * 6,xRow) & "',"          'ｼﾌﾄ出勤時間1
			end if
			if agInsData(14 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(14 + xIndex * 6,xRow) & "',"          'ｼﾌﾄ退勤時間1
			end if
		next
		
		if agInsData(63,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(63,xRow) & ","        '予定表示不可ﾌﾗｸﾞ
		end if
		
		if agInsData(64,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(64,xRow) & ","        'ｼﾌﾄ表示不可ﾌﾗｸﾞ
		end if
		
		xStr = xStr & agInsData(65,xRow) & ","        '予定時間
		xStr = xStr & agInsData(66,xRow) & ","        'シフト時間
		
		
		'金額計算端数によって人件費の計算が異なる
		select case CLng(agInsData(78,xRow))
		case 0	'切上げ
			xStr = xStr & " ROUND(ISNULL(" & agInsData(67,xRow) & ",0) + 0.9,0,1), "
		case 1	'切捨て
			xStr = xStr & " ROUND(ISNULL(" & agInsData(67,xRow) & ",0),0,1), "
		case 2	'四捨五入
			xStr = xStr & "  ROUND(ISNULL(" & agInsData(67,xRow) & ",0),0), "
		end select
		
		xStr = xStr & "'" & agInsData(68,xRow) & "'," '開始時間
		xStr = xStr & "'" & agstrYoteiJikan & "',"    '予定時間表示ﾌﾗｸﾞ
		xStr = xStr & "'" & agInsData(73,xRow) & "',"        '店舗CD表示
		xStr = xStr & "'" & agInsData(74,xRow) & "'," '店舗名称表示
		xStr = xStr & "'" & agInsData(75,xRow) & "',"        '社員CD表示
		xStr = xStr & "'" & agInsData(76,xRow) & "'," '社員名称表示
		
		xStr = xStr & "'" & agInsData(77,xRow) & "'," '勤務区分名称

        xStr = xStr & "'" & agInsData(79,xRow) & "')" '表示用社員CD
		objConn.EXECUTE xStr

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    call csOutputLogTxt(err.number, "afInsData(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if
	next
		
	afInsData = true	'戻値セット
	
end function
%>
<%
function afDelDataHibetu()
'************************************************************************
'*  関数名　　: afDelDataHibetu()
'*  版数　　　: 001
'*  機能概要　: 削除
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'************************************************************************
Dim xStr

on error resume next

	afDelDataHibetu = false	'戻値初期化

	'ワークテーブルDELETE
	xStr = "DELETE FROM SVE_日別ｼﾌﾄ表 " & _
	       "WHERE 作成日時 = '" & agstrSystemdate & "'" & _
	       "  AND SESSIONID = '" & agstrSessionID & "'" & _
           "  AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"

	objConn.EXECUTE xStr
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
        call csOutputLogTxt(err.number, "afDelDataHibetu(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if
	
	afDelDataHibetu = true
	
end function
%>

<%
function afInsDataHibetu()
'************************************************************************
'*  関数名　　: afInsDataHibetu()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim xIdx0
dim agstrTaishobi   '対象日
Dim xIndex

on error resume next

	afInsDataHibetu = false	'戻値初期化
	
	agstrTaishobi = left(agstrNengetuFrom,4) & "年" & CLng(mid(agstrNengetuFrom,6,2)) & "月" & CLng(mid(agstrNengetuFrom,9,2)) & "日(" & Format(agstrNengetuFrom, "AAA")  & ")"
	
	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1
	
		xStr = "INSERT INTO SVE_日別ｼﾌﾄ表 "
		xStr = xStr & "(作成日時,SESSIONID,ｻｰﾊﾞｰ名,対象日,企業CD,"
		if agInsData(50,xRow) <> "" then
			xStr = xStr & "企業CDL,"
		end if
		xStr = xStr & "企業名称L,店舗CD,店舗名称,企業名称R,"
		xStr = xStr & "部署CD,部署名称,社員CD,社員名称,社員区分,年月日,"
		
		if agInsData(9,xRow) <> "" then
			xStr = xStr & "勤務区分, "
		end if
			
		for xIndex = 0 to 8
			if agInsData(10 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "予定出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(11 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "予定退勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ退勤時間" & (xIndex + 1) & ","
			end if
		next
		xStr = xStr & "予定表示不可ﾌﾗｸﾞ,ｼﾌﾄ表示不可ﾌﾗｸﾞ,"
		if agInsData(48,xRow) <> "" then
			xStr = xStr & "予定時間, "
		end if
		xStr = xStr & "ｼﾌﾄ時間,開始時間, "
		xStr = xStr & "店舗CD表示,店舗名称表示,社員CD表示,社員名称表示"
		for xIndex = 0 to 23
			if agInsData(57 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",必要人時_時間別" & (xIndex)
			end if
			if agInsData(58 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",来客予定人数_時間別" & (xIndex)
			end if
			if agInsData(59 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",売上予算_時間別" & (xIndex)
			end if
		next
        xStr = xStr & ", 表示用社員CD"
		xStr = xStr & ")VALUES("
		xStr = xStr & "'" & agstrSystemdate & "',"     '作成日時
		xStr = xStr & "'" & agstrSessionID & "',"      'セッション
		xStr = xStr & "'" & agstrServerName & "',"     'ｻｰﾊﾞｰ名
		xStr = xStr & "'" & agstrTaishobi & "',"       '対象日
		xStr = xStr & agInsData(0,xRow) & ","          '企業CD
		if agInsData(50,xRow) <> "" then
			xStr = xStr & agInsData(50,xRow) & ","         '企業CDL
		end if
		xStr = xStr & "'" & agInsData(51,xRow) & "',"  '企業名称L
		xStr = xStr & agInsData(1,xRow) & ","          '店舗CD
		xStr = xStr & "'" & agInsData(2,xRow) & "',"   '店舗名称
		xStr = xStr & "'" & agInsData(52,xRow) & "',"  '企業名称R
		xStr = xStr & agInsData(3,xRow) & ","          '部署CD
		xStr = xStr & "'" & agInsData(4,xRow) & "',"   '部署名称
		xStr = xStr & agInsData(5,xRow) & ","          '社員CD
		xStr = xStr & "'" & agInsData(6,xRow) & "',"   '社員名称
		xStr = xStr & agInsData(7,xRow) & ","          '社員区分
		xStr = xStr & "'" & Format(agstrNengetuFrom,"YYYYMMDD") & "',"   '年月日
		if agInsData(9,xRow) <> "" then
			xStr = xStr & agInsData(9,xRow) & ","         '勤務区分
		end if		
		for xIndex = 0 to 8
			if agInsData(10 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(10 + xIndex * 4,xRow) & "',"          '予定出勤時間1
			end if
			if agInsData(11 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(11 + xIndex * 4,xRow) & "',"          '予定退勤時間1
			end if
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(12+ xIndex * 4,xRow) & "',"          'ｼﾌﾄ出勤時間1
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(13 + xIndex * 4,xRow) & "',"          'ｼﾌﾄ退勤時間1
			end if
		next
		if agInsData(46,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(46,xRow) & ","      '予定表示不可ﾌﾗｸﾞ
		end if
		if agInsData(47,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(47,xRow) & ","      'ｼﾌﾄ表示不可ﾌﾗｸﾞ
		end if
		if agInsData(48,xRow) <> "" then
			xStr = xStr & agInsData(48,xRow) & ","      '予定時間
		end if
		xStr = xStr & agInsData(49,xRow) & ","			'シフト時間
		xStr = xStr & agInsData(8,xRow) & ","			'開始時間
		xStr = xStr & "'" & agInsData(53,xRow) & "',"   '店舗CD表示
		xStr = xStr & "'" & agInsData(54,xRow) & "',"	'店舗名称表示
		xStr = xStr & "'" & agInsData(55,xRow) & "',"   '社員CD表示
		xStr = xStr & "'" & agInsData(56,xRow) & "'"	'社員名称表示
		for xIndex = 0 to 23
			if agInsData(57 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(57 + xIndex * 3,xRow)           '必要人時_時間別
			end if
			if agInsData(58 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(58 + xIndex * 3,xRow)          '来客予定人数_時間別
			end if
			if agInsData(59 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(59+ xIndex * 3,xRow)          '売上予算_時間別
			end if
		next
        xStr = xStr & ",'" & agInsData(137,xRow) & "'"   '表示用社員CD
		xStr = xStr & ")"
		
		objConn.EXECUTE xStr

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    call csOutputLogTxt(err.number, "afInsDataHibetu(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if
	next
		
	afInsDataHibetu = true	'戻値セット
	
end function
%>

<%

function afSetHituyoNinjiData(apstrKaisiTime, apintBunseki, aplngKigyoCd, apintTenpoCD)
'************************************************************************
'*  関数名　　: afSetHituyoNinjiData() 
'*  版数　　　: 001
'*  機能概要　: 必要人時データセット
'*  引数　　　: apstrKaisiTime 開始時間, apintBunseki 分析時間単位(0:時間 ,1:時分単位)
'*      　　　: aplngKigyoCd   企業CD,   apintTenpoCd 店舗CD
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
	Dim agstrSQL				'検索SQL文
	Dim xLoopIndex
	Dim xJinjiIndex
	
	afSetHituyoNinjiData = false
	
	On Error Resume Next
	
	xLoopIndex = 0
	xJinjiIndex = 0
	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	
	for xLoopIndex = 0 to 23
		if xLoopIndex + CLng(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime)
		end if
		if xLoopIndex = 0 then
			agstrSQL = agstrSQL & " 必要人時_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".人数,0) "
		else
			agstrSQL = agstrSQL & "," & " 必要人時_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".人数,0) "
		end if	
	next
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	for xLoopIndex = 0 to 23
		if xLoopIndex + CLng(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime)
		end if
		
		if CLng(apintBunseki) = 1 then
			agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,部署CD,SUM(人数)/2 人数,年月日 FROM E_日別時間別人員F "
		else
			agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,部署CD,SUM(人数) 人数,年月日 FROM E_日別時間別人員F "
		end if
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex) 

		agstrSQL = agstrSQL & " AND 企業CD = " & aplngKigyoCd
		agstrSQL = agstrSQL & " AND 店舗CD = " & apintTenpoCD
		
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,部署CD,年月日"
		agstrSQL = agstrSQL & "  ) E_日別時間別人員F_" & xJinjiIndex
		agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = E_日別時間別人員F_" & xJinjiIndex & ".企業CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = E_日別時間別人員F_" & xJinjiIndex & ".店舗CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.部署CD = E_日別時間別人員F_" & xJinjiIndex & ".部署CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,9,2) "
	next
	agstrSQL = agstrSQL & " WHERE 作成日時 = '" & agstrSystemdate & "' "
	agstrSQL = agstrSQL & "   AND SESSIONID = '" & agstrSessionID & "' "
    agstrSQL = agstrSQL & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.企業CD = " & aplngKigyoCd
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = " & apintTenpoCD
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetHituyoNinjiData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if

	afSetHituyoNinjiData = true
	
end function
%>
<%
function afSetFotJikanbetuSumData(apstrKaisiTime, aplngKigyoCd, apintTenpoCD)
'************************************************************************
'*  関数名　　: afSetFotJikanbetuSumData() 
'*  版数　　　: 001
'*  機能概要　: 合計ﾌｯﾀｰ(来客予定人数・売上予算(千円))データセット
'*  引数　　　: apstrKaisiTime 開始時間
'*      　　　: aplngKigyoCd   企業CD,   apintTenpoCd 店舗CD
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
	Dim agstrSQL				'検索SQL文
	Dim xLoopIndex
	Dim xJinjiIndex
	
	afSetFotJikanbetuSumData = false
	
	On Error Resume Next

	xLoopIndex = 0
	xJinjiIndex = 0
	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	
	for xLoopIndex = 0 to 23
	
		if xLoopIndex + CLng(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime)
		end if
		
		if xLoopIndex = 0 then
			agstrSQL = agstrSQL & " 来客予定人数_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".客数,0) "
		else
			agstrSQL = agstrSQL & "," & " 来客予定人数_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".客数,0) "
		end if	
		
		agstrSQL = agstrSQL & "," & " 売上予算_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".金額,0) "
	next
	
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	
	for xLoopIndex = 0 to 23
	
		if xLoopIndex + CLng(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + CLng(apstrKaisiTime)
		end if
		
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,MAX(客数) 客数,MAX(金額) 金額,年月日 FROM "
		agstrSQL = agstrSQL & " (SELECT 企業CD,店舗CD,部署CD,SUM(客数) 客数,SUM(金額) 金額,時間,年月日 FROM E_日別時間別人員F "
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,部署CD,時間,年月日) E_日別時間別人員F "
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex)
		
		agstrSQL = agstrSQL & " AND 企業CD = " & aplngKigyoCd
		agstrSQL = agstrSQL & " AND 店舗CD = " & apintTenpoCD
		agstrSQL = agstrSQL & " AND 年月日 = '" & agstrNengetuFrom & "'"
		
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,年月日 ) E_日別時間別人員F_" & xJinjiIndex
		agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = E_日別時間別人員F_" & xJinjiIndex & ".企業CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = E_日別時間別人員F_" & xJinjiIndex & ".店舗CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,9,2) "
	next
	agstrSQL = agstrSQL & " WHERE 作成日時 = '" & agstrSystemdate & "' "
	agstrSQL = agstrSQL & "   AND SESSIONID = '" & agstrSessionID & "' "
    agstrSQL = agstrSQL & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
	
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.企業CD = " & aplngKigyoCd
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = " & apintTenpoCD
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetFotJikanbetuSumData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if

	afSetFotJikanbetuSumData = true
	
end function
%>
<%
function afSetFotTenpoSumData(aplngKigyoCd, apintTenpoCD, apintHasuFlg)
'************************************************************************
'*  関数名　　: afSetFotTenpoSumData() 
'*  版数　　　: 001
'*  機能概要　: 合計ﾌｯﾀｰ(来客予定人数、売上予算、人件費)データセット
'*  引数　　　: aplngKigyoCd   企業CD,   apintTenpoCd 店舗CD
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'************************************************************************
Dim agstrSQL				'検索SQL文
Dim xWhereFlg
	
	afSetFotTenpoSumData = false
	xWhereFlg = 0

On Error Resume Next


	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.来客予定人数 = ISNULL(A_日別売上予算F.客数,0), "
	agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.売上予算_合計 = ISNULL(A_日別売上予算F.金額,0), "
	'金額端数フラグ
	select case apintHasuFlg
		case 0	'切上げ
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0) + 0.9,0,1) "
		case 1	'切捨て
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0),0,1) "
		case 2	'四捨五入
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0),0) "
	end select
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	agstrSQL = agstrSQL & " LEFT JOIN A_日別売上予算F "
	agstrSQL = agstrSQL & "   ON SVE_日別ｼﾌﾄ表.企業CD = A_日別売上予算F.企業CD "
	agstrSQL = agstrSQL & "  AND SVE_日別ｼﾌﾄ表.店舗CD = A_日別売上予算F.店舗CD "
	agstrSQL = agstrSQL & "  AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(A_日別売上予算F.売上日,1,4) + SUBSTRING(A_日別売上予算F.売上日,6,2) + SUBSTRING(A_日別売上予算F.売上日,9,2) "
	agstrSQL = agstrSQL & " LEFT JOIN ( SELECT 企業CD, 店舗CD, 年月日, SUM(人件費_計) 人件費_計 "
	agstrSQL = agstrSQL & "	              FROM ( SELECT E_人員配置F.企業CD "
	agstrSQL = agstrSQL & "                           , E_人員配置F.店舗CD "
	agstrSQL = agstrSQL & "                           , E_人員配置F.社員CD "
	agstrSQL = agstrSQL & "                           , E_人員配置F.年月日 "
	'人件費
	if (CStr(Session("wk_ComType")) <> CON_TENPO) then
	'店舗ログイン以外の場合は、人件費を表示
		agstrSQL = agstrSQL & "                       , SUM(人件費) "
		agstrSQL = agstrSQL & "                         + "
		agstrSQL = agstrSQL & "                         CASE WHEN ISNULL(当日労働時間,0) <> 0 "
		agstrSQL = agstrSQL & "                              THEN ISNULL( CASE WHEN E_人員配置F.年月日 = MAX(実績月末日) "
		agstrSQL = agstrSQL & "                                                THEN MAX(月末人件費) "
		agstrSQL = agstrSQL & "                                                ELSE MAX(日割人件費) "
		agstrSQL = agstrSQL & "                                           END "
		agstrSQL = agstrSQL & "                                           * ( SUM(E_人員配置F.労働時間)/当日労働時間 ) "
		agstrSQL = agstrSQL & "                                          , 0) "
		agstrSQL = agstrSQL & "	                             ELSE ISNULL( CASE WHEN E_人員配置F.年月日 = MAX(実績月末日) "
		agstrSQL = agstrSQL & "                                                THEN MAX(月末人件費) "
		agstrSQL = agstrSQL & "                                                ELSE MAX(日割人件費) "
		agstrSQL = agstrSQL & "                                           END "
		agstrSQL = agstrSQL & "                                          , 0) "
		agstrSQL = agstrSQL & "	                        END AS 人件費_計 "
	else
	'店舗ログインの場合は、条件により人件費は0を表示
		agstrSQL = agstrSQL & "                       , CASE WHEN M_社員.給与区分 = 2 AND VM_店舗別勤怠設定.人件費表示時給者=0 THEN 0 "
		agstrSQL = agstrSQL & "                              WHEN M_社員.給与区分 = 1 AND VM_店舗別勤怠設定.人件費表示日給者=0 THEN 0 "
		agstrSQL = agstrSQL & "                              WHEN M_社員.給与区分 = 0 AND VM_店舗別勤怠設定.人件費表示月給者=0 THEN 0 "
		agstrSQL = agstrSQL & "                              ELSE SUM(人件費) "
		agstrSQL = agstrSQL & "                                   + "
		agstrSQL = agstrSQL & "                                   CASE WHEN ISNULL(当日労働時間,0) <> 0 "
		agstrSQL = agstrSQL & "                                        THEN ISNULL( CASE WHEN E_人員配置F.年月日 = MAX(実績月末日) "
		agstrSQL = agstrSQL & "                                                          THEN MAX(月末人件費) "
		agstrSQL = agstrSQL & "                                                          ELSE MAX(日割人件費) "
		agstrSQL = agstrSQL & "                                                     END "
		agstrSQL = agstrSQL & "                                                     * (SUM(E_人員配置F.労働時間)/当日労働時間) "
		agstrSQL = agstrSQL & "                                                    , 0) "
		agstrSQL = agstrSQL & "	                                       ELSE ISNULL( CASE WHEN E_人員配置F.年月日 = MAX(実績月末日) "
		agstrSQL = agstrSQL & "                                                          THEN MAX(月末人件費) "
		agstrSQL = agstrSQL & "                                                          ELSE MAX(日割人件費) "
		agstrSQL = agstrSQL & "                                                     END "
		agstrSQL = agstrSQL & "                                                    , 0) "
		agstrSQL = agstrSQL & "                                   END "
		agstrSQL = agstrSQL & "                         END AS 人件費_計 "
	end if
	agstrSQL = agstrSQL & "                       FROM (SELECT E_人員配置F.*, 実績月末日, 月末人件費, 日割人件費 "
	agstrSQL = agstrSQL & "                               FROM E_人員配置F "
	agstrSQL = agstrSQL & "                              INNER JOIN SVE_日別ｼﾌﾄ表 "
	agstrSQL = agstrSQL & "                                 ON E_人員配置F.企業CD = SVE_日別ｼﾌﾄ表.企業CD "
	agstrSQL = agstrSQL & "                                AND E_人員配置F.社員CD = SVE_日別ｼﾌﾄ表.社員CD "
	agstrSQL = agstrSQL & "                                AND SVE_日別ｼﾌﾄ表.作成日時 = '" & agstrSystemdate & "' "
	agstrSQL = agstrSQL & "                                AND SVE_日別ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & "                                AND SVE_日別ｼﾌﾄ表.ｻｰﾊﾞｰ名 = '" & agstrServerName & "' "
	agstrSQL = agstrSQL & "                                AND SVE_日別ｼﾌﾄ表.企業CD = " & aplngKigyoCd
	agstrSQL = agstrSQL & "                                AND SVE_日別ｼﾌﾄ表.店舗CD = " & apintTenpoCD
	agstrSQL = agstrSQL & "                               LEFT JOIN E_月給人件費F "
	agstrSQL = agstrSQL & "                                 ON E_月給人件費F.企業CD = E_人員配置F.企業CD "
	agstrSQL = agstrSQL & "                                AND E_月給人件費F.社員CD = E_人員配置F.社員CD "
	agstrSQL = agstrSQL & "                                AND E_人員配置F.年月日 >=E_月給人件費F.月度開始日 "
	agstrSQL = agstrSQL & "                                AND E_人員配置F.年月日 <=E_月給人件費F.月度終了日 "
	agstrSQL = agstrSQL & "                            ) AS E_人員配置F "
	agstrSQL = agstrSQL & "                       LEFT JOIN (SELECT 企業CD, 社員CD, 年月日, SUM(労働時間) AS 当日労働時間 "
	agstrSQL = agstrSQL & "                                    FROM E_人員配置F "
	agstrSQL = agstrSQL & "                                   GROUP BY 企業CD,年月日,社員CD "
	agstrSQL = agstrSQL & "                                 ) AS 当日配置"
	agstrSQL = agstrSQL & "                         ON 当日配置.企業CD = E_人員配置F.企業CD "
	agstrSQL = agstrSQL & "                        AND 当日配置.社員CD = E_人員配置F.社員CD "
	agstrSQL = agstrSQL & "                        AND 当日配置.年月日 = E_人員配置F.年月日 "
	agstrSQL = agstrSQL & "                       LEFT JOIN VM_店舗別勤怠設定 "
	agstrSQL = agstrSQL & "                         ON E_人員配置F.企業CD = VM_店舗別勤怠設定.企業CD "
	agstrSQL = agstrSQL & "                        AND E_人員配置F.店舗CD = VM_店舗別勤怠設定.店舗CD "
	agstrSQL = agstrSQL & "                      INNER JOIN M_社員 "
	agstrSQL = agstrSQL & "                         ON E_人員配置F.企業CD = M_社員.企業CD "
	agstrSQL = agstrSQL & "                        AND E_人員配置F.社員CD = M_社員.社員CD "
	If agintJugyoinKbn = 0 Then
	'社員
		agstrSQL = agstrSQL & "                  WHERE M_社員.社員区分 = " & agintJugyoinKbn
		xWhereFlg = 1
	End If
	If agintJugyoinKbn = 1 Then
	'PA
		agstrSQL = agstrSQL & "                  WHERE M_社員.社員区分 <> 0 "
		xWhereFlg = 1
	End If
	if (xWhereFlg = 0) then
		agstrSQL = agstrSQL & "                  WHERE "
	else
		agstrSQL = agstrSQL & "                    AND "
	end if
	agstrSQL = agstrSQL & "                            E_人員配置F.企業CD = " & aplngKigyoCd
	agstrSQL = agstrSQL & "                        AND E_人員配置F.店舗CD = " & apintTenpoCD
	if (agstrSyainCd <> "")  then
		agstrSQL = agstrSQL & "                    AND E_人員配置F.社員CD = " & aplngNaibuSyainCd
	end if
	agstrSQL = agstrSQL & "                      GROUP BY E_人員配置F.企業CD, E_人員配置F.店舗CD, E_人員配置F.年月日, E_人員配置F.社員CD, 当日配置.当日労働時間 "
	agstrSQL = agstrSQL & "                             , M_社員.給与区分, VM_店舗別勤怠設定.人件費表示時給者, VM_店舗別勤怠設定.人件費表示日給者, VM_店舗別勤怠設定.人件費表示月給者 "
	agstrSQL = agstrSQL & "                     ) E_人員配置F_sum "
	agstrSQL = agstrSQL & "              GROUP BY 企業CD,店舗CD,年月日 "
	agstrSQL = agstrSQL & "           ) E_人員配置F "
	agstrSQL = agstrSQL & "   ON SVE_日別ｼﾌﾄ表.企業CD = E_人員配置F.企業CD "
	agstrSQL = agstrSQL & "  AND SVE_日別ｼﾌﾄ表.店舗CD = E_人員配置F.店舗CD "
	agstrSQL = agstrSQL & "  AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_人員配置F.年月日,1,4) + SUBSTRING(E_人員配置F.年月日,6,2) + SUBSTRING(E_人員配置F.年月日,9,2) "
    agstrSQL = agstrSQL & " WHERE 作成日時 = '" & agstrSystemdate & "' "
	agstrSQL = agstrSQL & "   AND SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & "   AND ｻｰﾊﾞｰ名 = '" & agstrServerName & "' "
	agstrSQL = agstrSQL & "   AND SVE_日別ｼﾌﾄ表.企業CD = " & aplngKigyoCd
	agstrSQL = agstrSQL & "   AND SVE_日別ｼﾌﾄ表.店舗CD = " & apintTenpoCD

	objConn.EXECUTE agstrSQL
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetFotTenpoSumData(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if	

	afSetFotTenpoSumData = true
	
end function
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*            : Rev 15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'************************************************************************
Dim xCnt

    '----------------------------------------------
    '　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
    '----------------------------------------------

 	'出力パターン
	if (agintSearch = 0) then
	'日別
		apstrSQL = "SELECT *"
		apstrSQL = apstrSQL & "," & cfConvertDecimalToSexagesimalSql("SVE_日別ｼﾌﾄ表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
		apstrSQL = apstrSQL & "," & cfConvertDecimalToSexagesimalSql("SVE_日別ｼﾌﾄ表.予定時間","予定時間_60")
		apstrSQL = apstrSQL & ",RIGHT('00000000' + CONVERT(Varchar,SVE_日別ｼﾌﾄ表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVE_日別ｼﾌﾄ表.店舗CD), 4) AS 改ページキー "
		apstrSQL = apstrSQL & ",SVE_日別ｼﾌﾄ表.開始時間 AS ﾌｯﾀｰ用開始時間"
        apstrSQL = apstrSQL & "," & agstrYoteiJikan & " AS 予定時間表示可否 "
		apstrSQL = apstrSQL & ",ISNULL(VM_店舗別勤怠設定.時間表示方法,1) AS 時間表示方法"
		apstrSQL = apstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
		apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 ON "
		apstrSQL = apstrSQL & "      SVE_日別ｼﾌﾄ表.企業CD = VM_店舗別勤怠設定.企業CD  "
		apstrSQL = apstrSQL & " AND  SVE_日別ｼﾌﾄ表.店舗CD = VM_店舗別勤怠設定.店舗CD  "
		apstrSQL = apstrSQL & " LEFT JOIN M_店舗部署設定 ON "
		apstrSQL = apstrSQL & "      SVE_日別ｼﾌﾄ表.企業CD = M_店舗部署設定.企業CD  "
		apstrSQL = apstrSQL & " AND  SVE_日別ｼﾌﾄ表.店舗CD = M_店舗部署設定.店舗CD  "
		apstrSQL = apstrSQL & " AND  SVE_日別ｼﾌﾄ表.部署CD = M_店舗部署設定.部署CD  "
		apstrSQL = apstrSQL & " WHERE SVE_日別ｼﾌﾄ表.作成日時 = '" & agstrSystemdate & "'"
		apstrSQL = apstrSQL & "   AND SVE_日別ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "'"
		apstrSQL = apstrSQL & "   AND SVE_日別ｼﾌﾄ表.ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
		apstrSQL = apstrSQL & " ORDER BY "		
        apstrSQL = apstrSQL & "    SVE_日別ｼﾌﾄ表.企業CD"
        apstrSQL = apstrSQL & "   ,SVE_日別ｼﾌﾄ表.店舗CD"
        apstrSQL = apstrSQL & "   ,CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN M_店舗部署設定.部署表示順"
        apstrSQL = apstrSQL & "    ELSE 0 END"
        apstrSQL = apstrSQL & "   ,SVE_日別ｼﾌﾄ表.部署CD"
        apstrSQL = apstrSQL & "   ,社員区分,表示用社員CD"
	else
	'従業員別
		apstrSQL = "SELECT *"
		apstrSQL = apstrSQL & "," & cfConvertDecimalToSexagesimalSql("SVE_従業員別ｼﾌﾄ表.ｼﾌﾄ時間","ｼﾌﾄ時間_60")
		apstrSQL = apstrSQL & "," & cfConvertDecimalToSexagesimalSql("SVE_従業員別ｼﾌﾄ表.予定時間","予定時間_60")
		apstrSQL = apstrSQL & ", RIGHT('00000000' + CONVERT(Varchar,SVE_従業員別ｼﾌﾄ表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVE_従業員別ｼﾌﾄ表.店舗CD), 4) + RIGHT('00000000' + CONVERT(Varchar,社員CD), 8) AS 改ページキー "
		apstrSQL = apstrSQL & "," & agstrYoteiJikan & " AS 予定時間表示可否 "
		apstrSQL = apstrSQL & ",ISNULL(VM_店舗別勤怠設定.時間表示方法,1) AS 時間表示方法"
		apstrSQL = apstrSQL & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = CONVERT(varchar(10), CONVERT(datetime, SVE_従業員別ｼﾌﾄ表.[年月日]), 111))"
		apstrSQL = apstrSQL & "      THEN '2'"
		apstrSQL = apstrSQL & "      WHEN CAST(DATEPART(w, CAST(SVE_従業員別ｼﾌﾄ表.[年月日] AS DATETIME)) AS VARCHAR) = '1'"
		apstrSQL = apstrSQL & "      THEN '2'"
		apstrSQL = apstrSQL & "      WHEN CAST(DATEPART(w, CAST(SVE_従業員別ｼﾌﾄ表.[年月日] AS DATETIME)) AS VARCHAR) = '7'"
		apstrSQL = apstrSQL & "      THEN '1'"
		apstrSQL = apstrSQL & "      ELSE '0'"
		apstrSQL = apstrSQL & " END AS 曜日区分"
		apstrSQL = apstrSQL & " FROM SVE_従業員別ｼﾌﾄ表 "
		apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 ON "
		apstrSQL = apstrSQL & "      SVE_従業員別ｼﾌﾄ表.企業CD = VM_店舗別勤怠設定.企業CD  "
		apstrSQL = apstrSQL & " AND  SVE_従業員別ｼﾌﾄ表.店舗CD = VM_店舗別勤怠設定.店舗CD  "
		apstrSQL = apstrSQL & " WHERE SVE_従業員別ｼﾌﾄ表.作成日時 = '" & agstrSystemdate & "'"
		apstrSQL = apstrSQL & "   AND SVE_従業員別ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "'"
		apstrSQL = apstrSQL & "   AND SVE_従業員別ｼﾌﾄ表.ｻｰﾊﾞｰ名 = '" & agstrServerName & "'"
		apstrSQL = apstrSQL & " ORDER BY SVE_従業員別ｼﾌﾄ表.企業CD,SVE_従業員別ｼﾌﾄ表.店舗CD,社員区分,表示用社員CD,年月日"
	end if       


    '帳票データの存在チェック
    xResult = csIsReportDataExist(apstrSQL, False)
    Select Case xResult
        Case SQL_NG
            'SQLエラー
            Call asErrorHTML(SQL_NG)
            Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
            Exit Function
        Case SQL_DATA_NONE
            'データ無し
            apintError = SQL_DATA_NONE
            Call asErrorHTML(SQL_DATA_NONE)
            Exit Function
    End Select

    afCreateSQL = True


End function
%>
<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	
	if (agintSearch = 0) then
	'日別
		xobjSvf.pLayoutFileName = "ter070_1.xml"
	else
	'従業員別
		xobjSvf.pLayoutFileName = "ter070_2.xml"
	end if
	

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
			SubPdfWin = window.open('../ter070/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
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
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.6.20 新規作成 by 佐藤
'*  　　　　　: Rev15.8.20 No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case 1
		xMsg = "該当する社員が存在しませんでした"
	
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002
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
<html>
<body>
  <form name="frmMeisai">
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><span style="color: red"><strong><%=xMsg%><strong></span></td></tr>
	</table>
  </form>

<script language="javascript">
<!--
		$("#idJyugyoinName").text('<%= agstrSyainNm %>');
//-->
</script>
</body>
</html>
<%	

end sub
%>
