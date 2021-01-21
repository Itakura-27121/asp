<%@  language="VBScript" %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->

<!--#INCLUDE FILE="../../tg/common/ajax_execute_Furikae.asp"-->
<!--#INCLUDE FILE="../../tg/common/vbs_vbscript_furikae.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        : 
'*  更新履歴    : 2002/01/23 Ver 001 版数を001とする  by 高松
'*              : 2005/04/06 Ver 002 配送センター対応  by toho大森
'*              : 2005/04/17 Ver 003 科目対応  by toho大森
'*              : 2005/06/09 Ver 004 確定処理(振替数量・金額・単価)バグ対応  by toho大森
'*              : 2013/10/10 Ver 005 振替元科目対応、経費条件による場合分け対応 by minenaga
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agintRcdNum					'レコードナンバー
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索結果データ
Dim agblnResultFlg				'検索結果フラグ
Dim agintHyoujiKensu			'検索結果の1ページ表示件数
Dim agintKensakuHoukou			'検索方向

Dim agstrTblJidoSeisanData()    '自動生産
Dim aglngTblJidoSeisanCount     '自動生産

Dim aglngKigyoCd				'企業コード
Dim aglngTenpoCd                '店舗コード
Dim agintTenpoKBN				'店舗区分

Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrGetudo				    '月度
Dim agstrKessanD				'決算日

Dim agstrKonSimeYMD				'今回締日
Dim agstrKonYM					'今回年月
Dim agstrZenSimeYMD				'前回締日
Dim agstrZenYM					'前回年月
Dim agstrJikaiSimeYMD			'次回締日
Dim agstrJikaiYM				'次回年月
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO

Dim agstrShimeNengetsu          '在庫締年月
Dim agstrTaisyoubiFrom          '対象日(From)
Dim agstrTaisyoubiTo            '対象日(To)

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrWKDate					'WKファイル作成日付・時刻
Dim agstrKosinDate              'ファイル更新日付・時刻

Dim agobjRS		                'RecordSetオブジェクト

Dim agintAllCnt					'ﾁｪｯｸ全件数
Dim agintPageCnt				'ﾁｪｯｸ件数

Dim agResWKTime

Dim agstrKeihiKubun             '経費科目計上区分
Dim agstrTankaKubun             '単価計算区分2

Dim apstrZaikoShimeJyokyoYM     '在庫締状況年月
Dim apstrZaikoShimeJyokyoStatus '在庫締状況ｽﾃｰﾀｽ

%>
<html>
<head>
    <meta http-equiv="Content-Type" content="text/html; charset=x-sjis">
    <meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
    <link rel="StyleSheet" type="text/css" href="<%=GG_STYLESHEET%>">
</head>
<%
	'メイン
	call asMain

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if Not(cfConnectDatabase) then
		asErrorHTML_DATA(99)
	end if

	agResWKTime=Format(NOW,"yyyy/mm/dd") &" "& Format(NOW,"hh:nn:ss")
	
	'変数にセット
	call asDataSet
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if afGetHiduke=false then
		exit sub
	end if
	
	'在庫締状況チェック
	If afCheckZaikoShimeJyokyo(Trim(CStr(Request("hidPhase")))) = False Then
		Exit Sub
	End If
	
	'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
	if afGetZaikoControl=false then
		exit sub
	end if
	
	'WKファイル登録・更新処理
	if Request("hidPhase") <> "" then
		if afWkKosin = false then
			exit sub
		end if
	end if

	select case Request("hidPhase")
	case "","1"		
		'店舗ﾃﾞｰﾀ取得
		if afGetTenpo = false then
			exit sub
		end if
		
		'明細表示
		call asMeisaiHTML
	case else
		'操作監視履歴作成処理－検索実行時にログ作成
		call cfSrchWriteLog(false,agResWKTime)
		'ファイル登録・更新処理
		if afDataTouroku = true then
			asErrorHTML_DATA(1)
		end if
		call cfSrchWriteEndLog(false,agResWKTime)	
	end select
	
	call asEditJAVA

End sub
%>
<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*            : Rev 21.1.21 在庫締状況変数追加 by 鈴木
'************************************************************************
	'変数にセット
	
	'表示件数
	if Request("hidHyoujiKensu") <> "" then
		agintHyoujiKensu = Request("hidHyoujiKensu")
	else
		agintHyoujiKensu = 10
	end if

	'企業コード
	aglngKigyoCd = Session("wk_ComCD")
	
	'店舗コード
	aglngTenpoCd   = Session("wk_BrcCD")

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'WKファイル作成日付・時刻
	agstrWKDate = Request("hidWKDate")
	
	'ﾁｪｯｸ全件数
	if Request("hidAllCnt") = ""  then
		agintAllCnt = 0
	else
		agintAllCnt = Request("hidAllCnt")
	end if
	
	'在庫締状況
	apstrZaikoShimeJyokyoYM     = Trim(CStr(Request("hidZaikoShimeJyokyoYM")))
	apstrZaikoShimeJyokyoStatus = Trim(CStr(Request("hidZaikoShimeJyokyoStatus")))
	
	'ﾁｪｯｸ件数
	agintPageCnt = 0

End sub
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSQL		'SQL文

	afGetTenpo = false	

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSQL,agintTenpoKBN,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		asErrorHTML_DATA(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>
<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSQL = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agintGetudoFlg = apstrData(3,0)	              '月度ﾌﾗｸﾞ
	
	'月度を検索
	agstrGetudo = "0000/00"
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	
	afGetHiduke = true

End function
%>
<%
function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 締日・年月取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	Dim apstrYM					'在庫F(年月)
	
	afGetZaikoControl = false 
	
	apstrSQL = " SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(0)
		exit function
	end select
	
	agstrShimeNengetsu=apstrData(0,0)
	'今回年月
	if isnull(apstrData(0,0)) or apstrData(0,0) = "" then
		apstrY = Datepart("yyyy",Dateadd("m",-1,agstrGetudo & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",-1,agstrGetudo & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	else
		apstrY = Datepart("yyyy",Dateadd("m",1,apstrData(0,0) & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrData(0,0) & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	end if
	agstrKonYM = apstrYM
	'今回締日
	call csGetGetudoDate(agstrKonYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrKonSimeYMD = agstrDate_T
	
	'前回年月
	apstrY = Datepart("yyyy",Dateadd("m",-1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",-1,apstrYM & "/01")),2)
	agstrZenYM = apstrY & "/" & apstrM
	'前回締日
	call csGetGetudoDate(agstrZenYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrZenSimeYMD = agstrDate_T
	
	'次回年月
	apstrY = Datepart("yyyy",Dateadd("m",1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrYM & "/01")),2)
	agstrJikaiYM = apstrY & "/" & apstrM
	'次回締日
	call csGetGetudoDate(agstrJikaiYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	agstrJikaiSimeYMD = agstrDate_T

	'単純に在庫締年月を取得
'   select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,false)
'    case SQL_NG
	'ｴﾗｰ
'        call asErrorHTML(SQL_NG)
 '       exit function
'    case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
'        agstrShimeNengetsu = ""
'    end select
	
	afGetZaikoControl = true

End function
%>
<%
sub afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: sub afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanD,agintGetudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanD,agintGetudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanD,agintGetudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanD,agintGetudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

end sub
%>
<%
function afChkKakutei()
'************************************************************************
'*  関数名　　: function afChkKakutei() 
'*  版数　　　: 001
'*  機能概要　: 確定指定チェック処理
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim aplngKensu              '件数
	
	afChkKakutei = false 
	
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT ID " 
	apstrSQL = apstrSQL & "FROM   WG_本部振替未確定一覧 "
	apstrSQL = apstrSQL & "WHERE  企業CD = " & aglngKigyoCd & " AND" 
	apstrSQL = apstrSQL & "       SESSIONID = '" & SESSION.SessionID & "' AND" 
	apstrSQL = apstrSQL & "       作成日時 = '" & agstrWKDate & "' AND" 
	apstrSQL = apstrSQL & "       確定指定 = 1 "

	Select Case cfMkArraySearchData(apstrSQL,aplngKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end select
	
	if aplngKensu <= 0 then
		call asErrorHTML_DATA(2)
		exit function
	end if
	
	afChkKakutei = true

End function

Function afCheckZaikoShimeJyokyo(vPhase)
'************************************************************************
'*  関数名    : Function afCheckZaikoShimeJyokyo() 
'*  機能概要  : 在庫締状況のチェック処理
'*  引数      : vPhase チェックタイミング（空文字:初期画面表示時、1:ページ遷移時、2:確定押下直後、3:確定コミット前）
'*  戻り値    : True:成功、False:失敗
'*  備考      : 
'*  更新履歴  : Rev 21.1.21 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xKensu
	Dim xData()
	
	afCheckZaikoShimeJyokyo = False 
	
	'ページ遷移時、改めての取得は不要
	If vPhase = "1" Then
		afCheckZaikoShimeJyokyo = True
		Exit Function
	End If
	
	'在庫締状況取得
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xKensu, xData, False)
		Case SQL_NG
			Call asErrorHTML_DATA(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE '在庫ｺﾝﾄﾛｰﾙ無し
			call asErrorHTML(0)
			Exit Function
	End Select
	
	'処理タイミングに応じたチェック実施
	Select Case vPhase
		Case ""
			apstrZaikoShimeJyokyoYM     = CStr(xData(1, 0))
			apstrZaikoShimeJyokyoStatus = CStr(xData(2, 0))
			'初期表示時、締処理中の場合はNG
			If apstrZaikoShimeJyokyoStatus = "1" Then
				Call csOutputLogTxt(err.number, "afCheckZaikoShimeJyokyo(meisai.asp):在庫締処理中です。時間をおいて再度実行してください。", "Error", "ggf010")
				Call asErrorHTML_DATA(5)
				Exit Function
			End If
		Case Else
			'確定処理前の場合、前回状況と異なる場合はNG
			If (apstrZaikoShimeJyokyoYM <> CStr(xData(1, 0))) Or (apstrZaikoShimeJyokyoStatus <> CStr(xData(2, 0))) Then
				Call csOutputLogTxt(err.number, "afCheckZaikoShimeJyokyo(meisai.asp):在庫締処理中のため確定処理を行えませんでした。時間をおいて再度実行してください。", "Error", "ggf010")
				Call asErrorHTML_DATA(6)
				Exit Function
			End If
	End Select
	
	'処理成功
	afCheckZaikoShimeJyokyo = True

End Function

function asMeisaiHTML()
'************************************************************************
'*  関数名　　: function asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*  　　　　　: 2005/04/17 Ver 003 科目対応  by toho大森
'************************************************************************
	Dim apstrSQL			'SQL文字列

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	if agintKensakuHoukou = 0 then
	
		'WKファイル作成日付取得(yyyy/mm/dd hh:mm:ss)
		agstrWKDate=cfSetDatetime()
	
		'DB接続
'		call cfConnectDatabase
	
		apstrSQL = ""
		apstrSQL = apstrSQL & "INSERT INTO WG_本部振替未確定一覧 ("
		apstrSQL = apstrSQL & "      企業CD,"
		apstrSQL = apstrSQL & "      SESSIONID,"
		apstrSQL = apstrSQL & "      作成日時,"
		apstrSQL = apstrSQL & "      確定指定,"
		apstrSQL = apstrSQL & "      振替日,"
		apstrSQL = apstrSQL & "      納品日,"
		apstrSQL = apstrSQL & "      振替先店舗CD,"
		apstrSQL = apstrSQL & "      振替先店舗名称,"
		apstrSQL = apstrSQL & "      振替先部門CD,"
		apstrSQL = apstrSQL & "      振替先部門名称,"
		apstrSQL = apstrSQL & "      振替元店舗CD,"
		apstrSQL = apstrSQL & "      振替元店舗名称,"
		apstrSQL = apstrSQL & "      発注金額,"
'		apstrSQL = apstrSQL & "      発注日) "
		'科目追加
		apstrSQL = apstrSQL & "      発注日,"
		apstrSQL = apstrSQL & "      科目CD, "
		apstrSQL = apstrSQL & "      科目名称"
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----START
		apstrSQL = apstrSQL & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称,振替伝票番号 "
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----END
		apstrSQL = apstrSQL & ") "

		'H_発注FからG_入荷予定Fへ変更
'        apstrSQL = apstrSQL & "SELECT "
'        apstrSQL = apstrSQL & "       H_発注F.企業CD,"
'        apstrSQL = apstrSQL & "'" & SESSION.SessionID & "' AS SESSIONID,"
'        apstrSQL = apstrSQL & "'" & agstrWKDate & "' AS 作成日時,"
'        apstrSQL = apstrSQL & "       0 AS 確定指定,"
'        apstrSQL = apstrSQL & "       ISNULL(VG_振替日.振替日,H_発注F.納品日),"
'        apstrSQL = apstrSQL & "       H_発注F.納品日,"
'        apstrSQL = apstrSQL & "       H_発注F.店舗CD         AS 振替先店舗CD,"
'        apstrSQL = apstrSQL & "       M_店舗.店舗名称        AS 振替先店舗名称,"
'        apstrSQL = apstrSQL & "       H_発注F.部門CD         AS 振替先部門CD,"
'        apstrSQL = apstrSQL & "       VM_部門.部門名称       AS 振替先部門名称,"
'        apstrSQL = apstrSQL & "       H_発注F.本部配送部門CD AS 振替元店舗CD,"
'        apstrSQL = apstrSQL & "       M_配送店舗.店舗名称    AS 振替元店舗名称,"
'        apstrSQL = apstrSQL & "       SUM(H_発注F.発注金額)  AS 発注金額,"
'        apstrSQL = apstrSQL & "       H_発注F.発注日 "
'        apstrSQL = apstrSQL & "FROM ((((((H_発注F"
'        apstrSQL = apstrSQL & "  INNER JOIN M_店舗 ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = M_店舗.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.店舗CD = M_店舗.店舗CD))"
'        apstrSQL = apstrSQL & "  INNER JOIN (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 UNION"
'        apstrSQL = apstrSQL & "              SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗) VM_部門 ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = VM_部門.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.店舗CD = VM_部門.店舗CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.部門CD = VM_部門.部門CD))"
'        apstrSQL = apstrSQL & "  INNER JOIN (SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗) M_配送店舗 ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = M_配送店舗.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.本部配送部門CD = M_配送店舗.店舗CD))"
'        apstrSQL = apstrSQL & "  LEFT JOIN (SELECT * FROM G_振替F) AS VG_振替F ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = VG_振替F.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.店舗CD = VG_振替F.振替先店舗CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.部門CD = VG_振替F.振替先部門CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.本部配送部門CD = VG_振替F.振替元店舗CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.企業食材CD = VG_振替F.企業食材CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.発注日 = VG_振替F.発注日 AND"
'        apstrSQL = apstrSQL & "         H_発注F.納品日 = VG_振替F.納品日)) "
'        apstrSQL = apstrSQL & "  LEFT JOIN (SELECT 企業CD,振替先店舗CD,振替先部門CD,振替元店舗CD,発注日,納品日,振替日 FROM G_振替F"
'        apstrSQL = apstrSQL & "             GROUP BY 企業CD,振替先店舗CD,振替先部門CD,振替元店舗CD,発注日,納品日,振替日) AS VG_振替日 ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = VG_振替日.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.店舗CD = VG_振替日.振替先店舗CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.部門CD = VG_振替日.振替先部門CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.本部配送部門CD = VG_振替日.振替元店舗CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.発注日 = VG_振替日.発注日 AND"
'        apstrSQL = apstrSQL & "         H_発注F.納品日 = VG_振替日.納品日)) "
'        apstrSQL = apstrSQL & "  INNER JOIN (SELECT * FROM M_企業食材 WHERE 本部入数 > 0) AS VM_企業食材 ON"
'        apstrSQL = apstrSQL & "        (H_発注F.企業CD = VM_企業食材.企業CD AND"
'        apstrSQL = apstrSQL & "         H_発注F.企業食材CD = VM_企業食材.企業食材CD))"
'        apstrSQL = apstrSQL & "WHERE    H_発注F.企業CD =" & aglngKigyoCd & " AND "
'        Select Case agintTenpoKBN
'        Case "0"   '店舗区分が「店舗」
'            apstrSQL = apstrSQL & "     H_発注F.店舗CD =" & aglngTenpoCd & " AND "
'        Case "2"   '店舗区分が「配送部門」
'            apstrSQL = apstrSQL & "    (H_発注F.店舗CD =" & aglngTenpoCd & " OR "
'            apstrSQL = apstrSQL & "     H_発注F.本部配送部門CD =" & aglngTenpoCd & ") AND "
'        End Select
'        apstrSQL = apstrSQL & "         H_発注F.本部配送部門CD <> 0 AND"
'        apstrSQL = apstrSQL & "         H_発注F.発注数量 > 0 AND"
'        apstrSQL = apstrSQL & "         VG_振替F.企業CD is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.振替先店舗CD is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.振替先部門CD is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.振替元店舗CD is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.企業食材CD is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.発注日 is null AND"
'        apstrSQL = apstrSQL & "         VG_振替F.納品日 is null "
'        apstrSQL = apstrSQL & "GROUP BY H_発注F.企業CD,H_発注F.納品日,H_発注F.店舗CD,M_店舗.店舗名称,"
'        apstrSQL = apstrSQL & "         H_発注F.部門CD,VM_部門.部門名称,H_発注F.本部配送部門CD,M_配送店舗.店舗名称,VG_振替日.振替日,"
'        apstrSQL = apstrSQL & "         H_発注F.発注日,VG_振替F.企業CD,VG_振替F.振替先店舗CD,VG_振替F.振替先部門CD,VG_振替F.企業食材CD "
'        apstrSQL = apstrSQL & "ORDER BY H_発注F.納品日,H_発注F.店舗CD,H_発注F.部門CD,H_発注F.発注日 "

		apstrSQL = apstrSQL & "SELECT "
		apstrSQL = apstrSQL & "       G_入荷予定F.企業CD,"
		apstrSQL = apstrSQL & "'" & SESSION.SessionID & "' AS SESSIONID,"
		apstrSQL = apstrSQL & "'" &  agstrWKDate & "' AS 作成日時,"
		apstrSQL = apstrSQL & "       0 AS 確定指定,"
'		apstrSQL = apstrSQL & "       ISNULL(VG_振替日.振替日,G_入荷予定F.納品日),"
		apstrSQL = apstrSQL & "       G_入荷予定F.納品日,"
		apstrSQL = apstrSQL & "       G_入荷予定F.納品日,"
		apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD AS 振替先店舗CD,"
		apstrSQL = apstrSQL & "       M_店舗.店舗名称 AS 振替先店舗名称,"
		apstrSQL = apstrSQL & "       G_入荷予定F.部門CD AS 振替先部門CD,"
		apstrSQL = apstrSQL & "       VM_部門.部門名称 AS 振替先部門名称,"
		apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD AS 振替元店舗CD,"
		apstrSQL = apstrSQL & "       M_配送店舗.店舗名称 AS 振替元店舗名称,"
		apstrSQL = apstrSQL & "       SUM(G_入荷予定F.発注金額) AS 発注金額,"
		apstrSQL = apstrSQL & "       G_入荷予定F.発注日, "
		apstrSQL = apstrSQL & "       G_入荷予定F.科目CD, "
		apstrSQL = apstrSQL & "       M_科目.科目名称 "
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----START
		apstrSQL = apstrSQL & ",ISNULL(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0),M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
		apstrSQL = apstrSQL & ",ISNULL(G_振替F.振替伝票番号,0) "
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----END
		apstrSQL = apstrSQL & " FROM ((((((G_入荷予定F"
		apstrSQL = apstrSQL & "  INNER JOIN M_店舗 ON"
		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = M_店舗.企業CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.店舗CD = M_店舗.店舗CD))"
		apstrSQL = apstrSQL & "  INNER JOIN (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 UNION"
		apstrSQL = apstrSQL & "              SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗) VM_部門 ON"
		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = VM_部門.企業CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.店舗CD = VM_部門.店舗CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.部門CD = VM_部門.部門CD))"
		apstrSQL = apstrSQL & "  INNER JOIN (SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗) M_配送店舗 ON"
		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = M_配送店舗.企業CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.配送部門CD = M_配送店舗.店舗CD))"
		'科目追加
		apstrSQL = apstrSQL & "  LEFT JOIN M_科目 ON"
		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = M_科目.企業CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.科目CD = M_科目.科目CD)))"
'		apstrSQL = apstrSQL & "  LEFT JOIN (SELECT * FROM G_振替F) AS VG_振替F ON"
'		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = VG_振替F.企業CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.店舗CD = VG_振替F.振替先店舗CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.部門CD = VG_振替F.振替先部門CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.配送部門CD = VG_振替F.振替元店舗CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.企業食材CD = VG_振替F.企業食材CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.発注日 = VG_振替F.発注日 AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.納品日 = VG_振替F.納品日)) "
'		apstrSQL = apstrSQL & "  LEFT JOIN (SELECT 企業CD,振替先店舗CD,振替先部門CD,振替元店舗CD,発注日,納品日,振替日 FROM G_振替F"
'		apstrSQL = apstrSQL & "             GROUP BY 企業CD,振替先店舗CD,振替先部門CD,振替元店舗CD,発注日,納品日,振替日) AS VG_振替日 ON"
'		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = VG_振替日.企業CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.店舗CD = VG_振替日.振替先店舗CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.部門CD = VG_振替日.振替先部門CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.配送部門CD = VG_振替日.振替元店舗CD AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.発注日 = VG_振替日.発注日 AND"
'		apstrSQL = apstrSQL & "         G_入荷予定F.納品日 = VG_振替日.納品日)) "
		apstrSQL = apstrSQL & "  INNER JOIN (SELECT * FROM M_企業食材 WHERE 本部入数 > 0) AS VM_企業食材 ON"
		apstrSQL = apstrSQL & "        (G_入荷予定F.企業CD = VM_企業食材.企業CD AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.企業食材CD = VM_企業食材.企業食材CD))"
		
		''###2013/10/10 Ver 005 配送パターンCD追加 by minenaga ----START
		apstrSQL = apstrSQL & " LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
		apstrSQL = apstrSQL & "ON        G_入荷予定F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD "
		'apstrSQL = apstrSQL & "AND       G_入荷予定F.配送部門CD = M_配送ﾊﾟﾀｰﾝ.配送部門CD "
		apstrSQL = apstrSQL & "AND       G_入荷予定F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
		''###2013/10/10 Ver 005 配送パターンCD追加 by minenaga ----END
		
		''###2013/10/10 Ver 005 振替伝票番号追加 by minenaga ----START
		apstrSQL = apstrSQL & " LEFT JOIN G_振替F "
        apstrSQL = apstrSQL & " ON       G_入荷予定F.企業CD = G_振替F.企業CD"
        apstrSQL = apstrSQL & " AND      G_入荷予定F.店舗CD = G_振替F.振替先店舗CD"
        apstrSQL = apstrSQL & " AND      G_入荷予定F.部門CD = G_振替F.振替先部門CD"
        apstrSQL = apstrSQL & " AND      G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD"
        apstrSQL = apstrSQL & " AND      G_入荷予定F.企業食材CD = G_振替F.企業食材CD"
        apstrSQL = apstrSQL & " AND      G_入荷予定F.納品日 = G_振替F.振替日 "
        apstrSQL = apstrSQL & " AND      G_入荷予定F.科目CD = G_振替F.科目CD "
		
		''###2013/10/10 Ver 005 振替伝票番号追加 by minenaga ----END
		
		apstrSQL = apstrSQL & "WHERE    G_入荷予定F.企業CD =" & aglngKigyoCd & " AND "
		select case agintTenpoKBN
		case "0"   '店舗区分が「店舗」
			apstrSQL = apstrSQL & "     G_入荷予定F.店舗CD =" & aglngTenpoCd & " AND "
		case "2"   '店舗区分が「配送部門」
			apstrSQL = apstrSQL & "    (G_入荷予定F.店舗CD =" & aglngTenpoCd & " OR "
			apstrSQL = apstrSQL & "     G_入荷予定F.配送部門CD =" & aglngTenpoCd & ") AND "
		end select
		apstrSQL = apstrSQL & "         G_入荷予定F.配送部門CD <> 0 AND"
		apstrSQL = apstrSQL & "         G_入荷予定F.発注数量 > 0 AND"
		apstrSQL = apstrSQL & "         ISNULL(G_入荷予定F.科目CD,0) <> 0 AND"
'		apstrSQL = apstrSQL & "         VG_振替F.企業CD is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.振替先店舗CD is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.振替先部門CD is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.振替元店舗CD is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.企業食材CD is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.発注日 is null AND"
'		apstrSQL = apstrSQL & "         VG_振替F.納品日 is null "
		apstrSQL = apstrSQL & "         G_入荷予定F.振替確定ﾌﾗｸﾞ = 0 "

		apstrSQL = apstrSQL & "GROUP BY G_入荷予定F.企業CD,G_入荷予定F.納品日,G_入荷予定F.店舗CD,M_店舗.店舗名称,"
		apstrSQL = apstrSQL & "         G_入荷予定F.部門CD,VM_部門.部門名称,G_入荷予定F.配送部門CD,M_配送店舗.店舗名称," 'VG_振替日.振替日,"
'		apstrSQL = apstrSQL & "         G_入荷予定F.発注日,VG_振替F.企業CD,VG_振替F.振替先店舗CD,VG_振替F.振替先部門CD,VG_振替F.企業食材CD "
		apstrSQL = apstrSQL & "         G_入荷予定F.発注日,"
		apstrSQL = apstrSQL & "         G_入荷予定F.科目CD,M_科目.科目名称 "
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----START
		apstrSQL = apstrSQL & ",M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称,G_振替F.振替伝票番号 "
		''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称・振替伝票番号を追加 by minenaga ----END
		apstrSQL = apstrSQL & "ORDER BY G_入荷予定F.納品日,G_入荷予定F.店舗CD,G_入荷予定F.部門CD,G_入荷予定F.発注日 "
		
		objRS.Open apstrSQL,objConn
    
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
	
		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
'		call cfCloseDatabase
	end if
	
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT DISTINCT"
	apstrSQL = apstrSQL & "      確定指定,"
	apstrSQL = apstrSQL & "      振替日,"
	apstrSQL = apstrSQL & "      振替先店舗CD,"
	apstrSQL = apstrSQL & "      振替先店舗名称,"
	apstrSQL = apstrSQL & "      振替先部門CD,"
	apstrSQL = apstrSQL & "      振替先部門名称,"
	apstrSQL = apstrSQL & "      振替元店舗CD,"
	apstrSQL = apstrSQL & "      振替元店舗名称,"
	apstrSQL = apstrSQL & "      SUM(発注金額) AS 発注金額,"
	apstrSQL = apstrSQL & "      納品日, "
	apstrSQL = apstrSQL & "      科目CD, "
	apstrSQL = apstrSQL & "      科目名称 "
	''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称を追加 by minenaga ----START
	apstrSQL = apstrSQL & ",配送ﾊﾟﾀｰﾝCD,ISNULL(配送ﾊﾟﾀｰﾝ名称,'基本配送')"
	''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称を追加 by minenaga ----END
	apstrSQL = apstrSQL & "FROM  WG_本部振替未確定一覧 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " AND" 
	apstrSQL = apstrSQL & "      SESSIONID = '" & SESSION.SessionID & "' AND" 
	apstrSQL = apstrSQL & "      作成日時 = '" & agstrWKDate & "' " 
	apstrSQL = apstrSQL & "GROUP BY 確定指定,振替日,納品日,振替先店舗CD,振替先店舗名称,"
	apstrSQL = apstrSQL & "         振替先部門CD,振替先部門名称,振替元店舗CD,振替元店舗名称, "
	apstrSQL = apstrSQL & "         科目CD,科目名称 "
	
	''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称を追加 by minenaga ----START
	apstrSQL = apstrSQL & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 "
	''###2013/10/10 Ver 005 配送パターンCD・配送パターン名称を追加 by minenaga ----END
	
	apstrSQL = apstrSQL & "ORDER BY 振替日,振替先店舗CD,振替先部門CD,振替元店舗CD"
	apstrSQL = apstrSQL & "         ,科目CD "
	
	''###2013/10/10 Ver 005 配送パターンCDを追加 by minenaga ----START
	apstrSQL = apstrSQL & ",配送ﾊﾟﾀｰﾝCD "
	''###2013/10/10 Ver 005 配送パターンCDを追加 by minenaga ----END
	
	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSQL,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,false)

	'戻り値
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case else
	'HTML文作成
		call asEditHTML
	end select	

End function
%>
<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*            : 2013/10/10 Ver 005 振替元科目対応、経費条件による場合分け対応 by minenaga
'*            : Rev 21.1.21  在庫締状況チェック追加 by 鈴木
'************************************************************************
	
	afDataTouroku = false
	
	'確定指定チェック
	if afChkKakutei() = false then
		exit function
	end if
	
	'G_振替F　重複チェック処理
	if afChkFurikae() = false then
		exit function
	end if
	
	Set agobjRS=server.CreateObject ("ADODB.Recordset")
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	
	'ファイル更新日付取得(yyyy/mm/dd hh:mm:ss)
	agstrKosinDate=cfSetDatetime()
	
	'2013/10/10 Ver 005 S_振替処理追加
	
	'--*---*---S_振替HF・MFへの登録処理---*---*---
	if afExecUpdate = false then
		objConn.RollbackTrans
		exit function
	end if
	
	
	'--*---*---G_振替Fへの登録処理---*---*---
	if afFurikaeTouroku = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'--*---*---G_在庫Fへの登録更新処理---*---*---
	if afZaikoTouroku = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'--*---*---G_入荷予定Fへの登録更新処理 ⇒ 追加---*---*---
	if afNyukaTouroku = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'--*---*---自動生産処理---*---*---
	if afJidoSeisan = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'在庫締状況のチェック（コミット直前）
	If afCheckZaikoShimeJyokyo("3") Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	Set agobjRS = Nothing
	
	afDataTouroku = true
	
end Function
%>
<%
function afChkFurikae()
'************************************************************************
'*  関数名　　: afChkFurikae() 
'*  版数　　　: 001
'*  機能概要　: G_振替F　重複チェック処理
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim agintCnt       '件数
	Dim apstrSQL       'ＳＱＬ文

	afChkFurikae = false

	'--*---*---重複チェック処理---*---*---
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT COUNT(*) "
	apstrSQL = apstrSQL & "FROM   G_振替F INNER JOIN WG_本部振替未確定一覧 ON"
	apstrSQL = apstrSQL & "      (G_振替F.企業CD       = WG_本部振替未確定一覧.企業CD AND "
	apstrSQL = apstrSQL & "       G_振替F.振替元店舗CD = WG_本部振替未確定一覧.振替元店舗CD AND "
	apstrSQL = apstrSQL & "       G_振替F.振替先店舗CD = WG_本部振替未確定一覧.振替先店舗CD AND "
	apstrSQL = apstrSQL & "       G_振替F.振替先部門CD = WG_本部振替未確定一覧.振替先部門CD AND "
	apstrSQL = apstrSQL & "       G_振替F.科目CD       = WG_本部振替未確定一覧.科目CD      AND "
	apstrSQL = apstrSQL & "       G_振替F.納品日       = WG_本部振替未確定一覧.納品日      AND "
	'apstrSQL = apstrSQL & "       G_振替F.発注日       = WG_本部振替未確定一覧.発注日        ) "
	apstrSQL = apstrSQL & "       G_振替F.発注日       = WG_本部振替未確定一覧.発注日      AND"
	''配送ﾊﾟﾀｰﾝCD・振替伝票番号追加
	apstrSQL = apstrSQL & "       G_振替F.配送ﾊﾟﾀｰﾝCD  = WG_本部振替未確定一覧.配送ﾊﾟﾀｰﾝCD AND "
	apstrSQL = apstrSQL & "       G_振替F.振替伝票番号 = WG_本部振替未確定一覧.振替伝票番号        ) "
	apstrSQL = apstrSQL & "WHERE  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND" 
	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.SESSIONID = '" & SESSION.SessionID & "' AND" 
	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "' AND" 
	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.確定指定 = 1 "
			
	Select Case cfGetSearchData(apstrSql,agintCnt,false)
	case SQL_SUCCESS
		if agintCnt > 0 then
			call asErrorHTML_DATA(4)
			exit function
		end if
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML_DATA(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	end select
	
	afChkFurikae = true
	
end function
%>
<%
function afKeihiKakunin()
'************************************************************************
'*  関数名　　: afKeihiKakunin() 
'*  版数　　　: 001
'*  機能概要　: 経費科目在庫計上区分,単価計算区分2を取得する
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Ver 001 更新時の条件を取得する by minenaga
'************************************************************************
    afKeihiKakunin = false
    
    Dim apstrSQL
    Dim apobjRS
    
    Set apobjRS=server.CreateObject ("ADODB.Recordset")
    
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT M_企業.企業CD, M_在庫ｺﾝﾄﾛｰﾙ.経費科目在庫計上区分,M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分2 "
    apstrSQL = apstrSQL & " FROM M_在庫ｺﾝﾄﾛｰﾙ "
    apstrSQL = apstrSQL & " INNER JOIN M_企業 "
    apstrSQL = apstrSQL & " ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = M_企業.企業CD "
    apstrSQL = apstrSQL & " WHERE M_企業.企業CD=" & aglngKigyoCd
    
    apobjRS.Open apstrSQL,objConn,3
	
	Do until apobjRS.eof
					
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		else
		    agstrKeihiKubun = apobjRS("経費科目在庫計上区分")
		    agstrTankaKubun = apobjRS("単価計算区分2")
		    afKeihiKakunin = true
		end if
		
		'次データ読込
		apobjRS.MoveNext
	Loop
	
	'クローズ
	apobjRS.close
	
	Set apobjRS = Nothing
    
end function
%>

<%
Function afExecUpdate()

    Dim apstrSQL            'SQL
    Dim xStat               '戻り値(エラーステータス)
    Dim xDenpyouNo          '戻り値(振替伝票番号)
    Dim xFurikaeDenpyo      ''振替伝票番号
    Dim apvalTblData()		'検索結果データ
    Dim apvalTblCnt			'検索結果データ
    Dim xIdx
    dim xSql
    
    Dim xOldSakiTenpoCD
    Dim xOldSakiBumonCD
    Dim xOldFurikaeBi
    Dim xOldMotoTenpoCD
    Dim xOldSakiKamokuCD

on error resume next

	afExecUpdate = False
	
	apstrSQL = "SELECT"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD,"
    apstrSQL = apstrSQL & "       0 AS 振替元部門CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.部門CD,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替日,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日,"
    apstrSQL = apstrSQL & "       0 AS 振替区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD,"
    apstrSQL = apstrSQL & "       '" & agstrKosinDate & "' AS 確定日時,"
    apstrSQL = apstrSQL & "       isnull(G_入荷予定F.伝票発行区分,0) AS 伝票発行区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.伝票発行日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注日,"
    apstrSQL = apstrSQL & "       SUM(G_入荷予定F.発注ﾛｯﾄ数) 発注ﾛｯﾄ数,"

'	apstrSQL = apstrSQL & "       ISNULL(ROUND(G_入荷予定F.発注ﾛｯﾄ数 * VM_企業店舗食材.本部入数,3),0) AS 振替数量,"
'	apstrSQL = apstrSQL & "       ISNULL(ROUND(VM_企業店舗食材.振替単価 * VM_企業店舗食材.本部入数 * G_入荷予定F.発注ﾛｯﾄ数,0),0) AS 振替金額,"
'	apstrSQL = apstrSQL & "       ISNULL(VM_企業店舗食材.振替単価,0) AS 振替単価,"
    apstrSQL = apstrSQL & "       SUM(G_入荷予定F.発注数量) 発注数量, "
    apstrSQL = apstrSQL & "       SUM(G_入荷予定F.発注金額) 発注金額, " ''利用するのはここだけ
    apstrSQL = apstrSQL & "       AVG(G_入荷予定F.発注単価) 発注単価 , "

    apstrSQL = apstrSQL & "      '" & SESSION("LogonID") & "' AS ﾕｰｻﾞID,"
    apstrSQL = apstrSQL & "      '" & agstrKosinDate & "' AS 更新日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.科目CD 振替先科目CD,"
    apstrSQL = apstrSQL & "       0 振替元科目CD,"
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD 振替伝票番号 追加処理 2013/10/07　by峰永 ---START
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.配送パターンCD, "
    apstrSQL = apstrSQL & "       ISNULL(G_振替F.振替伝票番号,0) 振替伝票番号, "
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD 振替伝票番号 追加処理 2013/10/07　by峰永 ---END
    apstrSQL = apstrSQL & "       G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日 "
    apstrSQL = apstrSQL & "FROM ( (G_入荷予定F"
    apstrSQL = apstrSQL & "        INNER JOIN WG_本部振替未確定一覧 ON"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.企業CD = G_入荷予定F.企業CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先店舗CD = G_入荷予定F.店舗CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先部門CD = G_入荷予定F.部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替元店舗CD = G_入荷予定F.配送部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.科目CD = G_入荷予定F.科目CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.発注日 = G_入荷予定F.発注日 AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日 = G_入荷予定F.納品日"
    apstrSQL = apstrSQL & "      )"
    apstrSQL = apstrSQL & "  LEFT JOIN VM_企業店舗食材 ON"
    apstrSQL = apstrSQL & "      G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND"
    apstrSQL = apstrSQL & "      G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD AND"
    apstrSQL = apstrSQL & "      G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD"
    
    '2013/10/10 Ver 005 G_振替Fから振替伝票番号を取得する
    apstrSQL = apstrSQL & "  LEFT JOIN G_振替F ON "
    apstrSQL = apstrSQL & "       G_入荷予定F.企業CD = G_振替F.企業CD AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD = G_振替F.振替先店舗CD AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.部門CD = G_振替F.振替先部門CD AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD = G_振替F.企業食材CD AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.納品日 = G_振替F.振替日 AND "
    apstrSQL = apstrSQL & "       G_入荷予定F.科目CD = G_振替F.科目CD"
    apstrSQL = apstrSQL & "      ) "     
    apstrSQL = apstrSQL & "WHERE  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.SESSIONID = '" & SESSION.SessionID & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.確定指定 = 1 "
    apstrSQL = apstrSQL & "       AND G_入荷予定F.振替確定ﾌﾗｸﾞ=0 "
    apstrSQL = apstrSQL & " GROUP BY "
    apstrSQL = apstrSQL & "       G_入荷予定F.企業CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.部門CD,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替日,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日,"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.伝票発行区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.伝票発行日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注日,"
    apstrSQL = apstrSQL & "       G_入荷予定F.科目CD,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.配送パターンCD, "
    apstrSQL = apstrSQL & "       G_振替F.振替伝票番号,"
    apstrSQL = apstrSQL & "       G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日 "
    
    xOldSakiTenpoCD = 9999999999
    xOldSakiBumonCD = 9999999999
    xOldSakiKamokuCD = 9999999999
    xOldMotoTenpoCD  = 99999999999
    xOldFurikaeBi = "9999/99/99"
    
        
    ''ループ作成
    select case cfMkArraySearchData(apstrSQL,apvalTblCnt,apvalTblData,false)
    case SQL_DATA_NONE
    '更新対象データ無し
        xStat = "SQL_DATA_NONE"
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afExecUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf010")
        xStat = "SQL_NG"
        exit function
    end select

	'件数分繰り返す
	for xIdx=0 to ubound(apvalTblData,2)
	
	    xFurikaeDenpyo = clng(apvalTblData(22,xIdx))    ''振替伝票番号
	    
	    If xOldSakiTenpoCD = Clng(apvalTblData(3,xIdx)) And _
           xOldSakiBumonCD = Clng(apvalTblData(4,xIdx)) And _
           xOldSakiKamokuCD = Clng(apvalTblData(19,xIdx)) And _
           xOldMotoTenpoCD  = Clng(apvalTblData(1,xIdx)) And _
           xOldFurikaeBi = Cstr(apvalTblData(5,xIdx)) Then
           
           ''伝票番号を変更しない
           xFurikaeDenpyo = xFurikaeDenpyo - 1
        
        end If
	
	    If Not asExecute_Furikae(apvalTblData(20,xIdx),apvalTblData(1,xIdx),apvalTblData(2,xIdx),apvalTblData(19,xIdx),apvalTblData(3,xIdx),apvalTblData(4,xIdx),agstrWKDate,apvalTblData(5,xIdx),1,"",xFurikaeDenpyo,3,xStat,xDenpyouNo) Then
            Select Case xStat
                Case "SQL_NG"
                    call asErrorHTML(99)
                Case "SQL_DATA_NONE"
                    call asErrorHTML(5)
                Case "UPDATE_DATE_NG"
                    call asErrorHTML(3)
                Case "NUMBER_OVER_NG"
                    call asErrorHTML(8)
            End Select
            Exit function
        End If
        
        If Clng(apvalTblData(22,xIdx)) = 0 Then
            xSql = ""
            xSql = xSql & "UPDATE WG_本部振替未確定一覧 SET "
	        xSql = xSql & " 振替伝票番号 = " & xDenpyouNo
	        xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	        xSql = xSql & "  AND  作成日時 = '" & agstrWKDate & "'"
            xSql = xSql & "  AND  振替先店舗CD = " & apvalTblData(3,xIdx)
            xSql = xSql & "  AND  振替元店舗CD = " & apvalTblData(1,xIdx)
            xSql = xSql & "  AND  振替先部門CD = " & apvalTblData(4,xIdx)
            xSql = xSql & "  AND  振替伝票番号 = 0 "
            xSql = xSql & "  AND  振替日 = '" & apvalTblData(5,xIdx) & "'" 
            
            objConn.execute xSql
    		
            'ｴﾗｰﾁｪｯｸ
            if err <> 0 then
	            Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf010")
	            call asErrorHTML(99)
	            exit function
            end if
        End If
        
        xOldSakiTenpoCD = Clng(apvalTblData(3,xIdx))
        xOldSakiBumonCD = Clng(apvalTblData(4,xIdx))
        xOldSakiKamokuCD = Clng(apvalTblData(19,xIdx))
        xOldMotoTenpoCD  = Clng(apvalTblData(1,xIdx))
        xOldFurikaeBi = Cstr(apvalTblData(5,xIdx))
	
	Next
    
    afExecUpdate = True

End Function

%>

<%
function afJidoSeisan()
'************************************************************************
'*  関数名　　: afJidoSeisan() 
'*  版数　　　: 001
'*  機能概要　: 自動生産
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2013/10/08 Ver 001 追加 by minenaga
'************************************************************************

    Dim apintRecCont   '
	Dim apstrSQL       'ＳＱＬ文
	Dim apintKensu
	Dim apstrData
	Dim xParameterList
	Dim xIdx

	afJidoSeisan = false
	
On error resume next
		
	if afKeihiKakunin() = false then
	    exit function
	end if
	
	Dim xSendShime
	
	xSendShime = Format(DateAdd("m", 1, agstrShimeNengetsu & "/01"), "yyyy/mm")
	
	Set xParameterList = New ParameterList
	
	apstrSQL = "SELECT"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD,"
    apstrSQL = apstrSQL & "       0 AS 振替元部門CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.部門CD,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替日,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日,"
    apstrSQL = apstrSQL & "       0 AS 振替区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD,"
    apstrSQL = apstrSQL & "       '" & agstrKosinDate & "' AS 確定日時,"
    apstrSQL = apstrSQL & "       isnull(G_入荷予定F.伝票発行区分,0) AS 伝票発行区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.伝票発行日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注日,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注ﾛｯﾄ数,"

'	apstrSQL = apstrSQL & "       ISNULL(ROUND(G_入荷予定F.発注ﾛｯﾄ数 * VM_企業店舗食材.本部入数,3),0) AS 振替数量,"
'	apstrSQL = apstrSQL & "       ISNULL(ROUND(VM_企業店舗食材.振替単価 * VM_企業店舗食材.本部入数 * G_入荷予定F.発注ﾛｯﾄ数,0),0) AS 振替金額,"
'	apstrSQL = apstrSQL & "       ISNULL(VM_企業店舗食材.振替単価,0) AS 振替単価,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注数量, "
    apstrSQL = apstrSQL & "       G_入荷予定F.発注金額, "
    apstrSQL = apstrSQL & "       G_入荷予定F.発注単価, "

    apstrSQL = apstrSQL & "      '" & SESSION("LogonID") & "' AS ﾕｰｻﾞID,"
    apstrSQL = apstrSQL & "      '" & agstrKosinDate & "' AS 更新日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.科目CD,"
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD,振替伝票番号を追加処理 2013/10/07　by峰永 ---START
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.配送パターンCD, "
    apstrSQL = apstrSQL & "       ISNULL(WG_本部振替未確定一覧.振替伝票番号,0), "
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD,振替伝票番号を追加処理 2013/10/07　by峰永 ---END
    apstrSQL = apstrSQL & "       G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日 "
    apstrSQL = apstrSQL & "FROM ((G_入荷予定F"
    apstrSQL = apstrSQL & "  INNER JOIN WG_本部振替未確定一覧 ON"
    apstrSQL = apstrSQL & "      (WG_本部振替未確定一覧.企業CD = G_入荷予定F.企業CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先店舗CD = G_入荷予定F.店舗CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先部門CD = G_入荷予定F.部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替元店舗CD = G_入荷予定F.配送部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.科目CD = G_入荷予定F.科目CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.発注日 = G_入荷予定F.発注日 AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日 = G_入荷予定F.納品日))"
    apstrSQL = apstrSQL & "  LEFT JOIN VM_企業店舗食材 ON"
    apstrSQL = apstrSQL & "      (G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD AND"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD))"
    apstrSQL = apstrSQL & "WHERE  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.SESSIONID = '" & SESSION.SessionID & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.確定指定 = 1 "
	
	Select Case cfMkArraySearchData_Param(apstrSQL, xParameterList, aglngTblJidoSeisanCount, agstrTblJidoSeisanData, "afJidoSeisan(meisai.asp)", "ggf010", false)
    Case SQL_NG, SQL_DATA_NONE
        'クローズ
        objRS.close
        Set xParameterList = Nothing
        call asErrorHTML_DATA(SQL_NG)
        exit function
	Case Else
		''SUCCESS
	End Select
	
	'Do until objRS.eof
	For xIdx = 0 to UBOUND(agstrTblJidoSeisanData,2)
	    IF cfJidouSeisanFurikae(aglngKigyoCd,Clng(agstrTblJidoSeisanData(1,xIdx)),0,     _
						        Clng(agstrTblJidoSeisanData(3,xIdx)),Clng(agstrTblJidoSeisanData(4,xIdx)),CStr(agstrTblJidoSeisanData(5,xIdx)),	    _
						        Clng(agstrTblJidoSeisanData(19,xIdx)),0,CStr(agstrTblJidoSeisanData(8,xIdx)),	_
						        CCur(agstrTblJidoSeisanData(14,xIdx)),agstrKessanD,agintGetudoFlg,      _
						        xSendShime,true	) = False Then
	       
	       'クローズ
	       objRS.close
	       Set xParameterList = Nothing
           call asErrorHTML_DATA(SQL_NG)
           exit function
		End IF
	    
	'次データ読込
		'objRS.MoveNext
	'Loop
	Next
	
	'クローズ
	objRS.close
	Set xParameterList = Nothing
	
	afJidoSeisan = true
	
end Function

%>

<%
function afFurikaeTouroku()
'************************************************************************
'*  関数名　　: afFurikaeTouroku() 
'*  版数　　　: 001
'*  機能概要　: G_振替F　登録処理
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*  　　　　　: 2005/06/09 Ver 003 確定処理(振替数量・金額・単価)バグ対応  by toho大森
'*            : 2013/10/08 Ver 004 配送パターンCDを追加 by minenaga
'************************************************************************
	Dim apintRecCont   '
	Dim apstrSQL       'ＳＱＬ文

	afFurikaeTouroku = false
	
	if afKeihiKakunin() = false then
	    exit function
	end if
	

    '--*---*---登録処理---*---*---
    apstrSQL = ""
    apstrSQL = apstrSQL & "INSERT INTO G_振替F ("
    apstrSQL = apstrSQL & "       企業CD,"
    apstrSQL = apstrSQL & "       振替元店舗CD,"
    apstrSQL = apstrSQL & "       振替元部門CD,"
    apstrSQL = apstrSQL & "       振替先店舗CD,"
    apstrSQL = apstrSQL & "       振替先部門CD,"
    apstrSQL = apstrSQL & "       振替日,"
    apstrSQL = apstrSQL & "       納品日,"
    apstrSQL = apstrSQL & "       振替区分,"
    apstrSQL = apstrSQL & "       企業食材CD,"
    apstrSQL = apstrSQL & "       確定日時,"
    apstrSQL = apstrSQL & "       伝票発行区分,"
    apstrSQL = apstrSQL & "       伝票発行日付,"
    apstrSQL = apstrSQL & "       発注日,"
    apstrSQL = apstrSQL & "       発注数量,"
    apstrSQL = apstrSQL & "       振替数量,"
    apstrSQL = apstrSQL & "       振替金額,"
    apstrSQL = apstrSQL & "       振替単価,"
    apstrSQL = apstrSQL & "       ﾕｰｻﾞID,"
    apstrSQL = apstrSQL & "       更新日付,"
    apstrSQL = apstrSQL & "       科目CD,"
    ''###2013/10/10 Ver 005 2013/10/08 配送パターンCD,振替伝票番号を追加 by 峰永
    apstrSQL = apstrSQL & "       配送パターンCD, "
    apstrSQL = apstrSQL & "       振替伝票番号, "
    apstrSQL = apstrSQL & "       ﾋﾟｯｷﾝｸﾞ日 "
    apstrSQL = apstrSQL & ") "
    'H_発注FからG_入荷予定Fへ変更
'	apstrSQL = apstrSQL & "SELECT"
'	apstrSQL = apstrSQL & "       H_発注F.企業CD,"
'	apstrSQL = apstrSQL & "       H_発注F.本部配送部門CD,"
'	apstrSQL = apstrSQL & "       0 AS 振替元部門CD,"
'	apstrSQL = apstrSQL & "       H_発注F.店舗CD,"
'	apstrSQL = apstrSQL & "       H_発注F.部門CD,"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替日,"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日,"
'	apstrSQL = apstrSQL & "       0 AS 振替区分,"
'	apstrSQL = apstrSQL & "       H_発注F.企業食材CD,"
'	apstrSQL = apstrSQL & "       '" & agstrKosinDate & "' AS 確定日時,"
'	apstrSQL = apstrSQL & "       isnull(H_発注F.伝票発行区分,0) AS 伝票発行区分,"
'	apstrSQL = apstrSQL & "       H_発注F.発注日,"
'	apstrSQL = apstrSQL & "       H_発注F.発注数量,"
'	apstrSQL = apstrSQL & "       ISNULL(ROUND(H_発注F.発注数量 * VM_企業店舗食材.本部入数,3),0) AS 振替数量,"
'	apstrSQL = apstrSQL & "       ISNULL(ROUND(VM_企業店舗食材.振替単価 * VM_企業店舗食材.本部入数 * H_発注F.発注数量,0),0) AS 振替金額,"
'	apstrSQL = apstrSQL & "       ISNULL(VM_企業店舗食材.振替単価,0) AS 振替単価,"
'	apstrSQL = apstrSQL & "      '" & Session("LogonID") & "' AS ﾕｰｻﾞID," 
'	apstrSQL = apstrSQL & "      '" & agstrKosinDate & "' AS 更新日付 "
'	apstrSQL = apstrSQL & "FROM ((H_発注F"
'	apstrSQL = apstrSQL & "  INNER JOIN WG_本部振替未確定一覧 ON"
'	apstrSQL = apstrSQL & "      (WG_本部振替未確定一覧.企業CD = H_発注F.企業CD AND"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先店舗CD = H_発注F.店舗CD AND"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先部門CD = H_発注F.部門CD AND"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替元店舗CD = H_発注F.本部配送部門CD AND"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.発注日 = H_発注F.発注日 AND"
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日 = H_発注F.納品日))"
'	apstrSQL = apstrSQL & "  LEFT JOIN VM_企業店舗食材 ON"
'	apstrSQL = apstrSQL & "      (H_発注F.企業CD = VM_企業店舗食材.企業CD AND"
'	apstrSQL = apstrSQL & "       H_発注F.店舗CD = VM_企業店舗食材.店舗CD AND"
'	apstrSQL = apstrSQL & "       H_発注F.企業食材CD = VM_企業店舗食材.企業食材CD))"
'	apstrSQL = apstrSQL & "WHERE  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND" 
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.SESSIONID = '" & SESSION.SessionID & "' AND" 
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "' AND" 
'	apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.確定指定 = 1 "
    apstrSQL = apstrSQL & "SELECT DISTINCT"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.配送部門CD,"
    apstrSQL = apstrSQL & "       0 AS 振替元部門CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD,"
    apstrSQL = apstrSQL & "       G_入荷予定F.部門CD,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替日,"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日,"
    ''振替区分
    apstrSQL = apstrSQL & "CASE WHEN TMP_振替元店舗.店舗区分 = 2 THEN 0 "
    apstrSQL = apstrSQL & "  ELSE CASE WHEN TMP_振替先店舗.店舗区分 = 2 THEN 0 "
    apstrSQL = apstrSQL & "     ELSE 1 END END 振替区分,"
    'apstrSQL = apstrSQL & "       0 AS 振替区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD,"
    apstrSQL = apstrSQL & "       '" & agstrKosinDate & "' AS 確定日時,"
    apstrSQL = apstrSQL & "       isnull(G_入荷予定F.伝票発行区分,0) AS 伝票発行区分,"
    apstrSQL = apstrSQL & "       G_入荷予定F.伝票発行日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注日,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注ﾛｯﾄ数,"

'	apstrSQL = apstrSQL & "       ISNULL(ROUND(G_入荷予定F.発注ﾛｯﾄ数 * VM_企業店舗食材.本部入数,3),0) AS 振替数量,"
'	apstrSQL = apstrSQL & "       ISNULL(ROUND(VM_企業店舗食材.振替単価 * VM_企業店舗食材.本部入数 * G_入荷予定F.発注ﾛｯﾄ数,0),0) AS 振替金額,"
'	apstrSQL = apstrSQL & "       ISNULL(VM_企業店舗食材.振替単価,0) AS 振替単価,"
    apstrSQL = apstrSQL & "       G_入荷予定F.発注数量, "
    apstrSQL = apstrSQL & "       G_入荷予定F.発注金額, "
    apstrSQL = apstrSQL & "       G_入荷予定F.発注単価, "

    apstrSQL = apstrSQL & "      '" & SESSION("LogonID") & "' AS ﾕｰｻﾞID,"
    apstrSQL = apstrSQL & "      '" & agstrKosinDate & "' AS 更新日付,"
    apstrSQL = apstrSQL & "       G_入荷予定F.科目CD,"
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD,振替伝票番号を追加処理 2013/10/07　by峰永 ---START
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.配送パターンCD, "
    apstrSQL = apstrSQL & "       ISNULL(WG_本部振替未確定一覧.振替伝票番号,0), "
    ''###2013/10/10 Ver 005 科目CD,配送パターンCD,振替伝票番号を追加処理 2013/10/07　by峰永 ---END
    apstrSQL = apstrSQL & "       G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日 "
    apstrSQL = apstrSQL & "FROM ((G_入荷予定F"
    apstrSQL = apstrSQL & "  INNER JOIN WG_本部振替未確定一覧 ON"
    apstrSQL = apstrSQL & "      (WG_本部振替未確定一覧.企業CD = G_入荷予定F.企業CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先店舗CD = G_入荷予定F.店舗CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替先部門CD = G_入荷予定F.部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.振替元店舗CD = G_入荷予定F.配送部門CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.科目CD = G_入荷予定F.科目CD AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.発注日 = G_入荷予定F.発注日 AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.納品日 = G_入荷予定F.納品日))"
    apstrSQL = apstrSQL & "  LEFT JOIN VM_企業店舗食材 ON"
    apstrSQL = apstrSQL & "      (G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND"
    apstrSQL = apstrSQL & "       G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD AND"
    apstrSQL = apstrSQL & "       G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD)"
    apstrSQL = apstrSQL & ")"
    
    ''振替区分取得
    apstrSQL = apstrSQL & " LEFT JOIN M_店舗 TMP_振替元店舗 ON "
    apstrSQL = apstrSQL & " TMP_振替元店舗.企業CD = G_入荷予定F.企業CD "
    apstrSQL = apstrSQL & " AND TMP_振替元店舗.店舗CD = G_入荷予定F.配送部門CD "
    apstrSQL = apstrSQL & " LEFT JOIN M_店舗 TMP_振替先店舗 ON "
    apstrSQL = apstrSQL & " TMP_振替先店舗.企業CD = G_入荷予定F.企業CD "
    apstrSQL = apstrSQL & " AND TMP_振替先店舗.店舗CD = G_入荷予定F.店舗CD "
    
    apstrSQL = apstrSQL & "WHERE  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.SESSIONID = '" & SESSION.SessionID & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "' AND"
    apstrSQL = apstrSQL & "       WG_本部振替未確定一覧.確定指定 = 1 "
    apstrSQL = apstrSQL & "       AND G_入荷予定F.振替確定ﾌﾗｸﾞ=0 "
			
    objConn.EXECUTE apstrSQL,apintRecCont
			
    if err<>0 then
'		CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    'ﾒｯｾｰｼﾞ表示
	    call asErrorHTML_DATA(SQL_NG)
	    exit function
    else
'		CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
    end if
	
	afFurikaeTouroku = true
	
end function
%>
<%
function afZaikoTouroku()
'************************************************************************
'*  関数名　　: afZaikoTouroku() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*            : 2013/10/09 Ver 002 科目CDを追加する by minenaga
'************************************************************************
	Dim apintRecCont		'
	Dim apstrSQL			'ＳＱＬ文
	Dim apstrTanaYMD		'最新棚卸日
	Dim apstrKonTanaYMD		'今回締年月最新棚卸日
	Dim apstrKonYMD_F		'今回締年月開始日
	Dim apstrKonYMD_T		'今回締年月終了日
	
	Dim aplngRecordCount   'レコードカウント
	Dim aparrReccordSet    'レコードセット二次元配列
	Dim apintZaikoFlag     '在庫存在フラグ
	Dim aplngforCount      'For文用カウント変数

On error resume next

	afZaikoTouroku = false
	
	'--*---*---データ検索---*---*---
	'SQL文作成
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT G_振替F.企業CD,G_振替F.振替元店舗CD,G_振替F.振替元部門CD,G_振替F.振替先店舗CD,G_振替F.振替先部門CD,"
	apstrSQL = apstrSQL & "       G_振替F.企業食材CD,isnull(G_振替F.振替数量,0),isnull(G_振替F.振替金額,0),isnull(G_振替F.振替単価,0),G_振替F.振替日 "
	''###2013/10/10 Ver 005 科目CD,配送パターンCD,経費区分を追加,現移動平均単価追加 by minenaga  ---START
	apstrSQL = apstrSQL & ",G_振替F.科目CD 振替先科目CD,G_振替F.配送パターンCD,TMP_振替先科目.振替先経費区分 "
	apstrSQL = apstrSQL & ",CASE WHEN isnull(G_振替F.振替数量,0) = 0 THEN 0 ELSE CONVERT(MONEY,(1.00 * isnull(G_振替F.振替金額,0))/isnull(G_振替F.振替数量,0),0) END 現移動平均単価  "  '--13
	apstrSQL = apstrSQL & ",M_科目.科目CD 振替元科目CD, M_科目.経費区分 振替元経費区分 "    '--14 --15
	apstrSQL = apstrSQL & "FROM   G_振替F "
	''###2013/10/10 Ver 005 科目CD,配送パターンCD,経費区分を追加,現移動平均単価追加 by minenaga  ---END
	
	apstrSQL = apstrSQL & " INNER JOIN "
	apstrSQL = apstrSQL & " ( SELECT 企業CD,科目CD 振替先科目CD,経費区分 振替先経費区分 FROM M_科目 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ) TMP_振替先科目 "
	
	apstrSQL = apstrSQL & " ON G_振替F.企業CD = TMP_振替先科目.企業CD "
	apstrSQL = apstrSQL & " AND G_振替F.科目CD = TMP_振替先科目.振替先科目CD "
	
	apstrSQL = apstrSQL & " LEFT JOIN M_企業食材 "
    apstrSQL = apstrSQL & " ON M_企業食材.企業CD = G_振替F.企業CD "
    apstrSQL = apstrSQL & " AND M_企業食材.企業食材CD = G_振替F.企業食材CD "
    apstrSQL = apstrSQL & " INNER JOIN M_大分類 "
    apstrSQL = apstrSQL & " ON M_企業食材.企業CD = M_大分類.企業CD "
    apstrSQL = apstrSQL & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
    apstrSQL = apstrSQL & " "
    apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
    apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.店舗CD = G_振替F.振替元店舗CD"
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.部門CD = 0"
    apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
    apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
    apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
    apstrSQL = apstrSQL & " "
    apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.店舗CD = G_振替F.振替元店舗CD"
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.部門CD = 0"
    apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
    apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
    apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
    apstrSQL = apstrSQL & " "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.部門CD = 0"
    apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
    apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
    apstrSQL = apstrSQL & " "
    apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
    apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.部門CD = 0"
    apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
    apstrSQL = apstrSQL & " "
    apstrSQL = apstrSQL & " LEFT JOIN "
    apstrSQL = apstrSQL & "   M_科目 "
    apstrSQL = apstrSQL & "    ON M_大分類.企業CD = M_科目.企業CD "
    apstrSQL = apstrSQL & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
    apstrSQL = apstrSQL & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
    apstrSQL = apstrSQL & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
    apstrSQL = apstrSQL & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
    apstrSQL = apstrSQL & "   ,            ISNULL(M_大分類.科目CD, 0)"
    apstrSQL = apstrSQL & "              ) "
    apstrSQL = apstrSQL & "            ) "
    apstrSQL = apstrSQL & "          ) "
    apstrSQL = apstrSQL & "        ) = M_科目.科目CD "
    apstrSQL = apstrSQL & " AND M_大分類.企業CD=" & aglngKigyoCd
    apstrSQL = apstrSQL & " AND M_科目.企業CD=" & aglngKigyoCd
	
	
	apstrSQL = apstrSQL & " WHERE G_振替F.企業CD = " & aglngKigyoCd & " AND"
	apstrSQL = apstrSQL & "       G_振替F.ﾕｰｻﾞID = '" & Session("LogonID") & "' AND"
	apstrSQL = apstrSQL & "       G_振替F.更新日付 = '" & agstrKosinDate & "' "
	
	apstrSQL = apstrSQL & " ORDER BY G_振替F.企業CD,G_振替F.振替先店舗CD,G_振替F.振替元店舗CD,G_振替F.科目CD ASC,"
	apstrSQL = apstrSQL & " G_振替F.振替日 DESC "
	
	objRS.Open apstrSQL,objConn,3
		
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		agintError = 1
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end if
	
	Do until objRS.eof
		'-----***-----***-----振替先店舗分在庫F検索処理-----***-----***-----
		apstrSQL = ""
		apstrSQL = apstrSQL & "SELECT isnull(現在庫数,0),"
		apstrSQL = apstrSQL & "       isnull(現在庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(当月本部移動入庫数,0),"
		apstrSQL = apstrSQL & "       isnull(当月本部移動入庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(当月棚卸出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(当月棚卸出庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(翌月本部移動入庫数,0),"
		apstrSQL = apstrSQL & "       isnull(翌月本部移動入庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(翌月棚卸出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(翌月棚卸出庫金額,0),"
		apstrSQL = apstrSQL & "       年月 "
		''###2013/10/10 Ver 005 部門CDを追加 　by峰永
		apstrSQL = apstrSQL & ",部門CD,企業CD,店舗CD,企業食材CD "
		apstrSQL = apstrSQL & "FROM   G_在庫F "
		apstrSQL = apstrSQL & "WHERE  企業CD = " & aglngKigyoCd & " AND"
		apstrSQL = apstrSQL & "       店舗CD = " & objRS(3) & " AND"
		
		''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含めて存在チェック 　by峰永 ---START
		if cint(agstrTankaKubun) = 0 then
		    apstrSQL = apstrSQL & "       部門CD = " & objRS(4) & " AND"
		end if
		''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含めて存在チェック 　by峰永 ---STOP
		'apstrSQL = apstrSQL & "       部門CD = " & objRS(4) & " AND"
		apstrSQL = apstrSQL & "       企業食材CD = '" & objRS(5) & "'"
		
		agobjRS.Open apstrSQL,objConn,3
		
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
		
		''###2013/10/10 Ver 005 同一部門存在チェック by minenaga  ---START
		apintZaikoFlag = 0  ''同一部門在庫無し
		if agobjRS.eof = false then
		    
		    aparrReccordSet = agobjRs.GetRows
		    For aplngRecordCount = LBound(aparrReccordSet,2) to UBound(aparrReccordSet,2)
		        if Cstr(aparrReccordSet(12,aplngRecordCount)) = Cstr(aglngKigyoCd) _ 
		        and Cstr(aparrReccordSet(13,aplngRecordCount)) = Cstr(objRS(3)) _
		        and Cstr(aparrReccordSet(11,aplngRecordCount)) = Cstr(objRS(4)) _
		        and Cstr(aparrReccordSet(14,aplngRecordCount)) = Cstr(objRS(5)) then
		            apintZaikoFlag = 1  ''同一部門在庫有
		            exit For
		        end if
		    Next
		    
		    agobjRS.MoveFirst   ''開始位置を戻す
		end if
		''###2013/10/10 Ver 005 同一部門存在チェック by minenaga  ---END
	
		if agobjRS.eof or apintZaikoFlag = 0 then
			'--*---*---登録処理---*---*---

			apstrSQL = ""
			apstrSQL = apstrSQL & "INSERT INTO G_在庫F ("
			apstrSQL = apstrSQL & "    企業CD,"
			apstrSQL = apstrSQL & "    店舗CD,"
			apstrSQL = apstrSQL & "    部門CD,"
			apstrSQL = apstrSQL & "    企業食材CD,"
			apstrSQL = apstrSQL & "    年月,"
			apstrSQL = apstrSQL & "    現在庫数,"
			apstrSQL = apstrSQL & "    現在庫金額,"
			apstrSQL = apstrSQL & "    現移動平均単価,"
			apstrSQL = apstrSQL & "    当月本部移動入庫数,"
			apstrSQL = apstrSQL & "    当月本部移動入庫金額,"
			apstrSQL = apstrSQL & "    当月末最終仕入単価,"
			apstrSQL = apstrSQL & "    当月末本部最終仕入単価,"
			apstrSQL = apstrSQL & "    翌月本部移動入庫数,"
			apstrSQL = apstrSQL & "    翌月本部移動入庫金額,"
			apstrSQL = apstrSQL & "    翌月末最終仕入単価,"
			apstrSQL = apstrSQL & "    翌月末本部最終仕入単価,"
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---START
			if agstrKonSimeYMD < objRS(9) then
			    apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			else
			    apstrSQL = apstrSQL & "    当月末最終仕入日,"
			    apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			end if
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---END
			apstrSQL = apstrSQL & "    ﾕｰｻﾞID,"
			apstrSQL = apstrSQL & "    更新日付"
			apstrSQL = apstrSQL & ") VALUES ("
			apstrSQL = apstrSQL & aglngKigyoCd & ","      '企業CD
			apstrSQL = apstrSQL & objRS(3) & ","          '店舗CD
			apstrSQL = apstrSQL & objRS(4) & ","          '部門CD
			apstrSQL = apstrSQL & "'" & objRS(5) & "',"   '企業食材CD
			apstrSQL = apstrSQL & "'" & agstrKonYM & "'," '年月
			''###2013/10/10 Ver 005 現在庫数・現在庫金額を０に変更 by minenaga ---START
			If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(12)) = 1) = False Then
			    apstrSQL = apstrSQL & objRS(6) & ","          '現在庫数
			    apstrSQL = apstrSQL & objRS(7) & ","          '現在庫金額
			    apstrSQL = apstrSQL & objRS(13) & ","          '現移動平均単価
			else
			    apstrSQL = apstrSQL & "0,"          '現在庫数
			    apstrSQL = apstrSQL & "0,"          '現在庫金額
			    apstrSQL = apstrSQL & "0,"          '現移動平均単価
			end if
			''###2013/10/10 Ver 005 現在庫数・現在庫金額を０に変更 by minenaga ---END
			'apstrSQL = apstrSQL & objRS(6) & ","          '現在庫数
			'apstrSQL = apstrSQL & objRS(7) & ","          '現在庫金額
			
			if agstrKonSimeYMD >= objRS(9) then
			    ''経費条件を追加
			    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(12)) = 1) = False Then
				    apstrSQL = apstrSQL & objRS(6) & ","      '当月本部移動入庫数
				    apstrSQL = apstrSQL & objRS(7) & ","      '当月本部移動入庫金額
				else
				    apstrSQL = apstrSQL & "0,"                '当月本部移動入庫数
				    apstrSQL = apstrSQL & "0,"                '当月本部移動入庫金額
				end If
			else
				apstrSQL = apstrSQL & "0,"                '当月本部移動入庫数
				apstrSQL = apstrSQL & "0,"                '当月本部移動入庫金額
			end if			
			apstrSQL = apstrSQL & objRS(8) & ","          '当月末最終仕入単価
			apstrSQL = apstrSQL & objRS(8) & ","          '当月末本部最終仕入単価
			if agstrKonSimeYMD >= objRS(9) then
				apstrSQL = apstrSQL & "0,"                '翌月本部移動入庫数
				apstrSQL = apstrSQL & "0,"                '翌月本部移動入庫金額
			else
			    ''経費条件を追加
			    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(12)) = 1) = False Then
				    apstrSQL = apstrSQL & objRS(6) & ","      '翌月本部移動入庫数
				    apstrSQL = apstrSQL & objRS(7) & ","      '翌月本部移動入庫金額
				else
				    apstrSQL = apstrSQL & "0,"                '翌月本部移動入庫数
				    apstrSQL = apstrSQL & "0,"                '翌月本部移動入庫金額
				end If
			end if
			apstrSQL = apstrSQL & objRS(8) & ","          '翌月末最終仕入単価
			apstrSQL = apstrSQL & objRS(8) & ","          '翌月末本部最終仕入単価
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---START
			if agstrKonSimeYMD < objRS(9) then
			    apstrSQL = apstrSQL & "'" & objRS(9) & "'," '翌月末最終仕入日
			else
			    apstrSQL = apstrSQL & "'" & objRS(9) & "'," '当月末最終仕入日
			    apstrSQL = apstrSQL & "'" & objRS(9) & "'," '翌月末最終仕入日
			end if
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---END
			apstrSQL = apstrSQL & "'" & Session("LogonID") & "',"    'ﾕｰｻﾞID
			apstrSQL = apstrSQL & "'" & agstrKosinDate & "')"       '更新日付
			
				
		    objConn.EXECUTE apstrSQL,apintRecCont
    				
		    if err<>0 then
'				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    'ﾒｯｾｰｼﾞ表示
			    call asErrorHTML_DATA(SQL_NG)
			    exit function
		    else
'				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    end if
			
		else		    
		    Do until agobjRS.eof: Do
		        ''###2013/10/10 Ver 005 同一部門CD以外はスルー 2013/10/09　by峰永 ---START
		        if CStr(agobjRS(11)) <> Cstr(objRS(4)) Then
		            agobjRS.MoveNext
		            Exit Do
		        end if
		        ''###2013/10/10 Ver 005 同一部門CD以外はスルー 2013/10/09　by峰永 ---STOP
		
			    '--*---*---在庫Ｆチェック---*---*---
			    if agobjRS(10) <> agstrKonYM and  agobjRS(10) <> agstrJikaiYM then
				    call asErrorHTML_DATA(3)
				    exit function
			    end if
			    call csGetGetudoDate(agobjRS(10),right("00" & agstrKessanD,2),agintGetudoFlg,apstrKonYMD_F,apstrKonYMD_T)
    			
			    '--*---*---最新棚卸日取得---*---*---
			    apstrTanaYMD = "0000/00/00"
			    apstrKonTanaYMD = "0000/00/00"
			    if afGetTanaYMD(objRS(3),objRS(4),objRS(5),apstrKonYMD_F,apstrKonYMD_T,apstrTanaYMD,apstrKonTanaYMD) = false then	
				    exit function
			    end if
    			
			    '--*---*---更新処理---*---*---
			    apstrSQL = "UPDATE G_在庫F SET "
			    
			    'apstrSQL = apstrSQL & "現在庫数 = " & CCur(agobjRS(0)) + CCur(objRS(6)) & ","
				'apstrSQL = apstrSQL & "現在庫金額 = " & CCur(agobjRS(1)) + CCur(objRS(7)) & ","
		        
		        'if apstrKonYMD_T >= objRS(9) then          '今回締日≧振込日
			    '    apstrSQL = apstrSQL & "当月本部移動入庫数 = " & CCur(agobjRS(2)) + CCur(objRS(6)) & ","
			    '    apstrSQL = apstrSQL & "当月本部移動入庫金額 = " & CCur(agobjRS(3)) + CCur(objRS(7)) & ","
		        'else
			    '    apstrSQL = apstrSQL & "翌月本部移動入庫数 = " & CCur(agobjRS(6)) + CCur(objRS(6)) & ","
			    '    apstrSQL = apstrSQL & "翌月本部移動入庫金額 = " & CCur(agobjRS(7)) + CCur(objRS(7)) & ","
		        'end if
		        'if apstrTanaYMD >= objRS(9) then           '最新棚卸日≧振込日
			    '    if apstrTanaYMD <= apstrKonYMD_T then  '最新棚卸日≦今回締日
				'        apstrSQL = apstrSQL & "当月棚卸出庫数 = " & CCur(agobjRS(4)) + CCur(objRS(6)) & ","
				'        apstrSQL = apstrSQL & "当月棚卸出庫金額 = " & CCur(agobjRS(5)) + CCur(objRS(7)) & ","
			    '    else
				'        apstrSQL = apstrSQL & "翌月棚卸出庫数 = " & CCur(agobjRS(8)) + CCur(objRS(6)) & ","
				'        apstrSQL = apstrSQL & "翌月棚卸出庫金額 = " & CCur(agobjRS(9)) + CCur(objRS(7)) & ","
			    '    end if
		        'end if

			    ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 by峰永 ---START

			    if agstrKonSimeYMD < objRS(9) then
			        apstrSQL = apstrSQL & " 翌月末最終仕入日 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(9) & "' else 翌月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(8) & "' else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入単価 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(8) & "' else 翌月末最終仕入単価 end,"
			    else
			        apstrSQL = apstrSQL & "当月末最終仕入日 = case when (当月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & objRS(9) & "' else 当月末最終仕入日 end"
                    apstrSQL = apstrSQL & ",当月末本部最終仕入単価 = case when (当月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then " & objRS(8) & " else 当月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & ",当月末最終仕入単価 = case when (当月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & objRS(8) & "' else 当月末最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入日 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(9) & "' else 翌月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(8) & "'else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入単価 = case when (翌月末最終仕入日 <= '" & objRS(9) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & objRS(8) & "' else 翌月末最終仕入単価 end,"
                end if
			    ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 by峰永 ---END
    			
			    apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
			    apstrSQL = apstrSQL & "更新日付 = '" & agstrKosinDate & "' "
			    apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " AND"
			    apstrSQL = apstrSQL & "      店舗CD = " & objRS(3) & " AND"
			    ''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含める by峰永 ---START
		        if cint(agstrTankaKubun) = 0 then
		            apstrSQL = apstrSQL & "      部門CD = " & objRS(4) & " AND"
		        end if
		        ''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含める by峰永 ---STOP
			    'apstrSQL = apstrSQL & "      部門CD = " & objRS(4) & " AND"
			    apstrSQL = apstrSQL & "      企業食材CD = '" & objRS(5) & "'"
    			
			    objConn.EXECUTE apstrSQL,apintRecCont
    				
			    if err<>0 then
    '				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    'ﾒｯｾｰｼﾞ表示
				    call asErrorHTML_DATA(SQL_NG)
				    exit function
			    else
    '				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    end if
			    
			    ''###2013/10/10 Ver 005 常に部門単位で更新を行うものを分離 by峰永 ---START
			    apstrSQL = "UPDATE G_在庫F SET "
			    if apstrTanaYMD < objRS(9) then            '最新棚卸日＜振込日
    			
			        ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 2013/10/09　by峰永 ---START
			        ''科目計上区分=0 AND 経費区分=1以外のとき更新する
                    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(12)) = 1) = False Then
                        apstrSQL = apstrSQL & "現在庫数 = " & CCur(agobjRS(0)) + CCur(objRS(6)) & ","
			            apstrSQL = apstrSQL & "現在庫金額 = " & CCur(agobjRS(1)) + CCur(objRS(7)) & ","
			            
			            If CCur(agobjRS(0)) + CCur(objRS(6)) = CCur(0) then
			                apstrSQL = apstrSQL & "現移動平均単価 = 0, "
			            else
			                apstrSQL = apstrSQL & "現移動平均単価 = " & (CCur(agobjRS(1)) + CCur(objRS(7))) / (CCur(agobjRS(0)) + CCur(objRS(6))) & ","
			            end if			            
			            'apstrSQL = apstrSQL & "現移動平均単価 = CASE WHEN " & CCur(agobjRS(0)) + CCur(objRS(6)) & "= 0 Then 0 ELSE "
			            'apstrSQL = apstrSQL & (CCur(agobjRS(1)) + CCur(objRS(7))) / (CCur(agobjRS(0)) + CCur(objRS(6))) & " END, "
                    end if
                    ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 2013/10/09　by峰永 ---END
			    end if
			    
		        if apstrKonYMD_T >= objRS(9) then          '今回締日≧振込日
			        apstrSQL = apstrSQL & "当月本部移動入庫数 = " & CCur(agobjRS(2)) + CCur(objRS(6)) & ","
			        apstrSQL = apstrSQL & "当月本部移動入庫金額 = " & CCur(agobjRS(3)) + CCur(objRS(7)) & ","
		        else
			        apstrSQL = apstrSQL & "翌月本部移動入庫数 = " & CCur(agobjRS(6)) + CCur(objRS(6)) & ","
			        apstrSQL = apstrSQL & "翌月本部移動入庫金額 = " & CCur(agobjRS(7)) + CCur(objRS(7)) & ","
		        end if
		        if apstrTanaYMD >= objRS(9) then           '最新棚卸日≧振込日
			        if apstrTanaYMD <= apstrKonYMD_T then  '最新棚卸日≦今回締日
				        apstrSQL = apstrSQL & "当月棚卸出庫数 = " & CCur(agobjRS(4)) + CCur(objRS(6)) & ","
				        apstrSQL = apstrSQL & "当月棚卸出庫金額 = " & CCur(agobjRS(5)) + CCur(objRS(7)) & ","
			        else
				        apstrSQL = apstrSQL & "翌月棚卸出庫数 = " & CCur(agobjRS(8)) + CCur(objRS(6)) & ","
				        apstrSQL = apstrSQL & "翌月棚卸出庫金額 = " & CCur(agobjRS(9)) + CCur(objRS(7)) & ","
			        end if
		        end if
		        apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
			    apstrSQL = apstrSQL & "更新日付 = '" & agstrKosinDate & "' "
			    apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " AND"
			    apstrSQL = apstrSQL & "      店舗CD = " & objRS(3) & " AND"
		        apstrSQL = apstrSQL & "      部門CD = " & objRS(4) & " AND"
			    apstrSQL = apstrSQL & "      企業食材CD = '" & objRS(5) & "'"
    			
    			''経費のときのみ更新する
    			If Not (Cint(agstrKeihiKubun) = 0 And CInt(objRS(12)) = 1) Then
			        objConn.EXECUTE apstrSQL,apintRecCont
			    End if
    				
			    if err<>0 then
    '				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    'ﾒｯｾｰｼﾞ表示
				    call asErrorHTML_DATA(SQL_NG)
				    exit function
			    else
    '				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    end if
			    ''### Ver 005 常に部門単位で更新を行うものを分離 2013/10/15　by峰永 ---START
			    
			    '次データ読込
		        agobjRS.MoveNext
	        Loop Until 1: Loop
		end if
		
		''###2013/10/10 Ver 005 既存の最新日付で更新をかける by minenaga --START
		if cint(agstrTankaKubun) <> 0 then
		
		    For aplngforCount = 0 To 1 step 1
		
		        apstrSQL = "UPDATE G_在庫F SET "
		        'if agstrKonSimeYMD < objRS(9) then
		        if aplngforCount = 0 then
		            apstrSQL = apstrSQL & " 翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.仕入日 else 翌月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末最終仕入単価 end"
		        else
		            'apstrSQL = apstrSQL & " 当月末最終仕入日 = TMP_既存_在庫.仕入日"
                    'apstrSQL = apstrSQL & " ,当月末本部最終仕入単価 = TMP_既存_在庫.単価"
                    'apstrSQL = apstrSQL & " ,当月末最終仕入単価 = TMP_既存_在庫.単価"
                    apstrSQL = apstrSQL & " 当月末最終仕入日 = case when (当月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_既存_在庫.仕入日 else 当月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,当月末本部最終仕入単価 = case when (当月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,当月末最終仕入単価 = case when (当月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.仕入日 else 翌月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末最終仕入単価 end"
                end if
                
                apstrSQL = apstrSQL & " FROM G_在庫F "
                apstrSQL = apstrSQL & " INNER JOIN ("
                
                apstrSQL = apstrSQL & " SELECT G_在庫F.企業CD,"
                apstrSQL = apstrSQL & "      G_在庫F.店舗CD,"
                apstrSQL = apstrSQL & "      G_在庫F.企業食材CD, "
                apstrSQL = apstrSQL & "      TMP_在庫.仕入日,"
                if aplngforCount = 0 then
                'if agstrKonSimeYMD < objRS(9) then
                    apstrSQL = apstrSQL & "      MAX(G_在庫F.翌月末最終仕入単価) 単価"
                else
                    apstrSQL = apstrSQL & "      MAX(G_在庫F.当月末最終仕入単価) 単価"
                end if
                apstrSQL = apstrSQL & "      FROM G_在庫F"
                apstrSQL = apstrSQL & " INNER JOIN "
                apstrSQL = apstrSQL & " (SELECT 企業CD,"
                apstrSQL = apstrSQL & "      店舗CD,"
                apstrSQL = apstrSQL & "      企業食材CD, "
                if aplngforCount = 0 then
                'if agstrKonSimeYMD < objRS(9) then
                    apstrSQL = apstrSQL & "      MAX(翌月末最終仕入日) AS 仕入日"
                else
                    apstrSQL = apstrSQL & "      MAX(当月末最終仕入日) AS 仕入日"
                end if
                apstrSQL = apstrSQL & "      FROM G_在庫F"
                apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
                apstrSQL = apstrSQL & " AND 店舗CD = " & objRS(3)
                'apstrSQL = apstrSQL & " AND 部門CD <> "& objRS(4)
                apstrSQL = apstrSQL & " AND 企業食材CD = '" & objRS(5) & "'"
                if aplngforCount = 0 then
                'if agstrKonSimeYMD < objRS(9) then
                    apstrSQL = apstrSQL & " AND 翌月末最終仕入日 BETWEEN '" & agstrJikaiYM & "/01' AND '" & agstrJikaiSimeYMD & "'"
                else
                    apstrSQL = apstrSQL & " AND 当月末最終仕入日 BETWEEN '" & agstrKonYM & "/01' AND '" & agstrKonSimeYMD & "'"
                end if
                apstrSQL = apstrSQL & " GROUP BY 企業CD,企業食材CD,店舗CD) TMP_在庫"
                apstrSQL = apstrSQL & " ON TMP_在庫.企業CD = G_在庫F.企業CD"
                apstrSQL = apstrSQL & " AND TMP_在庫.店舗CD = G_在庫F.店舗CD"
                apstrSQL = apstrSQL & " AND TMP_在庫.企業食材CD = G_在庫F.企業食材CD"
                if aplngforCount = 0 then
                'if agstrKonSimeYMD < objRS(9) then
                    apstrSQL = apstrSQL & " AND TMP_在庫.仕入日 = G_在庫F.翌月末最終仕入日"
                else
                    apstrSQL = apstrSQL & " AND TMP_在庫.仕入日 = G_在庫F.当月末最終仕入日"
                end if
                apstrSQL = apstrSQL & " GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD,G_在庫F.企業食材CD,TMP_在庫.仕入日"
                apstrSQL = apstrSQL & " ) TMP_既存_在庫"
                apstrSQL = apstrSQL & " ON G_在庫F.企業CD = TMP_既存_在庫.企業CD "
                apstrSQL = apstrSQL & " AND G_在庫F.店舗CD = TMP_既存_在庫.店舗CD "
                apstrSQL = apstrSQL & " AND G_在庫F.企業食材CD = TMP_既存_在庫.企業食材CD "
                'apstrSQL = apstrSQL & " AND G_在庫F.部門CD = " & objRS(4)
             
                    			
	            objConn.EXECUTE apstrSQL,apintRecCont
    				
	            if err<>0 then
		            'ﾒｯｾｰｼﾞ表示
		            call asErrorHTML_DATA(SQL_NG)
		            exit function
	            end if
	            
	        Next
	        
	    end if
		''###2013/10/10 Ver 005 既存の最新日付で更新をかける by minenaga --END
		
		'クローズ
		agobjRS.close
		
		'-----***-----***-----振替元店舗分在庫F検索処理-----***-----***-----
		apstrSQL = ""
		apstrSQL = apstrSQL & "SELECT isnull(G_在庫F.現在庫数,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.現在庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.当月移動出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.当月移動出庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.当月棚卸出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.当月棚卸出庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.翌月移動出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.翌月移動出庫金額,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.翌月棚卸出庫数,0),"
		apstrSQL = apstrSQL & "       isnull(G_在庫F.翌月棚卸出庫金額,0),"
		apstrSQL = apstrSQL & "       G_在庫F.年月 "
		''###2013/10/10 Ver 005 振替元科目CD.経費区分,部門CDを追加 by 峰永
		apstrSQL = apstrSQL & ",G_在庫F.部門CD "
		apstrSQL = apstrSQL & "FROM   G_在庫F "
		apstrSQL = apstrSQL & "WHERE  G_在庫F.企業CD = " & aglngKigyoCd & " AND"
		apstrSQL = apstrSQL & "       G_在庫F.店舗CD = " & objRS(1) & " AND"
		
		''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含めて存在チェック 　by峰永 ---START
		if cint(agstrTankaKubun) = 0 then
		    apstrSQL = apstrSQL & "       G_在庫F.部門CD = " & objRS(2) & " AND"
		end if
		'apstrSQL = apstrSQL & "       G_在庫F.部門CD = 0 AND"       ''振替元部門CDは常に0
		''###2013/10/10 Ver 005 単価計算区分2=0のとき部門CDも含めて存在チェック 　by峰永 ---STOP
		'apstrSQL = apstrSQL & "       部門CD = " & objRS(2) & " AND"
		apstrSQL = apstrSQL & "       G_在庫F.企業食材CD = '" & objRS(5) & "'"
		
		agobjRS.Open apstrSQL,objConn,3
		
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
		
		
		''###2013/10/10 Ver 005 同一部門存在チェック by minenaga  ---START
		apintZaikoFlag = 0  ''同一部門在庫無し
		if agobjRS.eof = false then
		    
		    aparrReccordSet = agobjRs.GetRows
		    For aplngRecordCount = LBound(aparrReccordSet,2) to UBound(aparrReccordSet,2)
		        if Cstr(aparrReccordSet(11,aplngRecordCount)) = Cstr(objRS(2)) then
		            apintZaikoFlag = 1  ''同一部門在庫有
		            exit For
		        end if
		    Next
		    
		    agobjRS.MoveFirst   ''開始位置を戻す
		end if
		''###2013/10/10 Ver 005 同一部門存在チェック by minenaga  ---END
	
		if agobjRS.eof or apintZaikoFlag = 0 then

			'--*---*---登録処理---*---*---
			apstrSQL = ""
			apstrSQL = apstrSQL & "INSERT INTO G_在庫F ("
			apstrSQL = apstrSQL & "    企業CD,"
			apstrSQL = apstrSQL & "    店舗CD,"
			apstrSQL = apstrSQL & "    部門CD,"
			apstrSQL = apstrSQL & "    企業食材CD,"
			apstrSQL = apstrSQL & "    年月,"
			apstrSQL = apstrSQL & "    現在庫数,"
			apstrSQL = apstrSQL & "    現在庫金額,"
			apstrSQL = apstrSQL & "    現移動平均単価,"
			apstrSQL = apstrSQL & "    当月移動出庫数,"
			apstrSQL = apstrSQL & "    当月移動出庫金額,"
			apstrSQL = apstrSQL & "    当月末最終仕入単価,"
			apstrSQL = apstrSQL & "    当月末本部最終仕入単価,"
			apstrSQL = apstrSQL & "    翌月移動出庫数,"
			apstrSQL = apstrSQL & "    翌月移動出庫金額,"
			apstrSQL = apstrSQL & "    翌月末最終仕入単価,"
			apstrSQL = apstrSQL & "    翌月末本部最終仕入単価,"
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---START
			if agstrKonSimeYMD < objRS(9) then
			    'apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			else
			    'apstrSQL = apstrSQL & "    当月末最終仕入日,"
			    'apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			end if
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---END
			apstrSQL = apstrSQL & "    ﾕｰｻﾞID,"
			apstrSQL = apstrSQL & "    更新日付"
			apstrSQL = apstrSQL & ") VALUES ("
			apstrSQL = apstrSQL & aglngKigyoCd & ","               '企業CD
			apstrSQL = apstrSQL & objRS(1) & ","                   '店舗CD
			apstrSQL = apstrSQL & objRS(2) & ","                   '部門CD
			apstrSQL = apstrSQL & "'" & objRS(5) & "',"            '企業食材CD
			apstrSQL = apstrSQL & "'" & agstrKonYM & "',"          '年月

			''###2013/10/10 Ver 005 現在庫数・現在庫金額を０に変更 by minenaga ---START
			If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(15)) = 1) = False Then
			    apstrSQL = apstrSQL & "-1 * " & objRS(6) & ","         '現在庫数
			    apstrSQL = apstrSQL & "-1 * " & objRS(7) & ","         '現在庫金額
			    apstrSQL = apstrSQL & objRS(13) & ","                  '現移動平均単価
			    'apstrSQL = apstrSQL & objRS(8) & ","                  '現移動平均単価
			else
			    apstrSQL = apstrSQL & "0,"          '現在庫数
			    apstrSQL = apstrSQL & "0,"          '現在庫金額
			    apstrSQL = apstrSQL & "0,"          '現移動平均単価
			end if
			
			''###2013/10/10 Ver 005 現在庫数・現在庫金額を０に変更 by minenaga ---END
			'apstrSQL = apstrSQL & "-1 * " & objRS(6) & ","         '現在庫数
			'apstrSQL = apstrSQL & "-1 * " & objRS(7) & ","         '現在庫数
			'apstrSQL = apstrSQL & objRS(8) & ","                   '現移動平均単価
			if agstrKonSimeYMD >= objRS(9) then
			    ''経費条件を追加
			    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(15)) = 1) = False Then
				    apstrSQL = apstrSQL & objRS(6) & ","               '当月移動出庫数
				    apstrSQL = apstrSQL & objRS(7) & ","               '当月移動出庫金額
				else
				    apstrSQL = apstrSQL & "0,"                         '当月移動出庫数
				    apstrSQL = apstrSQL & "0,"                         '当月移動出庫金額
				end If
			else
				apstrSQL = apstrSQL & "0,"                         '当月移動出庫数
				apstrSQL = apstrSQL & "0,"                         '当月移動出庫金額
			end if			
			apstrSQL = apstrSQL & objRS(8) & ","                   '当月末最終仕入単価
			apstrSQL = apstrSQL & objRS(8) & ","                   '当月末本部最終仕入単価
			if agstrKonSimeYMD >= objRS(9) then
				apstrSQL = apstrSQL & "0,"                         '翌月移動出庫数
				apstrSQL = apstrSQL & "0,"                         '翌月移動出庫金額
			else
			    ''経費条件を追加
			    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(15)) = 1) = False Then
				    apstrSQL = apstrSQL & objRS(6) & ","               '翌月移動出庫数
				    apstrSQL = apstrSQL & objRS(7) & ","               '翌月移動出庫金額
				else
				    apstrSQL = apstrSQL & "0,"                         '翌月移動出庫数
				    apstrSQL = apstrSQL & "0,"     
				end If
			end if
			apstrSQL = apstrSQL & objRS(8) & ","                   '翌月末最終仕入単価
			apstrSQL = apstrSQL & objRS(8) & ","                   '翌月末本部最終仕入単価
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---START
			if agstrKonSimeYMD < objRS(9) then
			    'apstrSQL = apstrSQL & "'" & objRS(9) & "'," '翌月末最終仕入日
			else
			    'apstrSQL = apstrSQL & "'" & objRS(9) & "'," '当月末最終仕入日
			    'apstrSQL = apstrSQL & "'" & objRS(9) & "'," '翌月末最終仕入日
			end if
			''###2013/10/10 Ver 005 当月末・翌月末最終仕入日を追加 by minenaga ---END
			apstrSQL = apstrSQL & "'" & Session("LogonID") & "',"   'ﾕｰｻﾞID
			apstrSQL = apstrSQL & "'" & agstrKosinDate & "')"      '更新日付
				
		    objConn.EXECUTE apstrSQL,apintRecCont
				
			if err<>0 then
				'ﾒｯｾｰｼﾞ表示
				call asErrorHTML_DATA(SQL_NG)
				exit function
			end if
		else
		    Do until agobjRS.eof: Do
		        ''###2013/10/10 Ver 005 同一部門CD以外はスルー 　by峰永 ---START
		        if CStr(agobjRS(11)) <> Cstr(objRS(2)) Then
		            agobjRS.MoveNext
		            Exit Do
		        end if
		        ''###2013/10/10 Ver 005 同一部門CD以外はスルー  by峰永 ---STOP
		        
			    '--*---*---在庫Ｆチェック---*---*---
			    if agobjRS(10) <> agstrKonYM and  agobjRS(10) <> agstrJikaiYM then
				    call asErrorHTML_DATA(3)
				    exit function
			    end if
			    call csGetGetudoDate(agobjRS(10),right("00" & agstrKessanD,2),agintGetudoFlg,apstrKonYMD_F,apstrKonYMD_T)
    			
			    '--*---*---最新棚卸日取得---*---*---
			    apstrTanaYMD = "0000/00/00"
			    apstrKonTanaYMD = "0000/00/00"
			    if afGetTanaYMD(objRS(1),objRS(2),objRS(5),apstrKonYMD_F,apstrKonYMD_T,apstrTanaYMD,apstrKonTanaYMD) = false then
				    exit function
			    end if
    			
    			'--*---*---振替元の仕入単価・仕入日は更新しない---*---*---
    			
			    
			    ''### Ver 005 常に部門単位で更新を行うものを分離 2013/10/15　by峰永 ---START
			    apstrSQL = "UPDATE G_在庫F SET "
			    
			    ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 　by峰永 ---START
	            ''科目計上区分=0 AND 経費区分=1以外のとき更新する
	            if apstrTanaYMD < objRS(9) then            '最新棚卸日＜振込日
                    If (Cint(agstrKeihiKubun) = 0 And CInt(objRS(15)) = 1) = False Then
                        apstrSQL = apstrSQL & "現在庫数 = " & CCur(agobjRS(0)) - CCur(objRS(6)) & ","
			            apstrSQL = apstrSQL & "現在庫金額 = " & CCur(agobjRS(1)) - CCur(objRS(7)) & ","
			            
			            If CCur(agobjRS(0)) - CCur(objRS(6)) = CCur(0) then
		                    apstrSQL = apstrSQL & "現移動平均単価 = 0, "
		                else
		                    apstrSQL = apstrSQL & "現移動平均単価 = " & (CCur(agobjRS(1)) - CCur(objRS(7))) / (CCur(agobjRS(0)) - CCur(objRS(6))) & ","
		                end if		
			            
			            'apstrSQL = apstrSQL & "現移動平均単価 = CASE WHEN " & CCur(agobjRS(0)) + CCur(objRS(6)) & "= 0 Then 0 ELSE "
		                'apstrSQL = apstrSQL & (CCur(agobjRS(1)) - CCur(objRS(7))) / (CCur(agobjRS(0)) - CCur(objRS(6))) & " END, "
                    end if
                end if
                ''###2013/10/10 Ver 005 科目CD,配送パターンCD追加処理 　by峰永 ---END
                
		        if apstrKonYMD_T >= objRS(9) then          '今回締日≧振込日
				    apstrSQL = apstrSQL & "当月移動出庫数 = " & CCur(agobjRS(2)) + CCur(objRS(6)) & ","
				    apstrSQL = apstrSQL & "当月移動出庫金額 = " & CCur(agobjRS(3)) + CCur(objRS(7)) & ","
			    else
				    apstrSQL = apstrSQL & "翌月移動出庫数 = " & CCur(agobjRS(6)) + CCur(objRS(6)) & ","
				    apstrSQL = apstrSQL & "翌月移動出庫金額 = " & CCur(agobjRS(7)) + CCur(objRS(7)) & ","
    				
			    end if
			    if apstrTanaYMD >= objRS(9) then           '最新棚卸日≧振込日
				    if apstrTanaYMD <= apstrKonYMD_T then  '最新棚卸日≦今回締日
					    apstrSQL = apstrSQL & "当月棚卸出庫数 = " & CCur(agobjRS(4)) - CCur(objRS(6)) & ","
					    apstrSQL = apstrSQL & "当月棚卸出庫金額 = " & CCur(agobjRS(5)) - CCur(objRS(7)) & ","
				    else
					    apstrSQL = apstrSQL & "翌月棚卸出庫数 = " & CCur(agobjRS(8)) - CCur(objRS(6)) & ","
					    apstrSQL = apstrSQL & "翌月棚卸出庫金額 = " & CCur(agobjRS(9)) - CCur(objRS(7)) & ","
				    end if
			    end if
		        apstrSQL = apstrSQL & " ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
			    apstrSQL = apstrSQL & " 更新日付 = '" & agstrKosinDate & "' "
			    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd & " AND"
			    apstrSQL = apstrSQL & "      店舗CD = " & objRS(1) & " AND"
	            apstrSQL = apstrSQL & "      部門CD = " & objRS(2) & " AND"
			    apstrSQL = apstrSQL & "      企業食材CD = '" & objRS(5) & "'"
    			
    			''経費のときのみ更新する
    			If Not (Cint(agstrKeihiKubun) = 0 And CInt(objRS(15)) = 1) Then
			        objConn.EXECUTE apstrSQL,apintRecCont
			    End if
    				
			    if err<>0 then
				    'ﾒｯｾｰｼﾞ表示
				    call asErrorHTML_DATA(SQL_NG)
				    exit function
			    end if
			    ''### Ver 005 常に部門単位で更新を行うものを分離 2013/10/15　by峰永 ---START
			    
			    '次データ読込
		        agobjRS.MoveNext
	        Loop Until 1: Loop
		end if
		
		'クローズ
		agobjRS.close
		
		'次データ読込
		objRS.MoveNext
	Loop
	
	'クローズ
	objRS.close
	
	afZaikoTouroku = true
	
end Function
%>

<%
function afNyukaTouroku()
'************************************************************************
'*  関数名　　: afNyukaTouroku() 
'*  版数　　　: 001
'*  機能概要　: 入荷予定ファイル更新
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする  by toho大森
'*            : 2013/10/10 Ver 005 配送パターンCDを追加する by minenaga
'************************************************************************

	Dim apstrSQL			'ＳＱＬ文

On error resume next

	afNyukaTouroku = false
	
	'--*---*---データ検索---*---*---
	'SQL文作成
	apstrSQL = "SELECT 企業CD,振替元店舗CD,振替元部門CD,振替先店舗CD,振替先部門CD,企業食材CD, "
	apstrSQL = apstrSQL & "ISNULL(振替数量,0),ISNULL(振替金額,0),ISNULL(振替単価,0),振替日, "
	apstrSQL = apstrSQL & "納品日,発注日 "
	'科目追加
	apstrSQL = apstrSQL & ",科目CD "
	''###2013/10/10 Ver 005 配送パターンCDを追加する by minenaga
	apstrSQL = apstrSQL & ",配送パターンCD "
	apstrSQL = apstrSQL & "FROM   G_振替F "
	apstrSQL = apstrSQL & "WHERE  企業CD = " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "AND    ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	apstrSQL = apstrSQL & "AND    更新日付 = '" & agstrKosinDate & "' "

	objRS.Open apstrSQL,objConn,3
		
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		agintError = 1
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end if
	
	Do until objRS.eof
		apstrSQL = "UPDATE G_入荷予定F "
		apstrSQL = apstrSQL & "SET 振替ID = G_振替F.ID, "
		apstrSQL = apstrSQL & "振替確定ﾌﾗｸﾞ = 1, "
		apstrSQL = apstrSQL & "振替確定日時 = G_振替F.確定日時, "
		apstrSQL = apstrSQL & "出荷数量 =" & objRS(6) & ", "
		apstrSQL = apstrSQL & "出荷金額 =" & objRS(7) & ", "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		apstrSQL = apstrSQL & "更新日付 = '" & agstrKosinDate & "' "

		apstrSQL = apstrSQL & "FROM G_入荷予定F INNER JOIN G_振替F "
		apstrSQL = apstrSQL & "ON G_入荷予定F.企業CD = G_振替F.企業CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = G_振替F.科目CD "
		apstrSQL = apstrSQL & " AND G_入荷予定F.納品日 = G_振替F.納品日 "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
		apstrSQL = apstrSQL & " WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = " & objRS(3) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = " & objRS(4) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & objRS(12) & " "
		apstrSQL = apstrSQL & " AND G_入荷予定F.納品日 = '" & objRS(10) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.発注日 = '" & objRS(11) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = '" & objRS(5) & "' "
		''###2013/10/10 Ver 005 配送パターンCDを追加する by minenaga
		apstrSQL = apstrSQL & "AND G_入荷予定F.配送パターンCD = " & objRS(13) & " "
			
		objConn.EXECUTE apstrSQL
				
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
		
		'次データ読込
		objRS.MoveNext
	Loop
	
	'クローズ
	objRS.close
	
	afNyukaTouroku = true
	
end Function
%>
<%
function afGetTanaYMD(xTenpoCd,xBumonCd,xSyokuCd,xKonYMD_F,xKonYMD_T,xYMD,xKonYMD)
'************************************************************************
'*  関数名　　: function afGetTanaYMD() 
'*  版数　　　: 001
'*  機能概要　: 最新棚卸日取得
'*  引数　　　: xTenpoCd  [In]  店舗CD
'*  　　　　　: xBumonCd  [In]  部門CD
'*  　　　　　: xSyokuCd  [In]  企業食材CD
'*  　　　　　: xKonYMD_F [In]  今回締年月開始日
'*  　　　　　: xKonYMD_T [In]  今回締年月終了日
'*  　　　　　: xYMD      [Out] 最新棚卸日
'*  　　　　　: xKonYMD   [Out] 今回締年月最新棚卸日
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'最新棚卸日
	Dim apobjRS
	Dim apintIdx                '添字

On error resume next
	
	afGetTanaYMD = false 
	
	xYMD = "0000/00/00"
	xKonYMD = "0000/00/00"
	
	Set apobjRS=server.CreateObject ("ADODB.Recordset")
	
	for apintIdx= 0 to 1 
	
		apstrSQL =""
		apstrSQL = apstrSQL & "SELECT   MAX(年月日) AS 年月日 " 
		apstrSQL = apstrSQL & "FROM     G_棚卸F "
		apstrSQL = apstrSQL & "WHERE    企業CD = " & aglngKigyoCd & " AND"
		apstrSQL = apstrSQL & "         店舗CD = " & xTenpoCd & " AND"
		apstrSQL = apstrSQL & "         部門CD = " & xBumonCd & " AND"
		apstrSQL = apstrSQL & "         企業食材CD = '" & xSyokuCd & "' "
		if apintIdx = 1 then
			apstrSQL = apstrSQL & " AND 年月日 >= '" & xKonYMD_F & "'"
			apstrSQL = apstrSQL & " AND 年月日 <= '" & xKonYMD_T & "' "
		end if
		apstrSQL = apstrSQL & "GROUP BY 企業CD,店舗CD,部門CD,企業食材CD"
	
		apobjRS.Open apstrSQL,objConn,3
	
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
		
		if apintIdx = 0 then
			if apobjRS.eof then
				xYMD = "0000/00/00"
			else
				xYMD = apobjRS(0)
			end if
		else
			if apobjRS.eof then
				xKonYMD = "0000/00/00"
			else
				xKonYMD = apobjRS(0)
			end if
		end if
	
		'クローズ
		apobjRS.close
	
	next
	
	Set apobjRS = Nothing
	
	afGetTanaYMD = true

End function
%>
<%
function afWkKosin()
'************************************************************************
'*  関数名　　: afWkKosin() 
'*  版数　　　: 001
'*  機能概要　: 明細データをＷＫファイルに更新
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*            : 2013/10/10 Ver 005 配送パターンを追加 by minenaga
'************************************************************************
	Dim apintRecCont      '
	Dim apintIdx          '添字
	Dim apstrSQL          'ＳＱＬ文
	Dim apchkKakutei      '確定指定
	Dim apstrFuriYMD      '振替日
	Dim apstrSakiTenpoCd  '振替先店舗CD
	Dim apstrSakiBumonCd  '振替先部門CD
	Dim apstrMotoTenpoCd  '振替元店舗CD
	Dim apstrKamokuCd     '科目CD
	Dim aplngDispCnt      '表示件数
	Dim apstrHaisouPattern '配送パターン

	afWkKosin = false

On error resume next
	
	'ファイル更新日付取得(yyyy/mm/dd hh:mm:ss)
	agstrKosinDate=cfSetDatetime()
	
	'--*---*---データ取得---*---*---
	apstrFuriYMD = split(Request("hidFuriYMD"),",")         '振替日
	apstrSakiTenpoCd = split(Request("hidSakiTenpoCd"),",") '振替先店舗CD
	apstrSakiBumonCd = split(Request("hidSakiBumonCd"),",") '振替先部門CD
	apstrMotoTenpoCd = split(Request("hidMotoTenpoCd"),",") '振替元店舗CD
	apstrKamokuCd = split(Request("hidKamokuCd"),",")		'科目CD

	aplngDispCnt     = Request("hidDispCnt")                '表示件数
	apchkKakutei = split(Request("hidKakutei"),",")			'確定
	
	''###2013/10/10 Ver 005 配送パターンCD 追加 by minenaga
	apstrHaisouPattern = split(Request("hidHaisouPattern"),",") '配送パターン
	
	'データベース接続
'	call cfConnectDatabase		
	
	for apintIdx = 0 to Clng(aplngDispCnt) step 1
		'--*---*---更新処理---*---*---
		apstrSQL = ""
		apstrSQL = apstrSQL & "UPDATE WG_本部振替未確定一覧 SET "
		apstrSQL = apstrSQL & "      確定指定 = " & apchkKakutei(apintIdx) & " "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " AND" 
		apstrSQL = apstrSQL & "      SESSIONID = '" & SESSION.SessionID & "' AND" 
		apstrSQL = apstrSQL & "      作成日時 = '" & agstrWKDate & "' AND" 
		apstrSQL = apstrSQL & "      振替日 = '" & trim(apstrFuriYMD(apintIdx)) & "' AND" 
		apstrSQL = apstrSQL & "      振替先店舗CD = " & trim(apstrSakiTenpoCd(apintIdx)) & " AND" 
		apstrSQL = apstrSQL & "      振替先部門CD = " & trim(apstrSakiBumonCd(apintIdx)) & " AND" 
		apstrSQL = apstrSQL & "      振替元店舗CD = " & trim(apstrMotoTenpoCd(apintIdx)) & " AND"
		''###2013/10/10 Ver 005 配送パターンCD 追加 by minenaga
		if trim(apstrHaisouPattern(apintIdx)) = "" then
		    apstrSQL = apstrSQL & "      配送パターンCD IS NULL AND"
		else
		    apstrSQL = apstrSQL & "      配送パターンCD = " & trim(apstrHaisouPattern(apintIdx)) & " AND"
		end if
		apstrSQL = apstrSQL & "      科目CD = " & trim(apstrKamokuCd(apintIdx)) 
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
	next
	
	'データベース接続解除
'	call cfCloseDatabase
	
	afWkKosin = true
	
end Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx	'ループカウンタ
	'HTML作成
	
%>
<body>
    <!--ボタン・件数部-->
    <form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai">
    <table align="center" border="0" cellspacing="0" cellpadding="0" width="740">
        <tr>
            <td>
                <input type="button" value="全選択" name="btnUp" style="width: 75px" width="75" onclick="asChkChgVal(true);">
            </td>
            <td>
                <input type="button" value="選択解除" name="btnUp" style="width: 75px" width="75" onclick="asChkChgVal(false);">
            </td>
            <%'ページ判定処理%>
            <%select case agblnResultFlg%>
            <%'初回検索時,残りデータ無しの処理%>
            <%case BUTTON_NONE%>
            <td width="25%">
                <label style="width: 75px" width="75">
                </label>
            </td>
            <%'最後のページのときの処理%>
            <%case BUTTON_BACK%>
            <td width="25%" align="right">
                <input type="button" value="前のデータ" name="btnBefore" style="width: 75px" width="75"
                    onclick="afSetKakutei();frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();">
            </td>
            <%'途中のページのときの処理%>
            <%case BUTTON_BOTH%>
            <td width="25%" align="right">
                <input type="button" value="前のデータ" name="btnBefore" style="width: 75px" width="75"
                    onclick="afSetKakutei();frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();">
            </td>
            <%'最初のページのときの処理%>
            <%case BUTTON_NEXT%>
            <td width="25%" align="right">
                <label style="width: 75px" width="75">
                </label>
            </td>
            <%end select%>
            <td width="50%" align="center">
                <table width="200" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>"
                    bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
                    <tr>
                        <td nowrap align="center" bgcolor="<% = GG_TABLE_TITLE %>" height="21px">
                            <font color="white">件数：</font> <font color="white"><strong>
                                <% = aglngTotalData %></strong></font> <font color="white">件（<% = agintRcdNum/agintHyoujiKensu+1%>
                                    /
                                    <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ） </font>
                        </td>
                    </tr>
                </table>
            </td>
            <td width="25%" align="left">
                <%if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then%>
                <input type="button" value="次のデータ" name="btnAfter" style="width: 75px" width="75"
                    onclick="afSetKakutei();frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();">
                <%end if%>
            </td>
            <%call asKekkaTbl%>
        </tr>
    </table>
    </form>
</body>
</html>
<%
end sub
%>
<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx	'ループカウンタ
%>

<script language="JavaScript">

	//確定指定をﾁｪｯｸ
	function asChkChgVal(apbolChkFlg){
		
		if (frmMeisai.chkKakutei.length == null) {
			if (frmMeisai.chkKakutei.disabled == false){
				frmMeisai.chkKakutei.checked = apbolChkFlg;
			}
		}else{
			for (var i = 0;i<=<%=ubound(agstrTblData,2)%>;i++){
				if (frmMeisai.chkKakutei[i].disabled == false){
					frmMeisai.chkKakutei[i].checked = apbolChkFlg;
				}
			 }
		}
	}
	
	//選択にﾃﾞｰﾀｾｯﾄ
	function afSetKakutei(){
		var xCnt;
		var xPageCnt;
		
		xPageCnt = <%=agintPageCnt%>;
		xCnt = 0
		
		if (frmMeisai.chkKakutei.length == null) {
			if (frmMeisai.chkKakutei.checked == true) {
				frmMeisai.hidKakutei.value = '1';
				xCnt = eval(xCnt) + 1;
			}else{
				frmMeisai.hidKakutei.value = '0';
			}
		}else{
			for (var i = 0;i<=<%=ubound(agstrTblData,2)%>;i++){
				if (frmMeisai.chkKakutei[i].checked == true){
					frmMeisai.hidKakutei[i].value = '1';
					xCnt = eval(xCnt) + 1;
				}else{
					frmMeisai.hidKakutei[i].value = '0';
				}
			}		
		}
		
		if (eval(xCnt) != eval(xPageCnt)){
			frmMeisai.hidAllCnt.value = eval(frmMeisai.hidOutCnt.value) + eval(xCnt) - eval(xPageCnt);
		}else{
			frmMeisai.hidAllCnt.value = eval(frmMeisai.hidOutCnt.value) + eval(xCnt)
		}
	}
	
	//確定件数ﾁｪｯｸ
	function afChkKakutei(){
		
		if (frmMeisai.hidAllCnt.value == 0){
			alert("１件も確定指定されていません");
			return false;
		}
		return true;
	}
	
</script>

<center>
    <table width="760px" height="24px" align="center" border="1" cellspacing="1" cellpadding="2"
        bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>"
        bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
        <tr>
            <td nowrap width="8%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">確定指定</font>
            </td>
            <td nowrap width="11%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">振替日</font>
            </td>
            <td nowrap width="19%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">振替先店舗名</font>
            </td>
            <td nowrap width="16%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">部門名</font>
            </td>
            <td nowrap width="19%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">配送部門</font>
            </td>
            <% ''###2013/10/10 Ver 005 配送パターン追加 by minenaga %>
            <td nowrap width="19%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">配送パターン</font>
            </td>
            <td nowrap width="14%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">科目</font>
            </td>
            <td nowrap width="13%" height="26px" bgcolor="<% = GG_TABLE_TITLE %>" align="center">
                <font color="white">発注金額</font>
            </td>
        </tr>
        <%for apintIdx = 0 to Ubound(agstrTblData,2)%>
        <tr>
            <!--確定指定-->
            <td nowrap width="8%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="center">
                <%if agstrSysDate > agstrJikaiSimeYMD then%>
                <%if agstrTblData(1,apintIdx) <= agstrZenSimeYMD or agstrTblData(1,apintIdx) > agstrJikaiSimeYMD then%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>" disabled>
                <%else%>
                <%if agstrTblData(0,apintIdx) = "1" then%>
                <%agintPageCnt = agintPageCnt + 1%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>" checked>
                <%else%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>">
                <%end if%>
                <%end if%>
                <%else%>
                <%'if agstrTblData(1,apintIdx) <= agstrZenSimeYMD or agstrTblData(1,apintIdx) > agstrSysDate then
					  '未来日付は確定不可 ⇒ 解除：確定OKとする
					  if agstrTblData(1,apintIdx) <= agstrZenSimeYMD or agstrTblData(1,apintIdx) > agstrJikaiSimeYMD then%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>" disabled>
                <%else%>
                <%if agstrTblData(0,apintIdx) = "1" then%>
                <%agintPageCnt = agintPageCnt + 1%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>" checked>
                <%else%>
                <input type="checkbox" name="chkKakutei" value="<%=agstrTblData(0,apintIdx)%>">
                <%end if%>
                <%end if%>
                <%end if%>
                <input type="hidden" name="hidKakutei" value="<%=agstrTblData(0,apintIdx)%>">
            </td>
            <!--振替日-->
            <td nowrap width="11%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="center">
                <%if agstrTblData(9,apintIdx) <= agstrZenSimeYMD then%>
                <a href="javascript:asOpenWin(<%=aglngKigyoCd%>,<%=aglngTenpoCd%>
					,'<%=replace(agstrTblData(9,apintIdx),"&","＆")%>',1,<%=agstrTblData(6,apintIdx)%>
					,'<%=replace(agstrTblData(7,apintIdx),"&","＆")%>',0,'未設定'
					,<%=agstrTblData(2,apintIdx)%>,'<%=replace(agstrTblData(3,apintIdx),"&","＆")%>'
					,<%=agstrTblData(4,apintIdx)%>,'<%=replace(agstrTblData(5,apintIdx),"&","＆")%>',0
					,<%=agstrTblData(10,apintIdx)%>,'<%=replace(agstrTblData(11,apintIdx),"&","＆")%>');">
                    <%else%>
                    <a href="javascript:asOpenWin(<%=aglngKigyoCd%>,<%=aglngTenpoCd%>,
					'<%=replace(agstrTblData(9,apintIdx),"&","＆")%>',0,<%=agstrTblData(6,apintIdx)%>
					,'<%=replace(agstrTblData(7,apintIdx),"&","＆")%>',0,'未設定'
					,<%=agstrTblData(2,apintIdx)%>,'<%=replace(agstrTblData(3,apintIdx),"&","＆")%>'
					,<%=agstrTblData(4,apintIdx)%>,'<%=replace(agstrTblData(5,apintIdx),"&","＆")%>',0
					,<%=agstrTblData(10,apintIdx)%>,'<%=replace(agstrTblData(11,apintIdx),"&","＆")%>');">
                        <%end if%>
                        <%= cfSetSpace(agstrTblData(1,apintIdx)) %>
                        <input type="hidden" name="hidFuriYMD" value="<%=agstrTblData(1,apintIdx)%>">
            </td>
            <!--振替先店舗-->
            <td nowrap width="19%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="left">
                <%= cfSetSpace(agstrTblData(3,apintIdx)) %>
                <input type="hidden" name="hidSakiTenpoCd" value="<%=agstrTblData(2,apintIdx)%>">
            </td>
            <!--部門名-->
            <td nowrap width="16%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="left">
                <%= cfSetSpace(agstrTblData(5,apintIdx)) %>
                <input type="hidden" name="hidSakiBumonCd" value="<%=agstrTblData(4,apintIdx)%>">
            </td>
            <!--配送部門-->
            <td nowrap width="19%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="left">
                <%= cfSetSpace(agstrTblData(7,apintIdx)) %>
                <input type="hidden" name="hidMotoTenpoCd" value="<%=agstrTblData(6,apintIdx)%>">
            </td>
            <% ''###2013/10/10 Ver 005 配送パターン追加 by minenaga %>
            <!--配送パターン-->
            <td nowrap width="19%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="left">
                <%= cfSetSpace(agstrTblData(13,apintIdx)) %>
                <input type="hidden" name="hidHaisouPattern" value="<%=agstrTblData(12,apintIdx)%>">
            </td>
            <!--科目-->
            <td nowrap width="14%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="left">
                <%= cfSetSpace(agstrTblData(11,apintIdx)) %>
                <input type="hidden" name="hidKamokuCd" value="<%=agstrTblData(10,apintIdx)%>">
            </td>
            <!--発注金額-->
            <td nowrap width="13%" height="23px" bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                <%= formatnumber(agstrTblData(8,apintIdx),0,-1,0,-1)%>
            </td>
        </tr>
        <%next%>
        <input type="hidden" name="hidKensakuHoukou"          value="1">
        <input type="hidden" name="hidRcdNumber"              value="<% = agintRcdNum %>">
        <input type="hidden" name="hidTotalData"              value="<% = aglngTotalData %>">
        <input type="hidden" name="hidHyoujiKensu"            value="<% = agintHyoujiKensu %>">
        <input type="hidden" name="hidPhase"                  value="1">
        <input type="hidden" name="hidDispCnt"                value="<% = Ubound(agstrTblData,2)%>">
        <input type="hidden" name="hidWKDate"                 value="<% = agstrWKDate%>">
        <input type="hidden" name="hidAllCnt"                 value="<% = agintAllCnt %>">
        <input type="hidden" name="hidZaikoShimeJyokyoYM"     value="<% = apstrZaikoShimeJyokyoYM %>">
        <input type="hidden" name="hidZaikoShimeJyokyoStatus" value="<% = apstrZaikoShimeJyokyoStatus %>">
        <!--ﾁｪｯｸ全件数-->
        <input type="hidden" name="hidOutCnt"                 value="<% = agintAllCnt - agintPageCnt %>">
        <!--ﾁｪｯｸ件数-->
    </table>
</center>
<%

end sub
%>
<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************

	'HTML作成
%>
<body onload="frmCommand.submit();">
    <form name="frmCommand" method="post" action="command.asp" target="fraCommand">
    <input type="hidden" name="hidKakuteiPhase" value="1"></form>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
        <tr align="center">
            <td nowrap align="center">
                <center>
                    <%select case apintErrorNumber%>
                    <%case SQL_DATA_NONE%>
                    <font color="red"><strong>検索データはありませんでした</strong></font>
                    <%case 1%>
                    <font color="red"><strong>登録・更新処理が終了しました</strong></font>
                    <%case 2%>
                    <font color="red"><strong>１件も確定指定されていません</strong></font>
                    <%case 3%>
                    <font color="red"><strong>在庫締処理を行ってから、確定処理を行ってください</strong></font>
                    <%case 4%>
                    <font color="red"><strong>既に確定処理が行われています</strong></font>
                    <%case 5%>
                    <font color="red"><strong>在庫締処理中です。時間をおいて再度実行してください。</strong></font>
                    <%case 6%>
                    <font color="red"><strong>在庫締処理中のため確定処理を行えませんでした。時間をおいて再度実行してください。</strong></font>
                    <%case else%>
                    <font color="red"><strong>処理がタイムアウトになりました。<br>
                        時間をおいて再度実行してください</strong></font>
                    <%end select%>
                </center>
            </td>
        </tr>
    </table>
</body>
</html>
<%	
end sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************
%>

<script language="JavaScript">
	<!--
    function GotoError() {
        top.location.href = "error.asp?errorCd=<% = apintError %>";
    }
	-->
</script>

<body onload="GotoError();">
</body>
<%
End Sub
%>
<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
%>

<script language="JavaScript">
<!--

    var Win;
    //振替入力へのｳｲﾝﾄﾞｳの制御 & 項目の送信
    function asOpenWin(xKigyoCd, xTenpoCd, xFuriYMD, xShimeFlg, xMotoTenpoCd, xMotoTenpoNm, xMotoBumonCd, xMotoBumonNm
				  , xSakiTenpoCd, xSakiTenpoNm, xSakiBumonCd, xSakiBumonNm, xFuriKbn, xKamokuCd, xKamokuNm) {
        url = '../ggf030/default.asp?hidProcID=GGF010&hidKigyoCd=' + xKigyoCd +
		  '&hidTenpoCd=' + xTenpoCd +
		  '&hidFuriYMD=' + xFuriYMD +
		  '&hidShimeFlg=' + xShimeFlg +
		  '&hidMotoTenpoCd=' + xMotoTenpoCd +
		  '&hidMotoTenpoNm=' + xMotoTenpoNm +
		  '&hidMotoBumonCd=' + xMotoBumonCd +
		  '&hidMotoBumonNm=' + xMotoBumonNm +
		  '&hidSakiTenpoCd=' + xSakiTenpoCd +
		  '&hidSakiTenpoNm=' + xSakiTenpoNm +
		  '&hidSakiBumonCd=' + xSakiBumonCd +
		  '&hidSakiBumonNm=' + xSakiBumonNm +
		  '&hidFuriKbn=' + xFuriKbn +
		  '&hidKamokuCd=' + xKamokuCd +
		  '&hidKamokuNm=' + xKamokuNm;
        Win = window.open(url,
		"SubWin2",
		"toolbar=no,width=775,height=480,location=no,directories=no,status=yes,menubar=no,scrollbars=no,resizable=yes");
    }

    //ウインドウを閉じる
    function asWindowChk() {
        if (Win == null) {
            return true;
        }
        if (Win.closed) {
            return true;
        } else {
            Win.close();
        }
    }

    function asSubmit() {
        frmMeisai.hidPhase.value = '';
        frmMeisai.hidKensakuHoukou.value = 0;
        frmMeisai.hidRcdNumber.value = 0;
        frmMeisai.hidWKDate.value = '';
        frmMeisai.hidAllCnt.value = '';
        frmMeisai.submit();
    }

//-->
</script>

<%
End Sub
%>
