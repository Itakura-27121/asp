<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 買掛伝票概要情報を表示
'*  備考            :
'*  更新履歴        : 2001/04/13 Ver 001 版数を001とする  by 林田
'*                  : 2003/03/25 Ver 002 売上日表示対応  by toho大森
'*                  : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*         　　　   : 2007/01/24 Rev 7.1.23 FCザー対応 by 香山
'*				    : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*                  : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>買掛明細照合</title>
<script Language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    -->
</script>
</head>

<%
'グローバル定数定義
Const TABLE_WIDTH = "370px"
Const COL1_WIDTH = "100px"
Const COL2_WIDTH = "250px"

'グローバル変数定義
Dim agblnResultFlg		'検索結果フラグ
Dim agstrKaikakeMData()	'買掛データ
Dim aglngKaikakeCnt	    '買掛データ件数(=1しかありえない)
Dim agstrKigyo			'企業コード
Dim agstrSiire			'仕入先コード
Dim agstrTenpo			'店舗コード
Dim agstrDenpyoNo		'伝票番号
Dim agstrKingakuKbn		'金額表示区分
Dim agstrShiireTeisei   '仕入訂正
Dim agstrIsanKeshikomi	'違算消込
Dim agstrProcID	        '呼出元PROCID
Dim agintOldFlg         'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*     　　　   : 2007/01/24 Rev 7.1.23 FCザー対応 by 香山
'*				: Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*                レイアウト表示制御フラグによる新旧レイアウト判定処理と新たに項目を取得する処理を追加
'************************************************************************
	Dim xSql

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session/Request変数取得
	agstrKigyo = Request("hdnKigyoCD")
	agstrTenpo = Request("hdnTenpoCD")
	agstrSiire = Request("hdnShiiresakiCD")
	agstrDenpyoNo = Request("hdnDenpyoNo")
	agstrKingakuKbn = Request("hdnKingakuKbn")
	agstrProcID = Request("hdnProcID")
    agintOldFlg = Request("hdnOldFlg") 'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．買掛情報取得
	xSql = ""
	xSql = xSql & "SELECT M企業.企業略称 企業名, "
	xSql = xSql & "       M企業仕入先.仕入先略称 仕入先名, "
	xSql = xSql & "       M店舗.店舗名称 店舗名, "
	xSql = xSql & "       T買掛.仕入日, "
	xSql = xSql & "       T買掛.精算仕入日, "
	xSql = xSql & "       T買掛.売上日, "

	if agstrKingakuKbn = 1 then
	'本部金額
		xSql = xSql & "       T買掛.本部差額 差額, "
	'店舗金額
	else
		xSql = xSql & "       T買掛.店舗差額 差額, "
	end if

	xSql = xSql & "       T買掛.検品済 検品済,"
	xSql = xSql & "       T買掛.買掛締 買掛締,"
	xSql = xSql & "       M企業仕入先.伝票制御区分 伝票制御区分, "
	xSql = xSql & "       T買掛.発注日 発注日, "
	xSql = xSql & "       T買掛.双方確定 双方確定, "
	xSql = xSql & "       M企業仕入先.締日 締日, "

	if agstrKingakuKbn = 1 then
	'本部金額
		xSql = xSql & "       T買掛.本部差異税抜金額 本部差異税抜, "
		xSql = xSql & "       T買掛.本部差異消費税額 本部差異税額, "
	'店舗金額
	else
		xSql = xSql & "       T買掛.店舗差異税抜金額 店舗差異税抜, "
		xSql = xSql & "       T買掛.店舗差異消費税額 店舗差異税額, "
	end if

	xSql = xSql & "           T買掛.違算伝票番号, "
	xSql = xSql & "           T買掛.仕入伝票区分, "
	xSql = xSql & "           T買掛.軽減税率開始フラグ "

	xSql = xSql & "FROM ( SELECT ISNULL(T仕入.企業CD, T売上.企業CD) 企業CD, "
	xSql = xSql & "              ISNULL(T仕入.店舗CD, T売上.店舗CD) 店舗CD, "
	xSql = xSql & "              ISNULL(T仕入.仕入先CD, T売上.仕入先CD) 仕入先CD, "
	xSql = xSql & "              ISNULL(T仕入.仕入日, T売上.出荷日) 仕入日, "
	xSql = xSql & "              ISNULL(T仕入.精算仕入日, '　') 精算仕入日, "
	xSql = xSql & "              ISNULL(T売上.売上日, '　') 売上日, "
	xSql = xSql & "              ISNULL(T売上.伝票合計金額, 0) - ISNULL(T仕入.伝票合計金額, 0) 本部差額, "
	xSql = xSql & "              ISNULL(T売上.店舗伝票合計金額, 0) - ISNULL(T仕入.店舗伝票合計金額, 0) 店舗差額, "

	if agstrKingakuKbn = 1 then
	'本部差額
	    xSql = xSql & "              (ISNULL(T売上.伝票合計金額, 0) - ISNULL(T売上.伝票内税消費税金額, 0)) - (ISNULL(T仕入.伝票合計金額, 0) - ISNULL(T仕入.伝票内税消費税金額, 0)) 本部差異税抜金額, "
	    xSql = xSql & "              (ISNULL(T売上.伝票外税消費税金額, 0) + ISNULL(T売上.伝票内税消費税金額, 0)) - (ISNULL(T仕入.伝票外税消費税金額, 0) + ISNULL(T仕入.伝票内税消費税金額, 0)) 本部差異消費税額, "
	'店舗差額
	else
	    xSql = xSql & "              (ISNULL(T売上.店舗伝票合計金額, 0) - ISNULL(T売上.店舗伝票内税消費税金額, 0)) - (ISNULL(T仕入.店舗伝票合計金額, 0) - ISNULL(T仕入.店舗伝票内税消費税金額, 0)) 店舗差異税抜金額, "
	    xSql = xSql & "              (ISNULL(T売上.店舗伝票外税消費税金額, 0) + ISNULL(T売上.店舗伝票内税消費税金額, 0)) - (ISNULL(T仕入.店舗伝票外税消費税金額, 0) + ISNULL(T仕入.店舗伝票内税消費税金額, 0)) 店舗差異消費税額, "
	end if

	xSql = xSql & "              ISNULL(T売上.違算伝票番号, ISNULL(T仕入.違算伝票番号, 0))  違算伝票番号 , "
	xSql = xSql & "              ISNULL(T仕入.伝票区分, 0) 仕入伝票区分 , "

	xSql = xSql & "              CASE "
	xSql = xSql & "              WHEN T仕入.企業CD IS NULL "
	xSql = xSql & "                   THEN 0 "
	xSql = xSql & "              ELSE 1 "
	xSql = xSql & "              END 検品済, "

	xSql = xSql & "              CASE "
	xSql = xSql & "              WHEN T仕入.企業CD IS NULL "
	xSql = xSql & "                   THEN 1 "
	xSql = xSql & "              WHEN T仕入.買掛締年月日 >= T仕入.精算仕入日 "
	xSql = xSql & "                   THEN 1 "
	xSql = xSql & "              ELSE 0 "
	xSql = xSql & "              END 買掛締, "

	xSql = xSql & "              ISNULL(T仕入.発注日, '') 発注日, "
	xSql = xSql & "              CASE "
	xSql = xSql & "              WHEN T仕入.企業CD IS NULL "
	xSql = xSql & "                   THEN 0 "
	xSql = xSql & "              WHEN T売上.企業CD IS NULL "
	xSql = xSql & "                   THEN 0 "
	xSql = xSql & "              ELSE 1 "
	xSql = xSql & "              END 双方確定, "

    xSql = xSql & "           CASE WHEN ISNULL(T仕入.精算仕入日,T売上.売上日) >= M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 "
	xSql = xSql & "                THEN 1 ELSE 0 END AS 軽減税率開始フラグ "

	xSql = xSql & "       FROM ( SELECT S仕入伝票.企業CD, "
	xSql = xSql & "                     S仕入伝票.企業伝票番号, "
	xSql = xSql & "                     S仕入伝票.店舗CD, "
	xSql = xSql & "                     S仕入伝票.仕入先CD, "
	xSql = xSql & "                     S仕入伝票.仕入日, "
	xSql = xSql & "                     S仕入伝票.精算仕入日, "
	xSql = xSql & "                     S仕入伝票.伝票合計金額, "
	xSql = xSql & "                     S仕入伝票.店舗伝票合計金額, "
	xSql = xSql & "                     V買掛制御日.買掛締年月日, "
	xSql = xSql & "                     S仕入伝票.発注日, "
	xSql = xSql & "                     S仕入伝票ｻﾌﾞ.伝票内税消費税金額, "
	xSql = xSql & "                     S仕入伝票.伝票外税消費税金額, "
	xSql = xSql & "                     S仕入伝票ｻﾌﾞ.店舗伝票内税消費税金額, "
	xSql = xSql & "                     S仕入伝票.店舗伝票外税消費税金額, "
	xSql = xSql & "                     S仕入伝票.伝票区分, "
	xSql = xSql & "                     ISNULL(S違算.企業伝票番号, 0) 違算伝票番号 "
	xSql = xSql & "              FROM   S_仕入伝票HF S仕入伝票 "

 	xSql = xSql & "              LEFT JOIN ( SELECT DISTINCT 企業CD, 企業伝票番号 FROM S_違算伝票明細 "
	xSql = xSql & "              WHERE  企業CD                 = " & agstrKigyo & " "
	xSql = xSql & "              AND    企業伝票番号           = " & agstrDenpyoNo & " ) S違算 "
 	xSql = xSql & "              ON     S仕入伝票.企業CD       = S違算.企業CD "
 	xSql = xSql & "              AND    S仕入伝票.企業伝票番号 = S違算.企業伝票番号"

 	xSql = xSql & "              LEFT JOIN S_仕入伝票ｻﾌﾞHF S仕入伝票ｻﾌﾞ "
 	xSql = xSql & "              ON     S仕入伝票.企業CD       = S仕入伝票ｻﾌﾞ.企業CD "
 	xSql = xSql & "              AND    S仕入伝票.企業伝票番号 = S仕入伝票ｻﾌﾞ.企業伝票番号 " 
 	xSql = xSql & "                     ,VK_買掛制御日 V買掛制御日 "

	xSql = xSql & "              WHERE  S仕入伝票.企業CD       = V買掛制御日.企業CD "
	xSql = xSql & "              AND    S仕入伝票.仕入先CD     = V買掛制御日.仕入先CD "
	xSql = xSql & "              AND    S仕入伝票.企業CD       = " & agstrKigyo & " "
	xSql = xSql & "              AND    S仕入伝票.企業伝票番号 = " & agstrDenpyoNo & " "
	xSql = xSql & "               ) T仕入 "

	xSql = xSql & "              FULL OUTER JOIN "

	xSql = xSql & "            ( SELECT S売上伝票.企業CD, "
	xSql = xSql & "                     S売上伝票.企業伝票番号, "
	xSql = xSql & "                     S売上伝票.店舗CD, "
	xSql = xSql & "                     S売上伝票.仕入先CD, "
	xSql = xSql & "                     S売上伝票.出荷日, "
	xSql = xSql & "                     S売上伝票.売上日, "
	xSql = xSql & "                     S売上伝票.伝票合計金額, "
	xSql = xSql & "                     S売上伝票.店舗伝票合計金額, "
	xSql = xSql & "                     S売上伝票ｻﾌﾞ.伝票内税消費税金額, "
	xSql = xSql & "                     S売上伝票.伝票外税消費税金額, "
	xSql = xSql & "                     S売上伝票ｻﾌﾞ.店舗伝票内税消費税金額, "
	xSql = xSql & "                     S売上伝票.店舗伝票外税消費税金額, "
	xSql = xSql & "                     ISNULL(S違算.企業伝票番号, 0) 違算伝票番号"

	xSql = xSql & "              FROM   S_売上伝票HF S売上伝票 "

	xSql = xSql & "              LEFT JOIN ( SELECT DISTINCT 企業CD, 企業伝票番号 FROM S_違算伝票明細 "
	xSql = xSql & "              WHERE  企業CD                 = " & agstrKigyo & " "
	xSql = xSql & "              AND    企業伝票番号           = " & agstrDenpyoNo & " ) S違算 "
 	xSql = xSql & "              ON     S売上伝票.企業CD       = S違算.企業CD "
	xSql = xSql & "              AND    S売上伝票.企業伝票番号 = S違算.企業伝票番号 "

	xSql = xSql & "              LEFT JOIN S_売上伝票ｻﾌﾞHF S売上伝票ｻﾌﾞ "
 	xSql = xSql & "              ON     S売上伝票.企業CD       = S売上伝票ｻﾌﾞ.企業CD "
	xSql = xSql & "              AND    S売上伝票.企業伝票番号 = S売上伝票ｻﾌﾞ.企業伝票番号 "

	xSql = xSql & "              WHERE  S売上伝票.企業CD       = " & agstrKigyo & " "
	xSql = xSql & "              AND    S売上伝票.企業伝票番号 = " & agstrDenpyoNo & " "
	xSql = xSql & "               ) T売上 " 
	xSql = xSql & "              ON  T仕入.企業CD              = T売上.企業CD "
	xSql = xSql & "              AND T仕入.企業伝票番号        = T売上.企業伝票番号 "
	xSql = xSql & "              LEFT JOIN M_ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "              ON M_ｺﾝﾄﾛｰﾙ.ID=1 "
	xSql = xSql & "     ) T買掛, "
	xSql = xSql & "       M_企業 M企業, "
	xSql = xSql & "       M_企業仕入先 M企業仕入先, "
	xSql = xSql & "       M_店舗 M店舗 "
	xSql = xSql & "WHERE  T買掛.企業CD   = M企業.企業CD "
	xSql = xSql & "AND    T買掛.企業CD   = M企業仕入先.企業CD "
	xSql = xSql & "AND    T買掛.仕入先CD = M企業仕入先.仕入先CD "
	xSql = xSql & "AND    T買掛.企業CD   = M店舗.企業CD "
	xSql = xSql & "AND    T買掛.店舗CD   = M店舗.店舗CD "

	agblnResultFlg = cfMkArraySearchData(xSql, aglngKaikakeCnt, agstrKaikakeMData, true)
	select case agblnResultFlg
	Case SQL_DATA_NONE
		'データ無し処理
		Call asErrorHTML(1)
		Exit Sub
	Case SQL_NG
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		Call asErrorHTML(99)
		Exit Sub
	End Select

    '返品伝票の場合
	if agstrKaikakeMData(16,0)         = "1" then
        if agintOldFlg = 1 then
		    agstrKaikakeMData(6,0)         = ccur(agstrKaikakeMData(6,0)) * (-1)
        else
		    agstrKaikakeMData(13,0)        = ccur(agstrKaikakeMData(13,0)) * (-1)
		    agstrKaikakeMData(14,0)        = ccur(agstrKaikakeMData(14,0)) * (-1)
        end if
	else
	end if

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．仕入訂正・違算取消制御
	Call asDenpyoCheck(agstrShiireTeisei, agstrIsanKeshikomi)
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Call asCreate_HTML

End Sub

Sub asDenpyoCheck(apstrShiire, apstrIsan)
'************************************************************************
'*  関数名　　: asDenpyoCheck(apstrShiire, apstrIsan)
'*  版数　　　: 001
'*  機能概要　: 仕入訂正・違算取消制御
'*  引数　　　: 仕入訂正
'*      　　　: 違算取消
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************

	dim astrSeigyoTaisho					'制御対象
	dim astrShiireGatsudo					'仕入月度
	dim astrUriageGatsudo					'売上月度

	'初期値
	apstrShiire = 0
	apstrIsan = 0
	astrSeigyoTaisho = 0

	'①検品済(=1)チェック(未検品の時は修正不可)
	if CLng(agstrKaikakeMData(7,0)) = 0 then exit sub
	
	'②買掛締(=1)チェック(買掛締済の時は修正不可)
	if CLng(agstrKaikakeMData(8,0)) = 1 then exit sub
	
	'③伝票制御区分判断
	select case CLng(agstrKaikakeMData(9,0))
	'発注分	
	case 1
		'発注日が入力されている時→発注伝票
		if agstrKaikakeMData(10,0) <> "" then
			astrSeigyoTaisho = 1
		end if
	'双方伝票確定時(発注分は変更不可)
	case 2
		'発注日が入力されている時→発注伝票
		if agstrKaikakeMData(10,0) <> "" then
			astrSeigyoTaisho = 1
		else
			'仕入・売上が存在する時→双方確定
			if agstrKaikakeMData(11,0) = 1 then
				astrSeigyoTaisho = 1
			end if
		end if
	'双方伝票確定時(発注分も変更可)
	case 3
		'仕入・売上が存在する時→双方確定
		if agstrKaikakeMData(11,0) = 1 then
			astrSeigyoTaisho = 1
		end if
	'その他
	case else
	end select


	'制御無は仕入訂正を可能にする
	if astrSeigyoTaisho = 0 then

		apstrShiire = 1
	end if

	'違算確認
	if agintOldFlg = 1 then
        '差額が0以外かつ、旧レイアウトの場合、違算消込ON (内税未対応表示モード)
        if ccur(agstrKaikakeMData(6,0)) <> 0 and astrSeigyoTaisho = 0 and agstrKaikakeMData(5,0) <> "　" then 
            apstrIsan = 1
            exit sub
	    end if
     else
        '違算伝票番号が0以外かつ新レイアウトの場合、違算消込ON (内税対応表示モード)
        if CLng(agstrKaikakeMData(15,0)) <> 0 and astrSeigyoTaisho = 0 then
            apstrIsan = 1
            exit sub
        end if
    end if

	'精算仕入日・売上日が未入力時(２バイト空文字)は処理対象外
	if ( agstrKaikakeMData(4,0) = "　" or agstrKaikakeMData(5,0) = "　" ) then exit sub
	'仕入月度取得(精算仕入日より)
	Call csGetGetudo(agstrKaikakeMData(4,0), CLng(agstrKaikakeMData(12,0)), 1, astrShiireGatsudo)
	'売上月度取得(売上日より)
	Call csGetGetudo(agstrKaikakeMData(5,0), CLng(agstrKaikakeMData(12,0)), 1, astrUriageGatsudo)
	'月度が異なる時は仕入訂正・違算消込を可能にする
	if astrShiireGatsudo <> astrUriageGatsudo  and astrSeigyoTaisho=0 then
		apstrShiire = 1
		apstrIsan = 1
	end if



end Sub

Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  版数        : 001
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*     　　　   : 2007/01/24 Rev 7.1.23 FCザー対応 by 香山
'*				: Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*                レイアウト表示制御フラグによる判定と新規項目を表示する処理を追加
'************************************************************************
%>
<body onload="frmCommand.submit();">
	<table width="100%" height="100%">
	<tr>
		<td align="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table width="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<!--企業名-->
		<% if agstrKigyo <> Session("wk_ComCD") then  %>
			<tr HEIGHT="20px">
				<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
					<font color="white">企業名</font>
				</td>
				<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
					<% =agstrKaikakeMData(0,0) %>
				</td>
			</tr>
		<% end if %>

		<!--仕入先名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">仕入先名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKaikakeMData(1,0) %>
			</td>
		</tr>
		<!--店舗名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKaikakeMData(2,0) %>
			</td>
		</tr>
		<!--納品日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">仕入日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKaikakeMData(3,0) %>
			</td>
		</tr>
		<!--精算仕入日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">精算仕入日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKaikakeMData(4,0) %>
			</td>
		</tr>
		<!--売上日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">売上日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKaikakeMData(5,0) %>
			</td>
		</tr>
		<!--伝票番号-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =Clng(agstrDenpyoNo) %>
			</td>
		</tr>

        <% if agintOldFlg = 1 Then %>

		    <!--差異金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異金額（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrKaikakeMData(6,0)),0) %>
			    </td>
		    </tr>

        <% else %>

		    <!--差異税抜金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異税抜金額（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrKaikakeMData(13,0)),0) %>
			    </td>
		    </tr>
		    <!--差異消費税-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異消費税（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrKaikakeMData(14,0)),0) %>
			    </td>
		    </tr>

        <% end if %>

		</table>
		</form>
		</td>
	</tr>
	</table>

	<!--コマンド部ｰ-->
	<form name="frmCommand" action="command.asp" target="fraCommand" method="post">
		<input type="hidden" name="hidKigyoCd" value="<%=agstrKigyo%>">
		<input type="hidden" name="hidShiiresakiCd" value="<%=agstrSiire%>">
		<input type="hidden" name="hidTenpoCd" value="<%=agstrTenpo%>">
		<input type="hidden" name="hidDenpyoNo" value="<%=agstrDenpyoNo%>">
		<input type="hidden" name="hidKingakuKbn" value="<%=agstrKingakuKbn%>">
		<input type="hidden" name="hidSagaku" value="<%=agstrKaikakeMData(6,0)%>">
		<input type="hidden" name="hidShiireTeisei" value="<%=agstrShiireTeisei%>">
		<input type="hidden" name="hidIsanKeshikomi" value="<%=agstrIsanKeshikomi%>">
		<input type="hidden" name="hdnProcid" value="<%=agstrProcID%>">
		<input type="hidden" name="hdnOldFlg" value="<%=agintOldFlg%>">
		<input type="hidden" name="hdnReducedTaxStartFlg" value="<%=Clng(agstrKaikakeMData(17,0))%>">
	</form> 

</body>
</html>
<%
End Sub


Sub asErrorHTML(apintMsgCd)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim xMsg
	Select Case apintMsgCd
	Case 1
		xMsg = "仕入先マスタにデータがありませんでした"
	Case 2
		xMsg = "店舗マスタにデータがありませんでした"
	Case Else
		xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
%>
	<script Language="JavaScript">
	<!--
    function GotoError()
    {
        parent.location.href="data_none.asp?xMsg=<% =xMsg %>";
    }
    -->
	</script>
	<body onload="GotoError();">
	<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<font color="red"><strong><% =xMsg %><strong></font>
			</td>
		</tr>
		</table>
	</center>
	</body>
</html>
<%
End Sub
%>
