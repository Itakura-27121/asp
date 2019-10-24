<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/11/28 Ver 001 版数を001とする  by 山村
'*				 : 2003/03/25 Ver 002 照合する月度違いの明示　by toho大森
'*				 : 2003/04/02 Ver 003 ソート順不具合修正　by toho大森
'*				 : 2003/04/07 Ver 004 ソート日取得不具合修正　by toho大森
'*				 : 2004/01/28 Ver 005 新規伝票検索機能追加　by 山村
'*               : 2005/11/10 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'*               : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


var SubWin

//ウインドウを開く・データセット
//※売上日を追加
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6,apstrMoji7,apstrMoji8,apstrMoji9,apstrMoji10)
{
    SubWin = window.open("../gkf150/default.asp" +
    "?hdnSiireCD=" + apstrMoji1 + 
    "&hdnTenpoCD=" + apstrMoji2 +
    "&hdnNouhinbi=" + apstrMoji3 +
    "&hdnDenpyoNo=" + apstrMoji4 +
    "&hdnSeisanbi=" + apstrMoji5 +
    "&hdnSai=" + apstrMoji6 +
    "&hdnselKigyo=" + apstrMoji7 +
    "&hdnUriagebi=" + apstrMoji8 + 
    "&hdnSaiZeinuki=" + apstrMoji9 +
    "&hdnSaiTax=" + apstrMoji10 
    ,"SubWin2"
    ,"Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}

//-->
</script>

<%

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向
	Dim agstrDateFrom				'納品日From
	Dim agstrDateTo					'納品日To
	Dim aglngKigyoCd				'企業CD
	Dim aglngSiiresakiCd			'仕入先CD
	Dim aglngFcKigyoCd				'FC登録先企業CD
	Dim aglngRuikei					'累計金額
	Dim agstrCalc()					'計算済み項目格納用配列
	Dim agintDenpKbn				'表示条件
	Dim aglngTenpoCd				'店舗CD
    Dim agintOldFlg                 'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)
    	
	Const CON_COLOR_NOSYUKKA = "Khaki"
	Const CON_COLOR_NOKENPIN = "LightGrey"

	'赤字表示用に追加
	Dim agstrFontColor					'文字列色
	Const CON_COLOR_GETUDOSAI = "Red"	'売上日の文字列色

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'変数にセット
	aglngKigyoCd = Session("wk_ComCD")					'自社企業コード
	aglngFcKigyoCd = Request("selKigyo")				'FC登録先起業CD
	aglngSiiresakiCd = Request("selShiiresaki")			'仕入先コード
	
	agintHyoujiKensu = Request("selHyoujiKensuList")	'表示件数
	aglngTotalData	 = Request("hidTotalData")			'総データ件数
	agintKensakuHoukou = Request("hidKensakuHoukou")	'検索方向
	agintDenpKbn = Request("selDenpKbn")				'表示条件
	agintRcdNum = Request("hidRcdNumber")				'検索開始レコード位置設定

	agstrDateFrom = Request("hidDateFrom")				'精算仕入日From
	agstrDateTo   = Request("hidDateTo")				'精算仕入日To

	aglngTenpoCd = Request("selTenpo")					'店舗CD

    '新旧レイアウトチェック
    call asformCheck

	'明細表示
	call asGetData

End sub
%>
<%
Sub asformCheck()
'************************************************************************
'*  関数名　　: Sub asformCheck() 
'*  版数　　　: 001
'*  機能概要　: 検索条件に設定された精算仕入日の日付（from）を元に検索結果の表示形式を以下に変更
'*            : ・検索結果に精算仕入日が軽減税率開始日を含む月度開始日より前の場合
'*            :  ⇒旧レイアウトで表示
'*            : ・検索結果に精算仕入日が軽減税率開始日を含む月度開始日以降の場合
'*            :  ⇒新レイアウトで表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
    Dim apStrSql
    
    'レイアウト表示制御フラグの初期化
    agintOldFlg	= 0

    'SQL発行
	apStrSql = " SELECT COUNT(DISTINCT M_仕入先.仕入先CD)" & _
		       " FROM M_店舗 LEFT JOIN M_企業" & _
		       "    ON M_店舗.企業CD = M_企業.企業CD" & _
		       " LEFT JOIN M_店舗仕入先選択" & _
		       "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" & _
		       " LEFT JOIN M_企業仕入先" & _
		       "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD" & _
		       "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD" & _
		       " LEFT JOIN M_仕入先" & _
		       "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD" & _
               " LEFT JOIN M_ｺﾝﾄﾛｰﾙ M ON M.ID=1 "  & _
		       " WHERE M_仕入先.発注区分 <> 3" & _
		       "   AND M_仕入先.発注区分 <> 4" & _
		       "   AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd & _
               "   AND EXISTS( " & _
               "        SELECT * FROM M_企業仕入先 " & _
               "        WHERE M_企業仕入先.仕入先CD=M_仕入先.仕入先CD " & _
               "        AND M_企業仕入先.企業CD = M_店舗.企業CD " & _
               "       ) " 
    if aglngFcKigyoCd<>"NOSELECT" then
        apStrSql = apStrSql & " AND M_店舗.企業CD = " & aglngFcKigyoCd
    end if
    if aglngSiiresakiCd<>"NOSELECT" then
        apStrSql = apStrSql & " AND M_仕入先.仕入先CD = " & aglngSiiresakiCd
    end if
    apStrSql = apStrSql & " AND '" & agstrDateFrom & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, M_企業仕入先.締日,1),10)"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql,aglngTotalData,agstrTblData,True)

    'Dbエラー時処理
    if agblnResultFlg = SQL_NG then
		call asDisplayHTML(99)
		exit sub
    else
        if Cint(agstrTblData(0,0)) > 0 then 
            '旧レイアウトを表示
            agintOldFlg = 1
        end if
    end if

End sub
%>
<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 002
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2003/03/25 Ver 002 買掛月度での照合対応　by toho大森
'*  　　　　　: 2003/04/02 Ver 003 ソート順不具合修正　by toho大森
'*  　　　　　: 2003/04/07 Ver 004 ソート日取得不具合修正　by toho大森
'*            : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xSql 
	
	'SQL文作成
	xSql = ""
	xSql = xSql & " SELECT S_売上伝票HF.売上日,S_売上伝票HF.出荷日,"
	xSql = xSql & "        S_売上伝票HF.店舗CD,M_店舗.店舗名称,"
	xSql = xSql & "        M_仕入先.仕入先略称,S_売上伝票HF.企業伝票番号,"
	xSql = xSql & "        isnull(S_売上伝票HF.店舗伝票合計金額,0),isnull(S_仕入伝票HF.店舗伝票合計金額,0),"
	xSql = xSql & "        isnull(S_売上伝票HF.店舗伝票合計金額,0)-isnull(S_仕入伝票HF.店舗伝票合計金額,0),0,"
	xSql = xSql & "        CASE WHEN (S_売上伝票HF.発注日='' OR S_売上伝票HF.発注日 IS NULL) AND S_売上伝票HF.仕入先企業伝票番号<>0 THEN convert(varchar,S_売上伝票HF.仕入先企業伝票番号) ELSE '' END,"
	xSql = xSql & "        S_売上伝票HF.伝票区分,S_売上伝票HF.仕入先CD,"
	xSql = xSql & "        S_売上伝票HF.企業CD,CHK_仕入.企業CD,S_売上伝票HF.企業CD,"
	'追加－列項目
	xSql = xSql & "        S_仕入伝票HF.精算仕入日,"
	xSql = xSql & "        CASE WHEN (CHK_仕入.企業CD IS NOT NULL AND S_仕入伝票HF.精算仕入日 IS NULL) THEN 1 ELSE 0 END,"
	xSql = xSql & "        CASE WHEN (CHK_仕入.企業CD IS NOT NULL AND S_仕入伝票HF.精算仕入日 IS NULL) OR (CHK_仕入.企業CD IS NULL) "
	xSql = xSql & "          THEN S_売上伝票HF.売上日 ELSE S_仕入伝票HF.精算仕入日 END AS ソート日, "
	xSql = xSql & "        S_売上伝票HF.売上日,"
	xSql = xSql & "        CHK_仕入.精算仕入日,"
    xSql = xSql & "        ISNULL(S_売上伝票HF.店舗伝票合計金額, 0) - ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 出荷税抜金額, "
    xSql = xSql & "        ISNULL(S_売上伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 出荷消費税, "
    xSql = xSql & "        ISNULL(S_仕入伝票HF.店舗伝票合計金額, 0) - ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 買掛税抜金額, "
    xSql = xSql & "        ISNULL(S_仕入伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 買掛消費税, "

    xSql = xSql & "        (ISNULL(S_売上伝票HF.店舗伝票合計金額, 0) - ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) - "
    xSql = xSql & "        (ISNULL(S_仕入伝票HF.店舗伝票合計金額, 0) - ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) 差異税抜金額, "
    xSql = xSql & "        (ISNULL(S_売上伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) - "
    xSql = xSql & "        (ISNULL(S_仕入伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) 差異消費税 "

	xSql = xSql & "   FROM S_売上伝票HF" 
	'追加－企業仕入先マスタとJOIN
	xSql = xSql & "   LEFT JOIN M_企業仕入先" 
	xSql = xSql & "     ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "    AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   LEFT JOIN S_仕入伝票HF ON " 

	xSql = xSql & "     (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2))"
	xSql = xSql & "      THEN LEFT(S_売上伝票HF.売上日,7)"
	xSql = xSql & "      ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7) END ="
	xSql = xSql & "      CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2))"
	xSql = xSql & "      THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
	xSql = xSql & "      ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7) END) AND"
	xSql = xSql & "     (S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD) AND"
	xSql = xSql & "     (S_売上伝票HF.仕入先CD = S_仕入伝票HF.仕入先CD) AND"
	xSql = xSql & "     (S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号)"

	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = M_店舗.企業CD"
	xSql = xSql & "    AND S_売上伝票HF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "   LEFT JOIN M_仕入先"
	xSql = xSql & "     ON S_売上伝票HF.仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & "   LEFT JOIN S_仕入伝票HF CHK_仕入"
	xSql = xSql & "     ON S_売上伝票HF.企業CD = CHK_仕入.企業CD"
	xSql = xSql & "    AND S_売上伝票HF.企業伝票番号 = CHK_仕入.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN S_売上伝票ｻﾌﾞHF "
    xSql = xSql & "     ON S_売上伝票HF.企業CD = S_売上伝票ｻﾌﾞHF.企業CD  "
    xSql = xSql & "    AND S_売上伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞHF.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN S_仕入伝票ｻﾌﾞHF "
    xSql = xSql & "     ON CHK_仕入.企業CD = S_仕入伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & "    AND CHK_仕入.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 "

	xSql = xSql & "  WHERE S_売上伝票HF.売上日 BETWEEN '" & agstrDateFrom & "' AND '" & agstrDateTo & "'"
	xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd
	xSql = xSql & "    AND S_売上伝票HF.支払区分 = 0"
	xSql = xSql & "    AND M_仕入先.発注区分 < 3" 
	'伝票絞込み
	select case cint(agintDenpKbn)
	case 1 
        if agintOldFlg = 1 then
	    	xSql = xSql & " AND (isnull(S_売上伝票HF.店舗伝票合計金額,0) - isnull(S_仕入伝票HF.店舗伝票合計金額,0) <> 0)"
        else
            xSql = xSql & " AND EXISTS( "
  	        xSql = xSql & " SELECT 'X' FROM S_違算伝票明細 "
	        xSql = xSql & " WHERE S_違算伝票明細.企業CD = S_売上伝票HF.企業CD "
	        xSql = xSql & " AND S_違算伝票明細.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
            xSql = xSql & " ) "
        end if
	case 2
		xSql = xSql & " AND (S_売上伝票HF.発注日='' OR S_仕入伝票HF.発注日='')"
	end select
	'仕入先絞込み
	if aglngSiiresakiCd<>"NOSELECT" then
 		xSql = xSql & " AND S_売上伝票HF.仕入先CD = " & aglngSiiresakiCd
 	end if
 	'FC登録企業絞込み
	if aglngFcKigyoCd<>"NOSELECT" then
 		xSql = xSql & " AND S_売上伝票HF.企業CD = " & aglngFcKigyoCd
 	end if
	'店舗CD絞込み
	If aglngTenpoCd <> "NOSELECT" Then
		xSql = xSql & " AND S_売上伝票HF.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT S_売上伝票HF.売上日,S_仕入伝票HF.仕入日,"
	xSql = xSql & "        S_仕入伝票HF.店舗CD,M_店舗.店舗名称,"
	xSql = xSql & "        M_仕入先.仕入先略称,S_仕入伝票HF.企業伝票番号,"
	xSql = xSql & "        isnull(S_売上伝票HF.店舗伝票合計金額,0),isnull(S_仕入伝票HF.店舗伝票合計金額,0)," 
	xSql = xSql & "        isnull(S_売上伝票HF.店舗伝票合計金額,0)-isnull(S_仕入伝票HF.店舗伝票合計金額,0),0,"
	xSql = xSql & "        CASE WHEN (S_仕入伝票HF.発注日='' OR S_仕入伝票HF.発注日 IS NULL) AND S_仕入伝票HF.仕入先伝票番号<>0 THEN convert(varchar,S_仕入伝票HF.仕入先伝票番号) ELSE '' END,"
	xSql = xSql & "        S_仕入伝票HF.伝票区分,S_仕入伝票HF.仕入先CD,"
	xSql = xSql & "        CHK_売上.企業CD,S_仕入伝票HF.企業CD,S_仕入伝票HF.企業CD,"
	'追加－列項目
	xSql = xSql & "        S_仕入伝票HF.精算仕入日,"
	xSql = xSql & "        CASE WHEN (CHK_売上.企業CD IS NOT NULL AND S_売上伝票HF.売上日 IS NULL) THEN 1 ELSE 0 END,"
	xSql = xSql & "        S_仕入伝票HF.精算仕入日 AS ソート日,"
	xSql = xSql & "        CHK_売上.売上日,"
	xSql = xSql & "        S_仕入伝票HF.精算仕入日,"
    xSql = xSql & "        ISNULL(S_売上伝票HF.店舗伝票合計金額, 0) - ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 出荷税抜金額, "
    xSql = xSql & "        ISNULL(S_売上伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 出荷消費税, "
    xSql = xSql & "        ISNULL(S_仕入伝票HF.店舗伝票合計金額, 0) - ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 買掛税抜金額, "
    xSql = xSql & "        ISNULL(S_仕入伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0) 買掛消費税, "

    xSql = xSql & "        (ISNULL(S_売上伝票HF.店舗伝票合計金額, 0) - ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) - "
    xSql = xSql & "        (ISNULL(S_仕入伝票HF.店舗伝票合計金額, 0) - ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) 差異税抜金額, "
    xSql = xSql & "        (ISNULL(S_売上伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) - "
    xSql = xSql & "        (ISNULL(S_仕入伝票HF.店舗伝票外税消費税金額, 0) + ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)) 差異消費税 "

	xSql = xSql & "   FROM S_仕入伝票HF"
	'追加－企業仕入先マスタとJOIN
	xSql = xSql & "   LEFT JOIN M_企業仕入先" 
	xSql = xSql & "     ON S_仕入伝票HF.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "    AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   LEFT JOIN S_売上伝票HF ON " 

	xSql = xSql & "     (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2)) "
	xSql = xSql & "      THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
	xSql = xSql & "      ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7) END = "
	xSql = xSql & "      CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2)) "
	xSql = xSql & "      THEN LEFT(S_売上伝票HF.売上日,7)"
	xSql = xSql & "      ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7) END) AND"
	xSql = xSql & "     (S_仕入伝票HF.企業CD = S_売上伝票HF.企業CD) AND"
	xSql = xSql & "     (S_仕入伝票HF.仕入先CD = S_売上伝票HF.仕入先CD) AND "
	xSql = xSql & "     (S_仕入伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号)"

	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON S_仕入伝票HF.企業CD = M_店舗.企業CD"
	xSql = xSql & "    AND S_仕入伝票HF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "   LEFT JOIN M_仕入先"
	xSql = xSql & "     ON S_仕入伝票HF.仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & "   LEFT JOIN S_売上伝票HF CHK_売上"
	xSql = xSql & "     ON S_仕入伝票HF.企業CD = CHK_売上.企業CD"
	xSql = xSql & "    AND S_仕入伝票HF.企業伝票番号 = CHK_売上.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN S_仕入伝票ｻﾌﾞHF "
    xSql = xSql & "     ON S_仕入伝票HF.企業CD = S_仕入伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & "    AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN S_売上伝票ｻﾌﾞHF "
    xSql = xSql & "     ON CHK_売上.企業CD = S_売上伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & "    AND CHK_売上.企業伝票番号 = S_売上伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & "  WHERE S_仕入伝票HF.精算仕入日 BETWEEN '" & agstrDateFrom & "' AND '" & agstrDateTo & "'"
	xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd
	xSql = xSql & "    AND S_仕入伝票HF.支払区分 = 0"
	xSql = xSql & "    AND S_仕入伝票HF.伝票区分 <> 2"
	xSql = xSql & "    AND M_仕入先.発注区分 < 3" 
	'伝票絞込み
	select case cint(agintDenpKbn)
	case 1 
        if agintOldFlg = 1 then
    		xSql = xSql & " AND (isnull(S_売上伝票HF.店舗伝票合計金額,0) - isnull(S_仕入伝票HF.店舗伝票合計金額,0) <> 0)"
        else
            xSql = xSql & " AND EXISTS( "
  	        xSql = xSql & " SELECT * FROM S_違算伝票明細 "
	        xSql = xSql & " WHERE S_違算伝票明細.企業CD = S_仕入伝票HF.企業CD "
	        xSql = xSql & " AND S_違算伝票明細.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
            xSql = xSql & " ) "
        end if
	case 2
		xSql = xSql & " AND (S_売上伝票HF.発注日='' OR S_仕入伝票HF.発注日='')"
	end select
	'仕入先絞込み
	if aglngSiiresakiCd<>"NOSELECT" then
 		xSql = xSql & " AND S_仕入伝票HF.仕入先CD = " & aglngSiiresakiCd
 	end if
 	'FC登録企業絞込み
	if aglngFcKigyoCd<>"NOSELECT" then
 		xSql = xSql & " AND S_仕入伝票HF.企業CD = " & aglngFcKigyoCd
 	end if
	'店舗CD絞込み
	If aglngTenpoCd <> "NOSELECT" Then
		xSql = xSql & " AND S_仕入伝票HF.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & "  ORDER BY ソート日,16,3,6" 

	'検索データの取得
    Dim xRuikeiFieldIdx()
    if agintOldFlg = 1 then
        ReDim xRuikeiFieldIdx(0)
        xRuikeiFieldIdx(0) = 8     '出荷金額－買掛金額
    else
        ReDim xRuikeiFieldIdx(1)
        xRuikeiFieldIdx(0) = 25    '出荷税抜金額 - 買掛税抜金額
        xRuikeiFieldIdx(1) = 26    '出荷消費税 - 買掛消費税
    end if
	agblnResultFlg = afMkSearchTbl(xSql,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,xRuikeiFieldIdx,9,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		call asDisplayHTML(1)
		exit sub
	case SQL_NG
	'エラー
		call asDisplayHTML(99)
		exit sub
	case else
	'HTML文作成
		call asEditHTML		
	end select	
	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2003/03/25 Ver 002 月度違いデータの赤字表示機能の説明追加　by toho大森
'************************************************************************
	Dim apintIdx
	
	%>
	
<BODY onUnload="asWindowChk();">
	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<FORM action="meisai.asp" method="post" name="frmData" target="fraMeisai">
	<TR>
		<TD width="100%" align="center">
		<% '700px→100% %>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="20px">
		<TR>
	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE,BUTTON_NEXT
	%>
			<% '35→40 %>
			<TD width="40%"></TD>
	<%
	'最後,途中のページのときの処理
	case BUTTON_BACK,BUTTON_BOTH
	%>
			<% '35→40 %>
			<TD  width="40%" align="right">　
				<INPUT type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75px"
				onclick="frmData.hidKensakuHoukou.value=2;asDisable(true);frmData.submit();"></TD>
	<%	
	end select
	%>
			<% '30→20 %>
			<TD width="20%" align="center">
				<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
					   bordercolor		=<% = BUYING_TABLE_BORDERCOLOR %> 
					   bordercolordark	=<% = BUYING_TABLE_BORDERCOLORDARK %> 
					   bordercolorlight	=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
						<TR>		
						<TD NOWRAP ALIGN="center" bgcolor=<% = BUYING_TABLE_TITLE %> height="21px">
							<FONT color=white>件数：</FONT>
							<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
							<FONT color=white>件</FONT>
							<select name="selPage" onChange="afMovePage(<%=agintHyoujiKensu%>,this.value);"> 
						<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
								If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
						%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
						<%		Else %>
									<option value="<%=apintIdx%>"><%=apintIdx%></option>
						<%		End If %>
						<%	Next %>
							</select>
							<FONT color=white>（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）</FONT>
						</TD></TR>	
				</TABLE></TD>
			<% '15→10 %>
			<TD width="10%" align="left">
	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
				<INPUT type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width="75" 
				onclick="frmData.hidKensakuHoukou.value=1;asDisable(true);frmData.submit();">
	<%	
	end if	
	%>
			</TD>
			<% '20→30 %>
			<TD width="30%" align="left">
				<table width="100%" height="20px" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr>
					<td bgcolor="<%=CON_COLOR_NOSYUKKA%>" width="10%">&nbsp;</td>
					<% '40→15 %>
					<td width="15%">未出荷</td>
					<td bgcolor="<%=CON_COLOR_NOKENPIN%>" width="10%">&nbsp;</td>
					<td width="15%">未検品</td>
					<% '2列追加 %>
					<td width="10%"><FONT COLOR="<%=CON_COLOR_GETUDOSAI%>">赤字</FONT></td>
					<td width="40%">買掛月度違い</td>
				</tr></table>
			</TD>
		</TR>
	</TABLE>			
		<INPUT type="hidden" name="hidKensakuHoukou" value="1">
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<INPUT type="hidden" name="hidDateFrom" value="<% = agstrDateFrom %>">
		<INPUT type="hidden" name="hidDateTo" value="<% = agstrDateTo %>">
		<INPUT type="hidden" name="selShiiresaki" value="<% = aglngSiiresakiCd %>">
		<INPUT type="hidden" name="selDenpKbn" value="<% = agintDenpKbn %>">
		<INPUT type="hidden" name="selKigyo" value="<% = aglngFcKigyoCd %>">
		<INPUT Type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	</FORM></TD></TR>
	<TR><td ALIGN="center">

	<%
	
	call asKekkaTbl	
	
	%>
	</td></tr>
	</table>

</BODY>
</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 002
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: apintKensakuHoukou : 検索方向	
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2003/03/25 Ver 002 精算仕入日の表示機能修正　by toho大森
'*            : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xIdx	'ループカウンタ
Dim xBgColor

%>	
	<table width="900px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = BUYING_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = BUYING_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
		<tr height="26px">
			<td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">精算仕入日</font></td>
			<td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">仕入日</font></td>
			<td noWrap width="150px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">店舗名</font></td>
			<td noWrap width="170px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">仕入先</font></td>
			<td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">伝票番号</font></td>

            <% if agintOldFlg = 1 Then %>
			    <td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">出荷金額</font></td>
			    <td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">買掛金額</font></td>
			    <td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">差異金額</font></td>
            <% else %>
			    <td noWrap width="85px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">出荷税抜金額</font></td>
			    <td noWrap width="75px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">出荷消費税</font></td>
			    <td noWrap width="85px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">買掛税抜金額</font></td>
			    <td noWrap width="75px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">買掛消費税</font></td>
			    <td noWrap width="85px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">差異税抜金額</font></td>
			    <td noWrap width="75px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				    <font color="white">差異消費税</font></td>
            <% end if %>
			<td noWrap width="90px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">差異金額累計</font></td>
			<td noWrap width="70px" bgcolor=<% = BUYING_TABLE_TITLE %> ALIGN="center">
				<font color="white">仕入先<br>伝票番号</font></td></tr>
<%
	for xIdx = 0 to ubound(agstrTblData,2)
		xBgColor = BUYING_TABLE_FIELD
		if isNull(agstrTblData(14,xIdx)) then 
		'未検品
			xBgColor = CON_COLOR_NOKENPIN
		end if
		if isNull(agstrTblData(13,xIdx)) then 
		'未出荷
			xBgColor = CON_COLOR_NOSYUKKA
		end if

		'買掛月度に差異があるデータの精算仕入日を赤字表示する
		if agstrTblData(17,xIdx) = 1 then 
			agstrFontColor = CON_COLOR_GETUDOSAI
		else
			agstrFontColor = "Black"
		end if
		
		if agstrTblData(11,xIdx)="1" then
			agstrTblData(6,xIdx)=ccur(cfSetZero(agstrTblData(6,xIdx)))*(-1)
			agstrTblData(7,xIdx)=ccur(cfSetZero(agstrTblData(7,xIdx)))*(-1)
			agstrTblData(8,xIdx)=ccur(cfSetZero(agstrTblData(8,xIdx)))*(-1)

    		agstrTblData(21,xIdx)=ccur(cfSetZero(agstrTblData(21,xIdx)))*(-1)
			agstrTblData(22,xIdx)=ccur(cfSetZero(agstrTblData(22,xIdx)))*(-1)
			agstrTblData(23,xIdx)=ccur(cfSetZero(agstrTblData(23,xIdx)))*(-1)
			agstrTblData(24,xIdx)=ccur(cfSetZero(agstrTblData(24,xIdx)))*(-1)
            agstrTblData(25,xIdx)=ccur(cfSetZero(agstrTblData(25,xIdx)))*(-1)
            agstrTblData(26,xIdx)=ccur(cfSetZero(agstrTblData(26,xIdx)))*(-1)
		end if

%>
		<tr height="20px" bgcolor=<% = xBgColor %>>
<%			'精算仕入日がNULLの場合、売上日を表示する
			if isNull(agstrTblData(16,xIdx)) then %> 
				<td ALIGN="left"><FONT color=<% = agstrFontColor %>>
				<%= cfSetSpace(agstrTblData(0,xIdx)) %></FONT></td>
<%			else %> 
				<td ALIGN="left"><FONT color=<% = agstrFontColor %>>
				<%= cfSetSpace(agstrTblData(16,xIdx)) %></FONT></td>
<%			end if %> 
			<td ALIGN="left"><%= cfSetSpace(agstrTblData(1,xIdx)) %></td>
			<td ALIGN="left"><%= cfSetSpace(agstrTblData(3,xIdx)) %></td>
			<td ALIGN="left"><%= cfSetSpace(agstrTblData(4,xIdx)) %></td>							
			<td ALIGN="right">
<%				'売上日も買掛明細画面へPOSTする－月度JOIN条件が無い売上日(20番目)・精算仕入日(21番目)を使用 %>
				<a href="JavaScript:asOpenWin('<%=agstrTblData(12,xIdx)%>','<%=agstrTblData(2,xIdx)%>',
											  '<%=agstrTblData(1,xIdx)%>', '<%=agstrTblData(5,xIdx)%>',
											  '<%=agstrTblData(20,xIdx)%>','<%=agstrTblData(8,xIdx)%>',
											  '<%=agstrTblData(15,xIdx)%>','<%=agstrTblData(19,xIdx)%>',
                                              '<%=agstrTblData(25,xIdx)%>','<%=agstrTblData(26,xIdx)%>');">
											  <%= agstrTblData(5,xIdx) %></a></td>
            <% if agintOldFlg = 1 Then %>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(6,xIdx)),0) %></td>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(7,xIdx)),0) %></td>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(8,xIdx)),0) %></td>
            <% else %>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(21,xIdx)),0) %></td>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(22,xIdx)),0) %></td>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(23,xIdx)),0) %></td>
			    <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(24,xIdx)),0) %></td>
                <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(25,xIdx)),0) %></td>
                <td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(26,xIdx)),0) %></td>
            <% end if %>
			<td ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(9,xIdx)),0) %></td>
			<td	ALIGN="right"><%= cfSetSpace(agstrTblData(10,xIdx)) %></td></tr>
<%
	next
%>
	</table>
<%
end sub
%>

<%
function afMkSearchTbl(xSQL,xPageHoukou,xMax,xRcdNumber,xRcdCount,xResultTbl(),xRuikeiFieldIdx,xRuikeiIdx,xDBcon)
'*******************************************************************************************************************
'*  関数名　　: function afMkSearchTbl()
'*  版数　　　: 002
'*  機能概要　: 検索結果を配列に格納(検索用(ページ付き))
'*  引数　　　: xSQL SQL文
'*      　　　: xPageHoukou 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
'*      　　　: xMax 1ページ最大表示件数
'*      　　　: ByRef xRcdNumber 検索開始レコード位置(IN/OUT)
'*      　　　: ByRef xRcdCount 検索結果レコード数(OUT)
'*      　　　: ByRef xResultTbl() 結果が格納される配列(OUT)
'*           : xRuikeiFieldIdx 累計項目(添え字)
'*           : xRuikeiIdx 累計格納項目(添え字)
'*      　　　: xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了
'*      　　　: SQL_DATA_DEL ﾃﾞｰﾀ無し(他ユーザにより削除等)
'*      　　　: BUTTON_NONE 成功(ボタン表示無し), BUTTON_NEXT 成功(次ページボタン要)
'*      　　　: BUTTON_BACK 成功(戻ページボタン要), BUTTON_BOTH 成功(次戻ページボタン要)
'*  備考　　　:
'*  更新履歴　: 2002/11/29 Ver 001 版数を001とする  by 山村 (commonのafMkSearchTblに累計機能を追加)
'*            : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'*******************************************************************************************************************
Dim xCol
Dim i
Dim j
Dim s
Dim xRuikei
Dim xRuikeiTarget
    	
on error resume next

	xCol = 0
	i = 0
	j = 0

	Erase xResultTbl
	
	if xDBcon = true then 
		'データベース接続
		if cfConnectDatabase = false then
			afMkSearchTbl = SQL_NG
			exit function
		end if
	end if
	
	objRS.Open xSQL,objConn,3

	if objRS.EOF = true then
		'検索データ無し
		afMkSearchTbl = SQL_DATA_NONE
		xRcdCount = 0
	else
		xRcdCount = objRS.RecordCount  '検索結果のトータルレコード数
		'プロシージャ使用時
		if xRcdCount = -1 then
			xRcdCount = 0
			Do UNTIL objRS.EOF
				xRcdCount = xRcdCount + 1			
				objRS.MoveNext			
			Loop
			objRS.MoveFirst
		end if
	
		'現在のレコードナンバー設定
		Select case xPageHoukou
		case 0
		'検索初回時
			xRcdNumber = 0
		case 1
		'次ページボタン押下検索
			xRcdNumber = cint(xRcdNumber) + cint(xMax)
		case else
		'戻ページ押下検索
			xRcdNumber = cint(xRcdNumber) - cint(xMax)
		end select
		
		'指定レコードまで移動
		objRS.MoveFirst
		j = 0
		xRuikei = 0
		do until j = xRcdNumber
            xRuikeiTarget = 0
            For s = 0 To ubound(xRuikeiFieldIdx)
                xRuikeiTarget = ccur(xRuikeiTarget) + ccur(objRS(xRuikeiFieldIdx(s)))
            Next
            '返品伝票はマイナス化して累計
            if cint(objRS(11)) = 1 then
                xRuikeiTarget = ccur(xRuikeiTarget) * (-1)
            end if
			xRuikei = ccur(xRuikei) + ccur(xRuikeiTarget)
			j = j + 1
			objRS.MoveNext
		loop
		
		'他ユーザからの削除チェック
		if (objRS.EOF = true) or (objRS.BOF = true) then
			if cint(xPageHoukou) = 1 then
			'次ページボタン押下時にデータが1件も無い時
				if xDBcon = true then 
					'データベース接続解除
					call cfCloseDatabase
				else
					objRS.Close
				end if
				'一つ前のレコードナンバーでデータ取得
				afMkSearchTbl = afMkSearchTbl(xSQL,2,xMax,xRcdNumber,xRcdCount,xResultTbl,xRuikeiFieldIdx,xRuikeiIdx,xDBcon)
				exit function
			else
				afMkSearchTbl = SQL_DATA_DEL
			end if
		else
			if xRcdNumber = 0 then
			'検索初回時の設定
				afMkSearchTbl = BUTTON_NEXT
			else
				afMkSearchTbl = BUTTON_BOTH
			end if
			'配列にデータを格納
			xCol = objRS.Fields.Count - 1  '結果格納配列の列数設定
			
			For j = 0 to xMax - 1
				Redim preserve xResultTbl(xCol,j)
				For i = 0 to xCol
					xResultTbl(i,j) = objRS(i)
				Next
                xRuikeiTarget = 0
                For s = 0 To ubound(xRuikeiFieldIdx)
                    xRuikeiTarget = ccur(xRuikeiTarget) + ccur(objRS(xRuikeiFieldIdx(s)))
                Next
                '返品伝票はマイナス化して累計
                if cint(objRS(11)) = 1 then
                    xRuikeiTarget = ccur(xRuikeiTarget) * (-1)
                end if
				xRuikei = ccur(xRuikei) + ccur(xRuikeiTarget)
				xResultTbl(xRuikeiIdx,j) = xRuikei
				objRS.MoveNext 
				if objRS.EOF  then				
					if cint(xRcdNumber) = 0 then
						afMkSearchTbl = BUTTON_NONE
					else
						afMkSearchTbl = BUTTON_BACK
					end if
					exit for
				end if
			Next
		end if
	end if
	
	if err <> 0 then
		afMkSearchTbl = SQL_NG
	end if
	if xDBcon = true then 
		'データベース接続解除
		call cfCloseDatabase
	else
		objRS.Close
	end if
	
end function
%>

<%
Sub asDisplayHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case cint(pErrCd)
	case 1
		xMsg = "検索データはありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td NOWRAP align="center">
		<font color="red"><strong><%=xMsg%></strong></font></td></tr>
	</table>
</body>
</html>
<%	
end sub
%>
	
<SCRIPT LANGUAGE="JavaScript">
<!--
function afMovePage(apHyoujiKensu, apRecCnt)
{
	asDisable(true);

	document.frmData.hidKensakuHoukou.value = 1;
	document.frmData.hidRcdNumber.value = apHyoujiKensu * (apRecCnt - 2);
	document.frmData.submit();
}

function asDisable(bMode)
{
<%	Select Case Clng(agblnResultFlg)
		Case BUTTON_BACK %>
			// 前ページがある場合
			frmData.btnBefore.disabled = bMode;
<%		Case BUTTON_NEXT %>
			// 次ページがある場合
			frmData.btnAfter.disabled = bMode;
<%		Case BUTTON_BOTH %>
			// 前後ページがある場合
			frmData.btnBefore.disabled = bMode;
			frmData.btnAfter.disabled = bMode;
<%	End Select %>

	frmData.selPage.disabled = bMode;
}

//-->
</SCRIPT>
