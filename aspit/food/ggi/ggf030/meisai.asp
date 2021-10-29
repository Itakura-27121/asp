<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%'Apd -S- Rev 13.6.19%>
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%'Apd -E- Rev 13.6.19%>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/28 Ver 001 版数を001とする  by 田代
'*              : 2005/04/06 Ver 002 配送センター対応  by toho大森
'*              : 2005/10/07 Rev 5.10.11 客注対応 by 安倍
'*              : 2006/05/18 Rev 6.5.18 ﾏｲﾅｽ時のバグ修正 by 安倍
'*              : 2008/12/09 Rev 8.12.09 G_在庫FがINSERTされる場合のバグ対応 by大庭
'*              : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'*              : 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'*              : 2013/11/14 Rev 13.11.14 M_在庫ｺﾝﾄﾛｰﾙの『単価計算区分2』が"1"の場合、
'*              :                         在庫の最終仕入単価は店舗単位で管理する(アイビー) by福岡
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<%'Add -S- Rev 13.6.19%>
<script type="text/javascript" src="../../../food/common/javascript/jquery.js?201211151530"></script>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%'Add -E- Rev 13.6.19%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    Dim aglngKigyoCd                    '企業コード
    Dim agintKensu                      '表示件数
    Dim agintKensakuHoukou              '検索方向
    Dim agintRcdNumber                  '表示データ先頭
    Dim agintKensakuJyouken             '検索条件
    Dim agstrYear                       '年
    Dim agstrMonth                      '月
    Dim agstrDay                        '日
    Dim agstrFurikaebi                  '振替日
    Dim agstrNouhinbi                   '納品日
    Dim aglngSakiTenpoCd                '振替先店舗CD
    Dim aglngSakiBumonCd                '振替先部門CD
    Dim aglngMotoTenpoCd                '振替元店舗CD
    Dim aglngMotoBumonCd                '振替元部門CD

    Dim aglngKamokuCd					'科目CD

    Dim aglngFurikaeKbn                 '振替区分
    Dim aglngFurikaePtn                 '振替パターン
    Dim aglngShimeFlg                   '締フラグ

    Dim agblnReadOnly                   '読込専用

    Dim agstrShimeNengetsu              '在庫締年月
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ
    Dim agstrTaisyoubiFrom              '対象日(From)
    Dim agstrTaisyoubiTo                '対象日(To)
	Dim aglngKanriNumber				'管理番号
	Dim aglngID							'ID

    Dim agstrSessionID                  'セッションID
    Dim agstrSysDate                    'システム日付

    Dim agstrProcID                     'プログラムID

    Dim agstrDataTbl()                  '検索結果データ
    Dim aglngDataCnt                    '検索データ総数
    Dim agstrSyokuzaiCdTbl()            '食材CDデータ
    Dim aglngSyokuzaiCdCnt              '食材CDデータ総数
    Dim aglngMeisaiCnt                  '明細行数
    Dim agstrResultFlg                  '検索結果フラグ
    Dim agEditFlg                       '編集フラグ
    Dim agstrErrMsg                     'エラーメッセージ

'Add -S- Rev 13.6.19
    Dim agstrFuriGetsudo				'振替月度
'Add -E- Rev 13.6.19

'Add -S- Rev 13.11.14
    Dim agintTankaKKbn2				    '単価計算区分2
'Add -E- Rev 13.11.14

    Const COLIDX_FURIKAEBI = 0          '振替日
    Const COLIDX_HATTYUUBI = 1          '発注日
    Const COLIDX_NOUHINBI = 2           '納品日
    Const COLIDX_SYOKUZAICD = 3         '食材CD
    Const COLIDX_SYOKUZAINM = 4         '食材名称
    Const COLIDX_SUURYOU = 5            '振替数量
    Const COLIDX_TANNI = 6              '単位
    Const COLIDX_TANKA = 7              '単価
    Const COLIDX_KINGAKU = 8            '金額
    Const COLIDX_HONBUTANKA = 9         '本部最終仕入単価
    Const COLIDX_KAMOKUCD = 10			'科目CD
	Const COLIDX_KANRINUMBER = 11		'管理番号
	Const COLIDX_ID = 12				' ID

    call asMain

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'************************************************************************

    'セッションチェック
    if not cfSessionChk then exit sub

    '情報取得
    call asGetParams
	' JavaScript関数定義、変数定義
    Call asOpenSyokuzaiSubWin()

    '初期表示
    if (agintKensakuHoukou = "0") then
        '決算日の取得
        if afGetKessanbi() = false then exit sub
        '締年月の取得
        if afGetShimeNengatsu() = false then exit sub
        '対象範囲の取得
        If afSetTaisyouHanni() = False Then Exit Sub
        '振替区分の設定
        if afSetFurikaeKbn() = false then exit sub
        'ワーク作成
        if afCreateWkData() = false then exit sub
    end if

    select case Request("hidUpFlg")
    case "0"
        'データ取得
        if afGetData = false then exit sub
        'HTML編集
        call asEditHTML
    case "1"
        'ワーク更新
        if afWkUpdate = false then exit sub
        'データ取得
        if afGetData = false then exit sub
        'HTML編集
        call asEditHTML
    case "2"
        '決算日の取得
        if afGetKessanbi() = false then exit sub
        '締年月の取得
        if afGetShimeNengatsu() = false then exit sub
        '振替区分の設定
        if afSetFurikaeKbn() = false then exit sub

        'ワーク更新
        if afWkUpdate = false then exit sub
        'データ更新
        if afUpdate = false then exit sub
        '結果表示
        if agstrProcId = "GGF010" then
            asGuideHTML(1)
        else
            asErrorHTML(11)
        end if        
    end select

    Call asOpenSyokuzaiSubWin()
end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
':            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ

    '企業コード
    aglngKigyoCd = Session("wk_ComCD")
    'セッションID
    agstrSessionID  = Request("hidSessionID")
    '作成日付
    agstrSysDate = Request("hidSysDate")
    '表示件数
    agintKensu = 10
    '検索方向
    agintKensakuHoukou = Request("hidKensakuHoukou")
    '表示データ先頭
    agintRcdNumber = Request("hidRcdNumber")
    '検索条件
    agintKensakuJyouken = Request("radKensakuJyouken")
    '振替日
    agstrYear = Request("selYear")
    agstrMonth = Request("selMonth")
    agstrDay = Request("selDay")
    agstrFurikaebi = agstrYear & "/" & agstrMonth & "/" & agstrDay
    '納品日
    agstrNouhinbi = Request("hidNouhinbi")
    '振替先店舗CD
    aglngSakiTenpoCd = Request("selSakiTenpo")
    '振替先部門CD
    aglngSakiBumonCd = Request("selSakiBumon")
    '振替元店舗CD
    aglngMotoTenpoCd = Request("selMotoTenpo")
    '振替元部門CD
    aglngMotoBumonCd = Request("selMotoBumon")
    '科目CD
    aglngKamokuCd = Request("selKamoku")

    '振替区分
    aglngFurikaeKbn = Request("hidFurikaeKbn")
    '締フラグ
    aglngShimeFlg = Request("hidShimeFlg")
    'プログラムID
    agstrProcID = Request("hidProcID")
    '読込専用
    agblnReadOnly = Request("hidReadOnly")
    '明細件数
    aglngMeisaiCnt = Request("hidMeisaiCnt")

    '対象日(From)
    agstrTaisyoubiFrom = Request("hidTaisyoubiFrom")
    '対象日(To)
    agstrTaisyoubiTo = Request("hidTaisyoubiTo")

	'管理番号
	aglngKanriNumber = cfSetZero(Request("hidKanriNumber"))
end sub

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ

    afGetKessanbi = false

    '店舗マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afGetKessanbi(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ

    afGetKessanbi = true

end function

function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu()
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetShimeNengatsu = false

    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,true)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agstrShimeNengetsu = ""
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetShimeNengatsu(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    afGetShimeNengatsu = true

end function

' Add -S- Rev 13.11.14
function afGetTankeKKbn2()
'************************************************************************
'*  関数名　　: function afGetTankeKKbn2()
'*  版数　　　: 001
'*  機能概要　: 単価計算区分2の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/11/14 Ver 001 版数を001とする  by 福岡
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetTankeKKbn2 = false

    apstrSQL = "SELECT 単価計算区分2 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfGetSearchData(apstrSQL, agintTankaKKbn2, False)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agintTankaKKbn2 = 0
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTankeKKbn2(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        exit function
    end select

    afGetTankeKKbn2 = true

end function
' Add -E- Rev 13.11.14

Function afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: Function afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrShimebi        '締日
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

	afSetTaisyouHanni = False

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

    agblnReadOnly = 0
    '一覧から起動された場合、更新可能かどうかをチェック
    if agstrFurikaebi <> "" then
        if NOT (aglngShimeFlg = "1") then
            if (agstrTaisyoubiTo < agstrFurikaebi) OR (agstrTaisyoubiFrom > agstrFurikaebi) then
                agblnReadOnly = 1
            end if
		else
			agblnReadOnly = 1
        end if
    end if

	afSetTaisyouHanni = True
end Function

function afSetFurikaeKbn()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintSakiTenpoKbn       '振替先店舗区分
    Dim apintMotoTenpoKbn       '振替元店舗区分

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    afSetFurikaeKbn = false

    '振替先店舗区分の取得
    apstrSQL = "SELECT M_店舗.店舗区分"
    apstrSQL = apstrSQL & " FROM M_店舗"
    apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = " & aglngSakiTenpoCd

    select case cfGetSearchData(apstrSQL,apintSakiTenpoKbn,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afSetFurikaeKbn(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    '振替元店舗区分の取得
    apstrSQL = "SELECT M_店舗.店舗区分"
    apstrSQL = apstrSQL & " FROM M_店舗"
    apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = " & aglngMotoTenpoCd

    select case cfGetSearchData(apstrSQL,apintMotoTenpoKbn,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afSetFurikaeKbn(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

	'振替区分の設定
    if cint(apintSakiTenpoKbn) <> 0 OR cint(apintMotoTenpoKbn) <> 0 then
    '本部振替
        aglngFurikaeKbn = 0
    else
    '振替
        aglngFurikaeKbn = 1
    end if

	'振替パターンの設定
	IF (cint(apintSakiTenpoKbn) = 0 AND cint(apintMotoTenpoKbn) = 0) _ 
	   OR (cint(apintSakiTenpoKbn) <> 0 AND cint(apintMotoTenpoKbn) <> 0) then
	    aglngFurikaePtn = 0        '店舗間、もしくは本部(配送部門）間の振替
	ELSE
	    IF cint(apintSakiTenpoKbn) = 0 then
	        aglngFurikaePtn = 1    '本部(配送部門）→ 店舗
	    ELSE
	        aglngFurikaePtn = 2    '店舗 → 本部(配送部門）
		end if
    end if

    afSetFurikaeKbn = true

end function

function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*            : 2005/10/07 Rev 5.10.11 客注対応 by 安倍
'*            : 2005/12/20 Rev 5.12.21 ﾋﾟｯｷﾝｸﾞ日追加対応 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*            : 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'************************************************************************
    Dim apobjCommand       'ｺﾏﾝﾄﾞ
    Dim apstrSQL           'SQL文
	Dim strGetsudo         '月度

	Dim aplngKamokuCd

     'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    afCreateWkData=false

    'システム日付・セッションID取得
    agstrSysDate = cfSetDatetime()

    'DB接続
    call cfConnectDatabase

    '月度の取得
	call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strGetsudo)

'Add -S- Rev 13.6.19
	agstrFuriGetsudo = strGetsudo
'Add -E- Rev 13.6.19

    'ワークテーブルからデータを削除
    apstrSQL = "DELETE FROM WG_食材振替入力 "
    apstrSQL = apstrSQL & "WHERE SESSIONID = " & agstrSessionID
    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
 		Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end if

    'ワークテーブルにデータ追加
	if agstrProcID = "GGF010" then
		'G_入荷予定Fより取得 ⇒ 発注データの振替確定：科目CDが必ず存在するのでリクエスト変数を使用
		apstrSQL = "INSERT INTO WG_食材振替入力 ( "
		apstrSQL = apstrSQL & "SESSIONID,作成日時,処理区分, "
		apstrSQL = apstrSQL & "振替日,納品日,発注日, "
		apstrSQL = apstrSQL & "企業食材CD,企業食材名称,単位名称,発注数量, "
		apstrSQL = apstrSQL & "振替数量,振替金額,振替単価, "
		apstrSQL = apstrSQL & "伝票発行区分,本部最終仕入単価, "
		apstrSQL = apstrSQL & "科目CD,管理番号"
		apstrSQL = apstrSQL & ",振替ID"
'' add-sta 2005/12/20 by Abe
		apstrSQL = apstrSQL & ",ﾋﾟｯｷﾝｸﾞ日"
'' add-end 2005/12/20 by Abe
		apstrSQL = apstrSQL & ") "
		apstrSQL = apstrSQL & "SELECT '" & agstrSessionID & "', "
		apstrSQL = apstrSQL & "'" & agstrSysDate & "', "
		apstrSQL = apstrSQL & "1, "
		apstrSQL = apstrSQL & "'','" & agstrNouhinbi & "',G_入荷予定F.発注日, "
		apstrSQL = apstrSQL & "G_入荷予定F.企業食材CD,VM_企業店舗食材.企業食材名称, "
		apstrSQL = apstrSQL & "M_単位.単位名称, "
		apstrSQL = apstrSQL & "G_入荷予定F.発注ﾛｯﾄ数, "
		apstrSQL = apstrSQL & "G_入荷予定F.発注数量, "
		apstrSQL = apstrSQL & "G_入荷予定F.発注金額, "
		apstrSQL = apstrSQL & "G_入荷予定F.発注単価, "
		apstrSQL = apstrSQL & "G_入荷予定F.伝票発行区分, "
		apstrSQL = apstrSQL & "G_入荷予定F.発注単価, "
		apstrSQL = apstrSQL & "G_入荷予定F.科目CD "
		apstrSQL = apstrSQL & ", 0 "
		apstrSQL = apstrSQL & ", G_入荷予定F.ID "
'' add-sta 2005/12/20 by Abe
		apstrSQL = apstrSQL & ", G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日 "
'' add-end 2005/12/20 by Abe
		apstrSQL = apstrSQL & "FROM (( G_入荷予定F "
		apstrSQL = apstrSQL & "  INNER JOIN VM_企業店舗食材 "
		apstrSQL = apstrSQL & "   ON (G_入荷予定F.企業CD = VM_企業店舗食材.企業CD "
		apstrSQL = apstrSQL & "   AND G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD "
		apstrSQL = apstrSQL & "   AND G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD)) "
		apstrSQL = apstrSQL & "  LEFT JOIN G_在庫F "
		apstrSQL = apstrSQL & "   ON (G_入荷予定F.企業CD = G_在庫F.企業CD "
		apstrSQL = apstrSQL & "   AND G_入荷予定F.店舗CD = G_在庫F.店舗CD "
		apstrSQL = apstrSQL & "   AND G_入荷予定F.部門CD = G_在庫F.部門CD "
		apstrSQL = apstrSQL & "   AND G_入荷予定F.企業食材CD = G_在庫F.企業食材CD)) "
'		apstrSQL = apstrSQL & "  LEFT JOIN G_振替F "
'		apstrSQL = apstrSQL & "   ON (G_入荷予定F.企業CD = G_振替F.企業CD "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.納品日 = G_振替F.納品日 "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.発注日 = G_振替F.発注日 "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.科目CD = G_振替F.科目CD "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD "
'		apstrSQL = apstrSQL & "   AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD)) "
		apstrSQL = apstrSQL & "  LEFT JOIN M_単位 "
		apstrSQL = apstrSQL & "   ON CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "           THEN VM_企業店舗食材.単価単位 "
		apstrSQL = apstrSQL & "           ELSE VM_企業店舗食材.新単価単位 "
		apstrSQL = apstrSQL & "           END = M_単位.単位CD "
		apstrSQL = apstrSQL & "WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = " & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = " & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & aglngKamokuCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.配送部門CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 ='" & agstrNouhinbi & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.発注数量 > 0 "
		apstrSQL = apstrSQL & "AND G_入荷予定F.振替確定ﾌﾗｸﾞ = 0 "
		apstrSQL = apstrSQL & "AND VM_企業店舗食材.本部入数 > 0 "
'		apstrSQL = apstrSQL & "AND G_振替F.企業CD IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.納品日 IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.発注日 IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.振替先店舗CD IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.振替先部門CD IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.振替元店舗CD IS NULL "
'		apstrSQL = apstrSQL & "AND G_振替F.企業食材CD IS NULL "
'' add-sta 
'		apstrSQL = apstrSQL & "AND G_振替F.管理番号 IS NULL "
'' add-end
	else
		'G_振替Fより取得 ⇒ 新規及び変更振替確定：科目CDが未指定を考慮
		apstrSQL = "INSERT INTO WG_食材振替入力 ( "
		apstrSQL = apstrSQL & "SESSIONID,作成日時,処理区分, "
		apstrSQL = apstrSQL & "振替日,納品日,発注日, "
		apstrSQL = apstrSQL & "企業食材CD,企業食材名称,単位名称,発注数量, "
		apstrSQL = apstrSQL & "振替数量,振替金額,振替単価, "
		apstrSQL = apstrSQL & "伝票発行区分,本部最終仕入単価, "
		apstrSQL = apstrSQL & "科目CD,管理番号"
		apstrSQL = apstrSQL & ",振替ID"
'' add-sta 2005/12/20 by Abe
		apstrSQL = apstrSQL & ",ﾋﾟｯｷﾝｸﾞ日"
'' add-end 2005/12/20 by Abe
		apstrSQL = apstrSQL & ") "
		apstrSQL = apstrSQL & "SELECT '" & agstrSessionID & "', "
		apstrSQL = apstrSQL & "'" & agstrSysDate & "', "
		apstrSQL = apstrSQL & "CASE WHEN G_振替F.振替数量 IS NULL "
		apstrSQL = apstrSQL & "     THEN 1 ELSE 0 END, "
		apstrSQL = apstrSQL & "G_振替F.振替日,G_振替F.納品日,G_振替F.発注日, "
		apstrSQL = apstrSQL & "G_振替F.企業食材CD,VM_企業店舗食材.企業食材名称, "
		apstrSQL = apstrSQL & "M_単位.単位名称,0, "
		apstrSQL = apstrSQL & "G_振替F.振替数量,G_振替F.振替金額,G_振替F.振替単価,0, "
'Upd -S- Rev 13.6.19
'		apstrSQL = apstrSQL & "CASE "
'		apstrSQL = apstrSQL & "  WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "   AND VM_企業店舗食材.新単価開始日 > '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "  THEN VM_企業店舗食材.本部旧売価 "
'		apstrSQL = apstrSQL & "  WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "   AND VM_企業店舗食材.新単価開始日 <= '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "  THEN VM_企業店舗食材.本部新売価 "
'		apstrSQL = apstrSQL & "  WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "   AND VM_企業店舗食材.新新単価開始日 > '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "  THEN VM_企業店舗食材.新本部旧売価 "
'		apstrSQL = apstrSQL & "  WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "   AND VM_企業店舗食材.新新単価開始日 <= '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "  THEN VM_企業店舗食材.新本部新売価 END, "
		apstrSQL = apstrSQL & "CASE "
		apstrSQL = apstrSQL & "  WHEN VM_企業店舗食材.半製品区分 = 1 THEN 0 ELSE "
		apstrSQL = apstrSQL & "  CASE "
		apstrSQL = apstrSQL & "    WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "     AND VM_企業店舗食材.新単価開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "    THEN VM_企業店舗食材.本部旧売価 "
		apstrSQL = apstrSQL & "    WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "     AND VM_企業店舗食材.新単価開始日 <= '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "    THEN VM_企業店舗食材.本部新売価 "
		apstrSQL = apstrSQL & "    WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "     AND VM_企業店舗食材.新新単価開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "    THEN VM_企業店舗食材.新本部旧売価 "
		apstrSQL = apstrSQL & "    WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "     AND VM_企業店舗食材.新新単価開始日 <= '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "    THEN VM_企業店舗食材.新本部新売価 END "
		apstrSQL = apstrSQL & "END, "
'Upd -E- Rev 13.6.19
		'科目追加：科目選択指定時(0以外)は振替F、0指定時は大分類Mから科目CDをセット
		if aglngKamokuCd <> "0" then
			apstrSQL = apstrSQL & "G_振替F.科目CD "
		else
'Upd -S- Rev 13.6.19
'			apstrSQL = apstrSQL & "M_企業食材.科目CD "
			apstrSQL = apstrSQL & "M_科目.科目CD "
'Upd -S- Rev 13.6.19
		end if
		apstrSQL = apstrSQL & ", G_振替F.管理番号 "
		apstrSQL = apstrSQL & ", G_振替F.ID "
'' add-sta 2005/12/20 by Abe
		apstrSQL = apstrSQL & ", G_振替F.ﾋﾟｯｷﾝｸﾞ日 "
'' add-end 2005/12/20 by Abe
		apstrSQL = apstrSQL & "FROM (( G_振替F "
		apstrSQL = apstrSQL & "  INNER JOIN VM_企業店舗食材 "
		apstrSQL = apstrSQL & "   ON (G_振替F.企業CD = VM_企業店舗食材.企業CD "
		apstrSQL = apstrSQL & "   AND G_振替F.振替元店舗CD = VM_企業店舗食材.店舗CD "
		apstrSQL = apstrSQL & "   AND G_振替F.企業食材CD = VM_企業店舗食材.企業食材CD)) "
		apstrSQL = apstrSQL & "  LEFT JOIN G_在庫F "
		apstrSQL = apstrSQL & "   ON (G_振替F.企業CD = G_在庫F.企業CD "
		apstrSQL = apstrSQL & "   AND G_振替F.振替元店舗CD = G_在庫F.店舗CD "
		apstrSQL = apstrSQL & "   AND G_振替F.振替元部門CD = G_在庫F.部門CD "
		apstrSQL = apstrSQL & "   AND G_振替F.企業食材CD = G_在庫F.企業食材CD)) "
		apstrSQL = apstrSQL & "  LEFT JOIN M_単位 "
'Upd -S- Rev 13.6.19
'		apstrSQL = apstrSQL & "   ON CASE WHEN " & aglngFurikaeKbn & " = 0 "
'		apstrSQL = apstrSQL & "           THEN VM_企業店舗食材.本部在庫単位 "
'		apstrSQL = apstrSQL & "           ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
'		apstrSQL = apstrSQL & "                     THEN VM_企業店舗食材.単価単位 "
'		apstrSQL = apstrSQL & "                     ELSE VM_企業店舗食材.新単価単位 END "
'		apstrSQL = apstrSQL & "           END = M_単位.単位CD "
		apstrSQL = apstrSQL & "   ON CASE WHEN VM_企業店舗食材.半製品区分 = 1 "
		apstrSQL = apstrSQL & "           THEN VM_企業店舗食材.本部在庫単位 "
		apstrSQL = apstrSQL & "           ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "                     THEN VM_企業店舗食材.単価単位 "
		apstrSQL = apstrSQL & "                     ELSE VM_企業店舗食材.新単価単位 END "
		apstrSQL = apstrSQL & "           END = M_単位.単位CD "
'Upd -E- Rev 13.6.19
		'科目コード取得 ⇒ 新規振替確定：科目CDが未指定の場合は食材大分類の科目CDを使用
		if aglngKamokuCd = "0" then
			apstrSQL = apstrSQL & "  LEFT JOIN ( "
			apstrSQL = apstrSQL & "    SELECT M_企業食材.企業CD,M_企業食材.企業食材CD,M_大分類.科目CD"
'Add -S- Rev 13.6.19
			apstrSQL = apstrSQL & "         , M_企業食材.大分類CD,M_企業食材.中分類CD"
'Add -E- Rev 13.6.19
			apstrSQL = apstrSQL & "    FROM M_企業食材"
			apstrSQL = apstrSQL & "      INNER JOIN M_大分類"
			apstrSQL = apstrSQL & "      ON M_企業食材.企業CD = M_大分類.企業CD"
			apstrSQL = apstrSQL & "      AND M_企業食材.大分類CD = M_大分類.大分類CD"
			apstrSQL = apstrSQL & "    WHERE M_企業食材.企業CD = " & aglngKigyoCd & ") AS M_企業食材"
			apstrSQL = apstrSQL & "   ON (G_振替F.企業CD = M_企業食材.企業CD "
			apstrSQL = apstrSQL & "   AND G_振替F.企業食材CD = M_企業食材.企業食材CD) "
'Add -S- Rev 13.6.19
			'M_科目変換設定_優先順1join
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.店舗CD = " &	aglngMotoTenpoCd
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.部門CD = " &	aglngMotoBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
			apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
			'M_科目変換設定_優先順2join
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.店舗CD = " &	aglngMotoTenpoCd
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.部門CD = " &	aglngMotoBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
			'M_科目変換設定_優先順3join
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.部門CD = " &	aglngMotoBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
			apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
			'M_科目変換設定_優先順4join
			apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
			apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.部門CD = " &	aglngMotoBumonCd
			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
			apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
			'M_科目join
			apstrSQL = apstrSQL & " LEFT JOIN "
			apstrSQL = apstrSQL & "   M_科目 "
			apstrSQL = apstrSQL & "    ON M_企業食材.企業CD = M_科目.企業CD "
			apstrSQL = apstrSQL & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
			apstrSQL = apstrSQL & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
			apstrSQL = apstrSQL & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
			apstrSQL = apstrSQL & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
			apstrSQL = apstrSQL & "   ,            ISNULL(M_企業食材.科目CD, 0)"
			apstrSQL = apstrSQL & "              ) "
			apstrSQL = apstrSQL & "            ) "
			apstrSQL = apstrSQL & "          ) "
			apstrSQL = apstrSQL & "        ) = M_科目.科目CD "
'Add -E- Rev 13.6.19
		end if
		apstrSQL = apstrSQL & "WHERE G_振替F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_振替F.振替先店舗CD = " & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND G_振替F.振替先部門CD = " & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND G_振替F.振替元店舗CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND G_振替F.振替元部門CD = " & aglngMotoBumonCd & " "
		'科目追加：科目選択指定時(0以外)は条件に付加
		if aglngKamokuCd <> "0" and aglngKamokuCd <> "" and ISNULL(aglngKamokuCd) = false then
			apstrSQL = apstrSQL & "AND G_振替F.科目CD = " & aglngKamokuCd & " "
		end if
		apstrSQL = apstrSQL & "AND G_振替F.振替日 = '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "AND G_振替F.振替区分 = " & aglngFurikaeKbn & " "
'' add-sta 
		' 管理番号が設定されているならば絞り込む
		If aglngKanriNumber <> "0" And aglngKanriNumber <> "" And IsNull(aglngKanriNumber) = False Then
			apstrSQL = apstrSQL & "AND G_振替F.管理番号 = " & aglngKanriNumber
		End If
'' add-end
	end if

    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
 		Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end if

    afCreateWkData = true

end function

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintResultFlg          '戻り値

     'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    afGetData = false

    apstrSQL = "SELECT 振替日,発注日,納品日,企業食材CD,企業食材名称,振替数量"
    apstrSQL = apstrSQL & ",単位名称,振替単価,振替金額,本部最終仕入単価"
	'科目追加
    apstrSQL = apstrSQL & ",科目CD"
	apstrSQL = apstrSQL & ",管理番号"
	apstrSQL = apstrSQL & ",振替ID"
    apstrSQL = apstrSQL & " FROM WG_食材振替入力"
    apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
	apstrSQL = apstrSQL & " AND 管理番号 = " & aglngKanriNumber
    apstrSQL = apstrSQL & " ORDER BY 企業食材CD,発注日,納品日"

    agstrResultFlg = cfMkSearchTbl(apstrSQL,agintKensakuHoukou,agintKensu,agintRcdNumber,aglngDataCnt,agstrDataTbl,true)

    select case agstrResultFlg
    case SQL_SUCCESS
    case SQL_DATA_NONE
        if agblnReadOnly = "1" then
''            call asErrorHTML(1)
			Call asErrorHTML(20)
            exit function
        else
            afGetData = true
            exit function
        end if
    case SQL_NG
    '異常終了
		Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    apstrSQL = "SELECT 企業食材CD"
    apstrSQL = apstrSQL & " FROM WG_食材振替入力"
    apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
    apstrSQL = apstrSQL & " AND 発注日 = '' AND 納品日 = ''"
	apstrSQL = apstrSQL & " AND 管理番号 = " & aglngKanriNumber
    apstrSQL = apstrSQL & " ORDER BY 企業食材CD"

    select case cfMkArraySearchData(apstrSQL,aglngSyokuzaiCdCnt,agstrSyokuzaiCdTbl,True)
    case SQL_SUCCESS
    case SQL_DATA_NONE
    case SQL_NG
    '異常終了
		Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    afGetData = true

end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'************************************************************************
    Dim aplngIdx        'ループカウンタ

    agEditFlg = true

    'HTML文作成
%>
    <body
<% if agblnReadOnly = "0" then %>
    onload="asReloadCommandAsp('1');afDispInit();
    <% if aglngDataCnt > 0 then %>
    frmMeisai.txtFurikaeSuu[0].focus();
    frmMeisai.txtFurikaeSuu[0].select();
    <% end if %>
    "
<% end if %>
    onUnload="asWindowChk();parent.fraTitle.asWindowChk();" >
    <center>
    <form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
    <!--ボタン・件数部-->
    <%
    'ページ判定処理
    select case agstrResultFlg
    '初回検索時,残りデータ無しの処理
    case BUTTON_NONE
    %>
        <table border="0" cellspacing="0" cellpadding="1">
            <tr>
                <td width="25%">　
                    <label style="WIDTH: 75px" width="75px"></label></td>
    <%
    '最後のページのときの処理
    case BUTTON_BACK
    %>
        <table border="0" cellspacing="0" cellpadding="1">
            <tr>
                <td width="25%" align="right">　
                    <input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px"
                        onclick="afMeisaiChange(2);"></td>
    <%
    '途中のページのときの処理
    case BUTTON_BOTH
    %>
        <table border="0" cellspacing="0" cellpadding="1">
            <tr>
                <td width="25%" align="right">　
                    <input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px"
                        onclick="afMeisaiChange(2);"></td>
    <%
    '最初のページのときの処理
    case BUTTON_NEXT
    %>
        <center>
        <table border="0" cellspacing="0" cellpadding="1">
            <tr>
                <td width="25%" align="right">　
                    <label style="WIDTH: 75px" width="75px">
                    </label></td>
    <%
    end select
    %>
                <td width="50%" align="center">
                    <table width="200px" border="1" cellspacing="0" cellpadding="0"
                           bordercolor      ="<% = GG_TABLE_BORDERCOLOR %>"
                           bordercolordark  ="<% = GG_TABLE_BORDERCOLORDARK %>"
                           bordercolorlight ="<% = GG_TABLE_BORDERCOLORLIGHT %>">
                            <tr height="23px">
                            <td nowrap align="center" bgcolor="<% = GG_TABLE_TITLE %>">
                                <font color="white">件数：</font>
                                <font color="white"><strong><span id="spnKensuu"><% = aglngDataCnt %></span></strong></font>
                                <input type="hidden" name="hidKensuu" value="<%=aglngDataCnt%>">
                                <font color="white">件（<% = agintRcdNumber/agintKensu+1%> /
                                <% if aglngDataCnt = 0 then %>
                                <% = "1" %>
                                <% else %>
                                <%= (Clng(aglngDataCnt)+agintKensu-1)\agintKensu%>
                                <% end if%>
                                ページ）</font></td></tr>
                    </table></td>
                <td width="25%" align="left">

    <%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
                <input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 75px" width="75px"
                    onclick="afMeisaiChange(1);">
                </td></tr>
        </table>
    <%else%>
                </td></tr>
        </table>
    <%end if%>
<% if agblnReadOnly = "1" then %>
        <table width="760px" border="1" cellspacing="0" cellpadding="0"
               bordercolor      ="<% = GG_TABLE_BORDERCOLOR %>"
               bordercolordark  ="<% = GG_TABLE_BORDERCOLORDARK %>"
               bordercolorlight ="<% = GG_TABLE_BORDERCOLORLIGHT %>">
            <!--見出し部-->
            <tr>
                <td width="14%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">食材コード</font></td>
                <td width="26%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">食材名</font></td>
                <td width="10%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">発注日</font></td>
                <td width="10%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">納品日</font></td>
                <td width="13%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">振替数量</font></td>
                <td width="7%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">単位</font></td>
                <td width="10%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">単価</font></td>
                <td width="10%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">金額</font></td></tr>
        <%
        aglngMeisaiCnt = 0
        for aplngIdx = 0 to Ubound(agstrDataTbl,2)
        %>
            <tr height="20px">
                <!--食材CD-->
                <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_SYOKUZAICD,aplngIdx)%><br></td>
                <!--食材名-->
                <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_SYOKUZAINM,aplngIdx)%><br></td>
                <!--発注日-->
                <td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_HATTYUUBI,aplngIdx)%><br></td>
                <!--納品日-->
                <td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_NOUHINBI,aplngIdx)%><br></td>
                <!--振替数量-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=FormatNumber(agstrDataTbl(COLIDX_SUURYOU,aplngIdx),3)%><br></td>
                <!--単位-->
                <td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=cfSetSpace(agstrDataTbl(COLIDX_TANNI,aplngIdx))%><br></td>
                <!--単価-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
<!--                <%=FormatNumber(agstrDataTbl(COLIDX_TANKA,aplngIdx),2)%><br></td>
 -->
					<span id="spnTanka">
                    <%=FormatNumber(agstrDataTbl(COLIDX_TANKA,aplngIdx),2)%>
                    </span><br></td>
                <input type="hidden" name="hidFurikaeTanka" value="<%=agstrDataTbl(COLIDX_TANKA,aplngIdx)%>">
                <input type="hidden" name="hidDefFurikaeTanka" value="<%=agstrDataTbl(COLIDX_TANKA,aplngIdx)%>">
                <!--金額-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <span id="spnFurikaeKingaku">
                        <%=FormatNumber(agstrDataTbl(COLIDX_KINGAKU,aplngIdx),0)%></span><br></td></tr>
                <input type="hidden" name="hidFurikaeKingaku" value="<%=FormatNumber(agstrDataTbl(COLIDX_KINGAKU,aplngIdx),0)%>">
                <!--食材CD-->
                <input type="hidden" name="hidSyokuzaiCd" value="<%=agstrDataTbl(COLIDX_SYOKUZAICD,aplngIdx)%>">
                <!--更新フラグ-->
                <input type="hidden" name="hidUpFlg_Row" value="0">
                <!--本部最終仕入単価-->
                <input type="hidden" name="hidHonbuTanka" value="<%=agstrDataTbl(COLIDX_HONBUTANKA,aplngIdx)%>">
                <!--科目コード-->
                <input type="hidden" name="hidKamokuCd" value="<%=agstrDataTbl(COLIDX_KAMOKUCD,aplngIdx)%>">
				<!-- ID -->
				<input type="hidden" name="hidID" value="<%=agstrDataTbl(COLIDX_ID,aplngIdx)%>">
        <%
            aglngMeisaiCnt = aglngMeisaiCnt + 1
        next
        %>
        </table>
<% end if %>
        <span id="spnTable"></span>
<% if agblnReadOnly = "0" then %>
        <br>
        <center>
<%'Upd -S- Rev 13.6.19%>
<!--
        <input type="button" name="btnAdd" value="明細追加"
         onClick="asOpenSyokuzaiSubWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<%=aglngMotoBumonCd%>'
         ,'parent.opener.afMeisaiTsuika(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrTanka,apstrTanka_Hnb)');">
-->
        <input type="button" name="btnAdd" value="明細追加"
         onClick="asOpenSyokuzaiSubWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<%=aglngMotoBumonCd%>'
         ,'parent.opener.afMeisaiTsuika(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrTanka,apstrTanka_Hnb, apintTenkaiFlg)');">
<%'Upd -E- Rev 13.6.19%>
        </center>
<% end if %>
        <!--検索部-->
        <input type="hidden" name="radKensakuJyouken" value="<%=agintKensakuJyouken%>">     <!--検索条件-->
        <input type="hidden" name="selYear" value="<%=agstrYear%>">                         <!--振替日(年)-->
        <input type="hidden" name="selMonth" value="<%=agstrMonth%>">                       <!--振替日(月)-->
        <input type="hidden" name="selDay" value="<%=agstrDay%>">                           <!--振替日(日)-->
        <input type="hidden" name="hidNouhinbi" value="<% = agstrNouhinbi %>">              <!--納品日-->
        <input type="hidden" name="selSakiTenpo" value="<%=aglngSakiTenpoCd%>">             <!--振替先店舗CD-->
        <input type="hidden" name="selSakiBumon" value="<%=aglngSakiBumonCd%>">             <!--振替先部門CD-->
        <input type="hidden" name="selMotoTenpo" value="<%=aglngMotoTenpoCd%>">             <!--振替元店舗CD-->
        <input type="hidden" name="selMotoBumon" value="<%=aglngMotoBumonCd%>">             <!--振替元部門CD-->
        <input type="hidden" name="selKamoku" value="<%=aglngKamokuCd%>">					<!--科目CD-->
        <input type="hidden" name="hidFurikaeKbn" value="<%=aglngFurikaeKbn%>">             <!--振替区分-->
        <input type="hidden" name="hidShimeFlg" value="<%=aglngShimeFlg%>">                 <!--締フラグ-->
        <input type="hidden" name="hidKensakuHoukou">                                       <!--検索方向-->
        <input type="hidden" name="hidRcdNumber" value="<%=agintRcdNumber%>">               <!--開始ﾚｺｰﾄﾞ位置-->
        <input type="hidden" name="hidUpFlg" value="0">                                     <!--更新フラグ-->
        <input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">               <!--ｾｯｼｮﾝID-->
        <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">                 <!--作成日付-->
        <input type="hidden" name="hidMeisaiCnt" value="0">                                 <!--表示明細行数-->
        <input type="hidden" name="hidReadOnly" value="<%=agblnReadOnly%>">                 <!--読込専用フラグ-->
        <input type="hidden" name="hidProcID" value="<%=agstrProcID%>">                     <!--プログラムID-->
        <input type="hidden" name="hidTaisyoubiFrom" value="<%=agstrTaisyoubiFrom%>">       <!--対象日(From)-->
        <input type="hidden" name="hidTaisyoubiTo" value="<%=agstrTaisyoubiTo%>">           <!--対象日(To)-->
		<input type="hidden" name="hidKanriNumber" value="<%=cfSetZero(aglngKanriNumber)%>"><!-- 管理番号 -->
    </form>
    </center>
    </body>
    </html>
<%
end sub

function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークファイル更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:振替単価更新処理追加 by宮本
'************************************************************************
    Dim apstrSQL            'SQL
    Dim aplngIdx            'ループカウンタ
    Dim apintRecCont        '更新レコード件数

	Dim aplngKamokuCd

    On Error Resume Next

    afWkUpdate = false

    'データベース接続
    call cfConnectDatabase

    for aplngIdx = 1 to aglngMeisaiCnt
        if Request("hidUpFlg_Row")(aplngIdx) = "1" then
        '変更行
            'SQL作成
            apstrSQL = "UPDATE WG_食材振替入力 SET"
            apstrSQL = apstrSQL & " 処理区分=1"
            apstrSQL = apstrSQL & ",振替数量=" & CCur(Request("txtFurikaeSuu")(aplngIdx))
            apstrSQL = apstrSQL & ",振替金額=" & CCur(Request("hidFurikaeKingaku")(aplngIdx))
            apstrSQL = apstrSQL & ",振替単価=" & CCur(Request("hidFurikaeTanka")(aplngIdx))
            apstrSQL = apstrSQL & ",本部最終仕入単価=" & CCur(Request("hidHonbuTanka")(aplngIdx))
            apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
            apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
            apstrSQL = apstrSQL & " AND 企業食材CD = '" & Request("hidSyokuzaiCd")(aplngIdx) & "'"
            apstrSQL = apstrSQL & " AND 納品日 = '" & Request("hidNouhinbi_Row")(aplngIdx) & "'"
            apstrSQL = apstrSQL & " AND 発注日 = '" & Request("hidHattyuubi_Row")(aplngIdx) & "'"
			apstrSQL = apstrSQL & " AND 管理番号 = " & aglngKanriNumber
			apstrSQL = apstrSQL & " AND 振替ID = '" & Request("hidID")(aplngIdx) & "'"
 
            '実行
            objConn.EXECUTE apstrSQL,apintRecCont
        elseif Request("hidUpFlg_Row")(aplngIdx) = "2" then
        '追加行
			'科目追加
			if aglngKamokuCd = "0" then
				'科目コード取得 ⇒ 新規振替確定：科目CDが未指定の場合は食材大分類の科目CDを使用
'Upd -S- Rev 13.6.19
'				apstrSQL = "SELECT M_大分類.科目CD FROM M_企業食材 "
				apstrSQL = "SELECT M_科目.科目CD FROM M_企業食材 "
'Upd -E- Rev 13.6.19
				apstrSQL = apstrSQL & "  INNER JOIN M_大分類 "
				apstrSQL = apstrSQL & "   ON M_企業食材.企業CD = M_大分類.企業CD "
				apstrSQL = apstrSQL & "   AND M_企業食材.大分類CD = M_大分類.大分類CD "
'Add -S- Rev 13.6.19
    			'M_科目変換設定_優先順1join
	    		apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
		    	apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
			    apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.店舗CD = " &	aglngMotoTenpoCd
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順1.部門CD = " &	aglngMotoBumonCd
    			apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
	    		apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
	    		apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
	    		'M_科目変換設定_優先順2join
	    		apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.店舗CD = " &	aglngMotoTenpoCd
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.部門CD = " &	aglngMotoBumonCd
	    		apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
	    		apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
	    		apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
	    		'M_科目変換設定_優先順3join
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順3.部門CD = " &	aglngMotoBumonCd
	    		apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
    			apstrSQL = apstrSQL & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
	    		'M_科目変換設定_優先順4join
	    		apstrSQL = apstrSQL & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
	    		apstrSQL = apstrSQL & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
		    	apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
		    	apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.部門CD = " &	aglngMotoBumonCd
		    	apstrSQL = apstrSQL & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
	    		apstrSQL = apstrSQL & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
	    		'M_科目join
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
'Add -E- Rev 13.6.19
				apstrSQL = apstrSQL & "WHERE M_企業食材.企業CD = " & aglngKigyoCd & " "
				apstrSQL = apstrSQL & "AND M_企業食材.企業食材CD = '" & Request("hidSyokuzaiCd")(aplngIdx) & "' "

				select case cfGetSearchData(apstrSQL,aplngKamokuCd,false)
				case SQL_DATA_NONE
					exit function
				case SQL_NG
				'エラー
					Call csOutputLogTxt(err.number, "afWkUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
					asErrorHTML(99)
					exit function
				end select
			else
				aplngKamokuCd = aglngKamokuCd
			end if  

            'SQL作成
            apstrSQL = "INSERT INTO WG_食材振替入力("
            apstrSQL = apstrSQL & " SESSIONID,作成日時,処理区分,振替日,納品日,発注日"
            apstrSQL = apstrSQL & ",企業食材CD,企業食材名称,単位名称"
            apstrSQL = apstrSQL & ",振替数量,振替金額,振替単価,本部最終仕入単価"
            apstrSQL = apstrSQL & ",科目CD"
			apstrSQL = apstrSQL & ", 管理番号 "
			apstrSQL = apstrSQL & ", 振替ID "
            apstrSQL = apstrSQL & " )VALUES("
            apstrSQL = apstrSQL & " '" & agstrSessionID & "','" & agstrSysDate & "',2"
            apstrSQL = apstrSQL & ",'" & agstrFurikaebi & "'"
            apstrSQL = apstrSQL & ",'',''"
            apstrSQL = apstrSQL & ",'" & Request("hidSyokuzaiCd")(aplngIdx) & "'"
            apstrSQL = apstrSQL & ",'" & Request("hidSyokuzaiNm")(aplngIdx) & "'"
            apstrSQL = apstrSQL & ",'" & Request("hidTanni")(aplngIdx) & "'"
            apstrSQL = apstrSQL & "," & CCur(Request("txtFurikaeSuu")(aplngIdx))
            apstrSQL = apstrSQL & "," & CCur(Request("hidFurikaeKingaku")(aplngIdx))
            apstrSQL = apstrSQL & "," & CCur(Request("hidFurikaeTanka")(aplngIdx))
            apstrSQL = apstrSQL & "," & CCur(Request("hidHonbuTanka")(aplngIdx))
            apstrSQL = apstrSQL & "," & aplngKamokuCd
			apstrSQL = apstrSQL & "," & aglngKanriNumber
			apstrSQL = apstrSQL & "," & Request("hidID")(aplngIdx)
            apstrSQL = apstrSQL & " )"
            '実行
            objConn.EXECUTE apstrSQL,apintRecCont
        end if
        'エラー
        if err<>0 then
			Call csOutputLogTxt(err.number, "afWkUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
            call asErrorHTML(99)
            exit function
        end if
    next

    'データベース接続解除
    call cfCloseDatabase

    afWkUpdate = true

end function

function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'*            : 2005/12/19 Rev 5.12.21 ﾋﾟｯｷﾝｸﾞ日追加対応 by 安倍
'*            :                        M_在庫ｺﾝﾄﾛｰﾙに登録がない場合にG_在庫Fへの操作を行わないように変更 by 安倍
'*            : 2008/08/22 Rev 8.8.22 本部振替未確定一覧から遷移した場合にピッキング日が正しく設定されない場合がある
'*            :                       不具合に対応 by 安倍
'*            : 2008/12/09 Rev 8.12.09 G_在庫FがINSERTされる場合のバグ対応 by大庭
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:振替Ｆに振替単価更新処理追加 by宮本
'*            : 2013/06/19 Rev 13.6.19 マスタ単価取得方法変更(アイビー) by福岡
'*            : 2013/11/14 Rev 13.11.14 M_在庫ｺﾝﾄﾛｰﾙの『単価計算区分2』が"1"の場合、
'*            :                         在庫の最終仕入単価は店舗単位で管理する(アイビー) by福岡
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文
    Dim apstrErrDescription     'エラー情報

    afUpdate=false

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    'DB接続
    call cfConnectDatabase

	Dim xIdx
    Dim apintDataCnt				'データ件数
    Dim apstrDataTbl()				'データ
    Dim apintTempDataCnt			'データ件数
    Dim apstrTempDataTbl()			'データ

	Dim strDefaultNengetsu			'既定年月
	Dim MnyMaeFurikaeSuu            '変更前振替数量
	Dim MnyMaeFurikaeKingaku        '変更前振替金額
    Dim MnyFurikaeSuu_Sa			'振替数量
    Dim MnyFurikaeKingaku_Sa		'振替金額

	Dim lngWork                     'ワーク
	Dim strNengetsu                 '年月
	Dim strSaishinTanaoroshibi      '最新棚卸日
	Dim strTaisyouTsuki_Saishin     '処理対象月最新棚卸日
	Dim strFurikaeGetsudo           '振替月度
	Dim intTsukiKbn                 '月区分 (0:当月,1:翌月)
	Dim strGetsudoHanni_From        '月度範囲(From)
	Dim strGetsudoHanni_To          '月度範囲(To)
'' add-sta 2005/12/19 by Abe
	Dim apstrPickingDate				' ﾋﾟｯｷﾝｸﾞ日
'' add-end 2005/12/19 by Abe

'Add -S- Rev 13.6.19
    Dim xKKZKeijoKbn                ' 経費科目在庫計上区分
	Dim xKeihiKbn                   ' 経費区分
	Dim xFuriCnt                    ' 登録済G_振替F件数
'Add -E- Rev 13.6.19

'Add -S- Rev Rev 13.11.14
	Dim xTsukiNm                    ' 月名称 (0:当月,1:翌月)
    Dim xMaxTankaCnt			    ' MAX(当月/翌月)最終仕入単価・本部最終仕入単価 件数
    Dim xMaxTankaTbl()			    ' MAX(当月/翌月)最終仕入単価・本部最終仕入単価 データ
'Add -E- Rev Rev 13.11.14

'    On Error goto Error_RollBack:

'Add -S- Rev 13.6.19
    ' 他画面からの登録チェック
   
	apstrSQL = "SELECT COUNT(*) "
    apstrSQL = apstrSQL & "FROM G_振替F "
    apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
    apstrSQL = apstrSQL & "AND 振替元店舗CD = " & aglngMotoTenpoCd & " "
    apstrSQL = apstrSQL & "AND 振替元部門CD = " & aglngMotoBumonCd & " "
   	apstrSQL = apstrSQL & "AND 振替先店舗CD = " & aglngSakiTenpoCd & " "
   	apstrSQL = apstrSQL & "AND 振替先部門CD = " & aglngSakiBumonCd & " "
   	apstrSQL = apstrSQL & "AND 振替日 = '" & agstrFurikaebi & "' "
   	apstrSQL = apstrSQL & "AND 管理番号 = " & aglngKanriNumber & " "
   	apstrSQL = apstrSQL & "AND 更新日付 >= '" & agstrSysDate & "' "
    select case cfGetSearchData(apstrSQL, xFuriCnt, false)
    case SQL_NG
      'エラー
        Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		call asErrorHTML(99)
		exit function
	end select
                
    ' 登録済データが存在する場合
    If xFuriCnt > 0 Then
		call asErrorHTML(4)
	    exit function
	End If
'Add -E- Rev 13.6.19

	'トランザクション
	objConn.BeginTrans

	IF ISNULL(agstrShimeNengetsu) OR agstrShimeNengetsu = "" then
	    '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
		call csGetGetudo(DateAdd("m",-1,date()),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	ELSE
	    '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
'' mod-sta 2008/12/09 by oba
		'call csGetGetudo(DateAdd("m",1,agstrShimeNengetsu & "/01"),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
		strDefaultNengetsu = LEFT(DateAdd("m",1,agstrShimeNengetsu & "/01"),7)
'' mod-end 2008/12/09 by oba		
	end if

' Add -S- Rev 13.6.19
    ' 経費科目在庫計上区分を取得する
    If cfGetKKZKeijoKbn(aglngKigyoCd, xKKZKeijoKbn) = False Then
        Call asErrorHTML(99)
        Exit Function
    End If
' Add -E- Rev 13.6.19

' Add -S- Rev 13.11.14
    ' 単価計算区分2を取得する
    If afGetTankeKKbn2() = False Then
        Call asErrorHTML(99)
        Exit Function
    End If
' Add -E- Rev 13.11.14

    '◆ワーク抽出
    apstrSQL = "SELECT 企業食材CD,納品日,発注日,発注数量,振替数量,振替金額, "
    apstrSQL = apstrSQL & "振替単価,伝票発行区分,本部最終仕入単価, "
    apstrSQL = apstrSQL & "科目CD "
	apstrSQL = apstrSQL & ",振替ID "
	apstrSQL = apstrSQL & ",振替日 "
    apstrSQL = apstrSQL & "FROM WG_食材振替入力 "
    apstrSQL = apstrSQL & "WHERE SESSIONID = '" & agstrSessionID & "' "
    apstrSQL = apstrSQL & "AND 作成日時 = '" & agstrSysDate & "' "
    apstrSQL = apstrSQL & "AND 処理区分 <> 0 "

    select case cfMkArraySearchData(apstrSQL,apintDataCnt,apstrDataTbl,false)
    case SQL_DATA_NONE
    '更新対象データ無し
        call asErrorHTML(5)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

	'件数分繰り返す
	for xIdx=0 to ubound(apstrDataTbl,2)

		'振替月度の設定
		call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strFurikaeGetsudo)

'' add-sta 2005/12/19 by Abe
		If Trim(CStr(apstrDataTbl(11, xIdx))) = "" Or IsNull(apstrDataTbl(11, xIdx)) Then
			' ワークテーブルの振替日に日付が設定されていない場合は画面から取得している振替日から計算
			apstrPickingDate = afGetPickingDate(apstrDataTbl(0,xIdx), agstrFurikaebi)
		Else
			' ﾋﾟｯｷﾝｸﾞ日を計算取得
			apstrPickingDate = afGetPickingDate(apstrDataTbl(0,xIdx), apstrDataTbl(11,xIdx))
		End If

		If apstrPickingDate = "xxxxxxxxxx" Then
			' エラー発生時
			Exit Function
		End If
'' add-end 2005/12/19 by Abe

        ' 指定科目の経費区分を取得する
        If cfGetKeihiKbn(aglngKigyoCd, apstrDataTbl(9,xIdx), xKeihiKbn) = False Then Exit Function

		'◆振替ファイル存在チェック
		apstrSQL = "SELECT COUNT(*),ISNULL(SUM(振替数量),0),ISNULL(SUM(振替金額),0) "
		apstrSQL = apstrSQL & "FROM G_振替F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 振替元店舗CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 振替元部門CD = " & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 振替先店舗CD = " & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND 振替先部門CD = " & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND 科目CD = " & apstrDataTbl(9,xIdx) & " "
		apstrSQL = apstrSQL & "AND 振替日 = '" & agstrFurikaebi & "' "
		apstrSQL = apstrSQL & "AND 納品日 = '" & apstrDataTbl(1,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 発注日 = '" & apstrDataTbl(2,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 管理番号 = " & aglngKanriNumber
		apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(10,xIdx)

		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		lngWork = apstrTempDataTbl(0,0)	'レコード件数
		MnyMaeFurikaeSuu = apstrTempDataTbl(1,0)	'振替数量
		MnyMaeFurikaeKingaku = apstrTempDataTbl(2,0)	'振替金額

		'◆重複チェック(GGF010から遷移)
		IF (lngWork > 0) AND (agstrProcID = "GGF010") then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    call asErrorHTML(4)
		    exit function
		END if

		'◆振替ファイル更新
		IF lngWork = 0 then	'振替ファイル未存在

			apstrSQL = ""

			' 振替数量が0以外もしくは、振替入力未確定一覧から推移した場合
			IF apstrDataTbl(4,xIdx) <> 0 Or agstrProcID = "GGF010" then	
''		    IF apstrDataTbl(4,xIdx) <> 0 then	'振替数量が0以外の時
				apstrSQL = "INSERT INTO G_振替F(企業CD,振替元店舗CD,振替元部門CD,振替先店舗CD, "
				apstrSQL = apstrSQL & "振替先部門CD,振替日,納品日,振替区分,企業食材CD, "
				apstrSQL = apstrSQL & "確定日時,伝票発行区分,発注日,発注数量,振替数量, "
				apstrSQL = apstrSQL & "振替金額,振替単価,ﾕｰｻﾞID,更新日付, "
				apstrSQL = apstrSQL & "科目CD "
				apstrSQL = apstrSQL & ", 管理番号 "
'' add-sta 2005/12/19 by Abe
				apstrSQL = apstrSQL & ", ﾋﾟｯｷﾝｸﾞ日 "
'' add-end 2005/12/19 by Abe
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ", "
				apstrSQL = apstrSQL & aglngMotoBumonCd & "," & aglngSakiTenpoCd & ", "
				apstrSQL = apstrSQL & aglngSakiBumonCd & ",'" & agstrFurikaebi & "', "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(1,xIdx) & "'," & aglngFurikaeKbn & ", "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(0,xIdx) & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ",'" & apstrDataTbl(2,xIdx) & "', "
				apstrSQL = apstrSQL & apstrDataTbl(3,xIdx) & "," & apstrDataTbl(4,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(6,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(9,xIdx)
				apstrSQL = apstrSQL & "," & aglngKanriNumber
'' add-sta 2005/12/19 by Abe
				apstrSQL = apstrSQL & ",'" & apstrPickingDate & "' "
'' add-end 2005/12/19 by Abe
				apstrSQL = apstrSQL & ") "
			END if
		ELSE					'振替ファイル存在
			apstrSQL = "UPDATE G_振替F "
		    apstrSQL = apstrSQL & "SET 振替数量 =" & apstrDataTbl(4,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替金額 =" & apstrDataTbl(5,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替単価 =" & apstrDataTbl(6,xIdx) & ", "
		    apstrSQL = apstrSQL & "ﾕｰｻﾞID ='" & Session("LogonID") & "', "
		    apstrSQL = apstrSQL & "更新日付 ='" & agstrSysDate & "' "
'' add-sta 2005/12/20 by Abe
			apstrSQL = apstrSQL & ",ﾋﾟｯｷﾝｸﾞ日 = '" & apstrPickingDate & "' "
'' add-end 2005/12/20 by Abe
		    apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		    apstrSQL = apstrSQL & "AND 振替元店舗CD =" & aglngMotoTenpoCd & " "
		    apstrSQL = apstrSQL & "AND 振替元部門CD =" & aglngMotoBumonCd & " "
		    apstrSQL = apstrSQL & "AND 振替先店舗CD =" & aglngSakiTenpoCd & " "
		    apstrSQL = apstrSQL & "AND 振替先部門CD =" & aglngSakiBumonCd & " "
		    apstrSQL = apstrSQL & "AND 科目CD =" & apstrDataTbl(9,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 振替日 ='" & agstrFurikaebi & "' "
		    apstrSQL = apstrSQL & "AND 納品日 ='" & apstrDataTbl(1,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND 発注日 ='" & apstrDataTbl(2,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & "AND 管理番号 = " & aglngKanriNumber
			apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(10,xIdx)
		END if

		'実行
		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end if

		'◆差分計算
		MnyFurikaeSuu_Sa = cdbl(apstrDataTbl(4,xIdx)) - cdbl(MnyMaeFurikaeSuu)
		MnyFurikaeKingaku_Sa = cdbl(apstrDataTbl(5,xIdx)) - cdbl(MnyMaeFurikaeKingaku)


	'振替先 *******************************************************************
		'最新棚卸日の取得
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""		'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    call asErrorHTML(99)
		    exit function
		end select

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
		    strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)
		end if

		'◆在庫ファイル存在チェック
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			'初期化
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    vcrErrDescription = strNengetsu
            agstrErrMsg = Left(vcrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(vcrErrDescription.value,2) & "月度"
            call asErrorHTML(3)
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if


		apstrSQL = ""
		'◆在庫ファイル更新
		IF ISNULL(lngWork) or lngWork = "" then		'在庫未存在
		    IF apstrDataTbl(4,xIdx) <> 0 then
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動入庫数,当月移動入庫金額, "
'Upd -S- Rev 13.6.19
'				apstrSQL = apstrSQL & "当月移動出庫数,当月移動出庫金額,当月末最終仕入単価, "
				apstrSQL = apstrSQL & "当月移動出庫数,当月移動出庫金額,当月末最終仕入日,当月末最終仕入単価, "
'Upd -E- Rev 13.6.19
				apstrSQL = apstrSQL & "当月末本部最終仕入単価,翌月本部移動入庫数, "
				apstrSQL = apstrSQL & "翌月本部移動入庫金額,翌月移動入庫数,翌月移動入庫金額, "
'Upd -S- Rev 13.6.19
'				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,翌月末最終仕入単価, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,翌月末最終仕入日,翌月末最終仕入単価, "
'Upd -E- Rev 13.6.19
				apstrSQL = apstrSQL & "翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngSakiTenpoCd & ","
				apstrSQL = apstrSQL & aglngSakiBumonCd & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "'," & apstrDataTbl(4,xIdx) & ","
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(6,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
'Add -S- Rev 13.6.19
                If CInt(intTsukiKbn) = 0 Then
				    apstrSQL = apstrSQL & " '" & agstrFurikaebi & "', "
                Else
				    apstrSQL = apstrSQL & " NULL, "
                End If
'Add -E- Rev 13.6.19
				apstrSQL = apstrSQL & apstrDataTbl(6,xIdx) & "," & apstrDataTbl(8,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
'Add -S- Rev 13.6.19
                If CInt(intTsukiKbn) = 1 Then
				    apstrSQL = apstrSQL & " '" & agstrFurikaebi & "', "
                Else
				    apstrSQL = apstrSQL & " NULL, "
                End If
'Add -E- Rev 13.6.19
				apstrSQL = apstrSQL & apstrDataTbl(6,xIdx) & "," & apstrDataTbl(8,xIdx) & ","
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "')"
		    END if
		ELSE			'在庫存在
			apstrSQL = "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "SET 現在庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫数 END, "
			apstrSQL = apstrSQL & "現在庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫金額 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動入庫数 END, "
			apstrSQL = apstrSQL & "当月移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫数 END, "
			apstrSQL = apstrSQL & "当月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫金額 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 1 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 0 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫数 END, "
			apstrSQL = apstrSQL & "翌月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫金額 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫金額 END, "
'Add -S- Rev 13.6.19
            If CInt(intTsukiKbn) = 0 Then
    			apstrSQL = apstrSQL & "当月末最終仕入日 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(当月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       ELSE 当月末最終仕入日 END, "
    			apstrSQL = apstrSQL & "当月末最終仕入単価 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(当月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN " & apstrDataTbl(6,xIdx)
			    apstrSQL = apstrSQL & "       ELSE 当月末最終仕入単価 END, "
    			apstrSQL = apstrSQL & "当月末本部最終仕入単価 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(当月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN " & apstrDataTbl(8,xIdx)
			    apstrSQL = apstrSQL & "       ELSE 当月末本部最終仕入単価 END, "
            Else
    			apstrSQL = apstrSQL & "翌月末最終仕入日 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(翌月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       ELSE 翌月末最終仕入日 END, "
    			apstrSQL = apstrSQL & "翌月末最終仕入単価 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(翌月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN " & apstrDataTbl(6,xIdx)
			    apstrSQL = apstrSQL & "       ELSE 翌月末最終仕入単価 END, "
    			apstrSQL = apstrSQL & "翌月末本部最終仕入単価 = "
	    		apstrSQL = apstrSQL & "  CASE WHEN IsNull(翌月末最終仕入日, '0000/00/00') < '" & agstrFurikaebi & "' "
			    apstrSQL = apstrSQL & "       THEN " & apstrDataTbl(8,xIdx)
			    apstrSQL = apstrSQL & "       ELSE 翌月末本部最終仕入単価 END, "
            End If
'Add -S- Rev 13.6.19
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "AND 店舗CD = " & aglngSakiTenpoCd & " "
			apstrSQL = apstrSQL & "AND 部門CD = " & aglngSakiBumonCd & " "
			apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		END if

'' chg-sta 2005/12/19 by Abe
		' M_在庫ｺﾝﾄﾛｰﾙに該当データがあった場合のみ処理実行
		If agstrShimeNengetsu <> "" Or Not IsNull(agstrShimeNengetsu) Then
'Add -S- Rev 13.6.19
            ' 経費科目在庫計上区分 = 0(計上しない)、かつ科目の経費区分 = 1(経費科目)の場合、在庫更新を行わない
            If Not(CInt(xKKZKeijoKbn) = 0 And CInt(xKeihiKbn) = 1) Then
'Add -E- Rev 13.6.19
    			If apstrSQL <> "" Then
	    			objConn.EXECUTE apstrSQL
		    	End If
'Add -S- Rev 13.6.19
            End If
'Add -E- Rev 13.6.19

			If err <> 0 Then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
''		'実行
''		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
''		'エラー
''		if err<>0 then
''			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
''		    call asErrorHTML(99)
''		    exit function
''		end if
'' chg-end 2005/12/19 by Abe

'Add -S- Rev 13.11.14
        ' M_在庫ｺﾝﾄﾛｰﾙの『単価計算区分2』が"1"の場合
        If CInt(agintTankaKKbn2) = 1 Then
 
            ' 当月・翌月の判断
            If CInt(intTsukiKbn) = 0 Then
                xTsukiNm = "当月"
            Else
                xTsukiNm = "翌月"
            End If 
 
            ' G_在庫Fより、店舗内MAX(当月/翌月)最終仕入単価・本部最終仕入単価を取得
 			apstrSQL = ""
			apstrSQL = apstrSQL & "SELECT " & xTsukiNm &    "末最終仕入日 "
			apstrSQL = apstrSQL & "     , " & xTsukiNm &    "末最終仕入単価 "
			apstrSQL = apstrSQL & "     , " & xTsukiNm &    "末本部最終仕入単価 "
			apstrSQL = apstrSQL & " FROM G_在庫F "
			apstrSQL = apstrSQL & "WHERE 企業CD     = "     & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "  AND 店舗CD     = "     & aglngSakiTenpoCd & " "
			apstrSQL = apstrSQL & "  AND 企業食材CD = '"    & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & "  AND " & xTsukiNm &    "末最終仕入日 = ("
			apstrSQL = apstrSQL & "                                         SELECT MAX(" & xTsukiNm &    "末最終仕入日) "
			apstrSQL = apstrSQL & "                                           FROM G_在庫F "
			apstrSQL = apstrSQL & "                                          WHERE 企業CD     = "     & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "                                            AND 店舗CD     = "     & aglngSakiTenpoCd & " "
			apstrSQL = apstrSQL & "                                            AND 企業食材CD = '"    & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & "  ) "

    		Select Case cfMkArraySearchData(apstrSQL, xMaxTankaCnt, xMaxTankaTbl, False)
		    Case SQL_NG
		    'エラー
			    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			    Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		        Call asErrorHTML(99)
		        Exit function
		    End select
		    
		    If xMaxTankaCnt <> 0 Then
                ' 取得した店舗内MAX(当月/翌月)最終仕入単価・本部最終仕入単価を、店舗配下の部門へ更新
 			    apstrSQL = ""
			    apstrSQL = apstrSQL & "UPDATE G_在庫F "
			    apstrSQL = apstrSQL & "   SET " & xTsukiNm &    "末最終仕入日       = '"    & xMaxTankaTbl(0, 0)    & "' "
			    apstrSQL = apstrSQL & "     , " & xTsukiNm &    "末最終仕入単価     = "     & xMaxTankaTbl(1, 0)
			    apstrSQL = apstrSQL & "     , " & xTsukiNm &    "末本部最終仕入単価 = "     & xMaxTankaTbl(2, 0)
			    apstrSQL = apstrSQL & "     , ﾕｰｻﾞID                                = '" & Session("LogonID") & "' "
			    apstrSQL = apstrSQL & "     , 更新日付                              = '" & agstrSysDate & "' "
			    apstrSQL = apstrSQL & "WHERE 企業CD     = "     & aglngKigyoCd & " "
			    apstrSQL = apstrSQL & "  AND 店舗CD     = "     & aglngSakiTenpoCd & " "
			    apstrSQL = apstrSQL & "  AND 企業食材CD = '"    & apstrDataTbl(0,xIdx) & "' "
	    	    objConn.EXECUTE apstrSQL
			    If err <> 0 Then
				    objConn.RollbackTrans
				    Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
				    Call asErrorHTML(99)
				    Exit Function
			    End If
		    End If
      End If
'Add -E- Rev 13.11.14

'Add -S- Rev 13.6.19
' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
' ■    自動生産処理

        ' 経費科目在庫計上区分 = 0(計上しない)、かつ科目の経費区分 = 1(経費科目)の場合、自動生産を行わない
        If Not(CInt(xKKZKeijoKbn) = 0 And CInt(xKeihiKbn) = 1) Then
    		If afJidouSeisan(apstrDataTbl(0,xIdx), strTaisyouTsuki_Saishin, apstrDataTbl(4,xIdx), strNengetsu, strFurikaeGetsudo, intTsukiKbn, apstrDataTbl(9,xIdx), xKKZKeijoKbn) = False Then
	    		objConn.RollbackTrans
		    	Call asErrorHTML(99)
			    Exit Function
		    End If
        End If

' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'Add -E- Rev 13.6.19

	'振替元 *******************************************************************
		'最新棚卸日の取得
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)	
		end if

		'◆在庫ファイル存在チェック
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			'初期化
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end select

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

 		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    vcrErrDescription = strNengetsu
            agstrErrMsg = Left(vcrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(vcrErrDescription.value,2) & "月度"
            call asErrorHTML(3)
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if

		apstrSQL = ""
		'◆在庫ファイル更新
		IF ISNULL(lngWork) or lngWork = "" then		'在庫未存在
		    IF apstrDataTbl(4,xIdx) <> 0 then
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動出庫数,当月移動出庫金額, "
				apstrSQL = apstrSQL & "当月末最終仕入単価,当月末本部最終仕入単価, "
				apstrSQL = apstrSQL & "翌月本部移動入庫数,翌月本部移動入庫金額, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,翌月末最終仕入単価, "
				apstrSQL = apstrSQL & "翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ","
				apstrSQL = apstrSQL & aglngMotoBumonCd & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',- " & apstrDataTbl(4,xIdx) & ","
				apstrSQL = apstrSQL & "- " & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(6,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(6,xIdx) & "," & apstrDataTbl(8,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN - " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(4,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(6,xIdx) & "," & apstrDataTbl(8,xIdx) & ","
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "')"
		    END if
		ELSE			'在庫存在
			apstrSQL = "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "SET 現在庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫数 END, "
			apstrSQL = apstrSQL & "現在庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫金額 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫数 END, "
			apstrSQL = apstrSQL & "当月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫金額 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫数 END, "
			apstrSQL = apstrSQL & "翌月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & aglngFurikaePtn & "<> 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫金額 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫数 - " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫金額 - " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "AND 店舗CD = " & aglngMotoTenpoCd & " "
			apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
			apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		END if

'' chg-sta 2005/12/19 by Abe
		' M_在庫ｺﾝﾄﾛｰﾙに該当データがあった場合のみ処理実行
		If agstrShimeNengetsu <> "" Or Not IsNull(agstrShimeNengetsu) Then
'Add -S- Rev 13.6.19
            ' 経費科目在庫計上区分 = 0(計上しない)、かつ科目の経費区分 = 1(経費科目)の場合、在庫更新を行わない
            If Not(CInt(xKKZKeijoKbn) = 0 And CInt(xKeihiKbn) = 1) Then
'Add -E- Rev 13.6.19
    			If apstrSQL <> "" Then
	    			objConn.EXECUTE apstrSQL
		    	End If
'Add -S- Rev 13.6.19
            End If
'Add -E- Rev 13.6.19

			If err <> 0 Then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
''		'実行
''		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
''		'エラー
''		if err<>0 then
''			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
''		    call asErrorHTML(99)
''		    exit function
''		end if
'' chg-end 2005/12/19 by Abe
        
		'◆入荷予定ファイル更新
		apstrSQL = "UPDATE G_入荷予定F "
		apstrSQL = apstrSQL & "SET 振替ID = G_振替F.ID, "
		apstrSQL = apstrSQL & "振替確定ﾌﾗｸﾞ = 1, "
		apstrSQL = apstrSQL & "振替確定日時 = G_振替F.確定日時, "
		apstrSQL = apstrSQL & "出荷数量 =" & apstrDataTbl(4,xIdx) & ", "
		apstrSQL = apstrSQL & "出荷金額 =" & apstrDataTbl(5,xIdx) & ", "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "

		apstrSQL = apstrSQL & "FROM G_入荷予定F INNER JOIN G_振替F "
		apstrSQL = apstrSQL & "ON G_入荷予定F.企業CD = G_振替F.企業CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = G_振替F.科目CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = G_振替F.納品日 "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
		apstrSQL = apstrSQL & "WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = " & aglngSakiTenpoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = " & aglngSakiBumonCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & aglngKamokuCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = '" & apstrDataTbl(1,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.発注日 = '" & apstrDataTbl(2,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "

		'実行
		objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		    call asErrorHTML(99)
		    exit function
		end if
	next

	objConn.CommitTrans		'コミット

    afUpdate = true

	exit function

'エラー時処理
Error_RollBack:

	objConn.RollbackTrans	'ロールバック
	call asErrorHTML(99)

end function

'Apd -S- Rev 13.6.19
Function afJidouSeisan(	ByVal vKigyoSyokuzaiCd, ByVal vMaxTanaDate,		ByVal vFurikaesu,	_
						ByVal vZaikoNengetsu,	ByVal vFurikaeGetsudo,	ByVal vTsukiKbn,	_
						ByVal vKamokuCd,        ByVal vKKZKeijoKbn)
'************************************************************************
'*  関数名　　: Function afJidouSeisan() 
'*  版数　　　: 001
'*  機能概要　: 自動生産処理
'*  引数　　　: vKigyoSyokuzaiCd ：企業食材CD
'*  　　　　　: vMaxTanaDate     ：最大棚卸日
'*  　　　　　: vFurikaesu       ：振替数量
'*  　　　　　: vZaikoNengetsu   ：G_在庫F登録年月
'*  　　　　　: vTsukiKbn        ：0:当月 / 1:翌月
'*  　　　　　: vKamokuCd        ：科目CD
'*  　　　　　: vKKZKeijoKbn     ：経費科目在庫計上区分
'*  戻り値　　: 正常 ： True / 異常 ： Flse
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim	xIdx
	Dim xSql				' SQL文字列
	Dim xSqlJoinOn			' SQL文字列(JOIN ON)
	Dim xSqlWhereMain		' SQL文字列(WHERE)MAIN
	Dim xSqlWhereSub		' SQL文字列(WHERE)SUB
	Dim xSqlInto			' SQL文字列 INTO
	Dim xSqlSelect			' SQL文字列 SELECT
	
	Dim xFlgExecJidouSeisan	' 自動生産実行フラグ

	Dim xTmp				' Dummy引数
	Dim xTargetMonth		' 処理対象月(当月/翌月)
	Dim	xResult				' 関数返却値

	Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
	Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
	Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
	Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
	Dim	xJidouDataIn()		' 自動生産データ(入庫)
	Dim	xJidouCntIn			' 自動生産件数  (入庫)
	Dim	xJidouDataOut()		' 自動生産データ(出庫)
	Dim	xJidouCntOut		' 自動生産件数  (出庫)

	Dim xKeyCd				' 存在チェック用CD
	Dim xMotoTenpoKbn		' 振替元店舗区分

	On Error Resume Next

	afJidouSeisan = False

	' G_在庫Fの登録・更新時に使用する対象月
	If vTsukiKbn = 0 Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If
	' JIDOU 【G_自動生産F_振替】のJOIN
	xSqlJoinOn = ""
	xSqlJoinOn = xSqlJoinOn & "      MAIN.企業CD     = JIDOU.企業CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.店舗CD     = JIDOU.振替元店舗CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.部門CD     = JIDOU.振替元部門CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  

	' WHERE【G_自動生産F_振替】の基本条件
	xSqlWhereMain = xSqlWhereMain & "      JIDOU.企業CD           = "	& aglngKigyoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.振替元店舗CD     = "	& aglngMotoTenpoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.振替元部門CD     = "	& aglngMotoBumonCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.振替先店舗CD     = "	& aglngSakiTenpoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.振替先部門CD     = "	& aglngSakiBumonCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.振替日           = '"	& agstrFurikaebi & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.科目CD           = "	& vKamokuCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.管理番号         = '"	& aglngKanriNumber & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.半製品企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
	
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	' ■  前回振替時の自動生産データを消し込み
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

	' ■ G_生産入庫Fの消し込み
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分 = 1 "	'1(入庫)

	If cfUpdateSeisanNyuukoF(G_CON_EXEC_HURI, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function

	' ■ G_出庫Fの消し込み
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分  = 2 "	'2(出庫)
'	xSqlWhereSub = xSqlWhereSub & " AND MAIN.出庫区分 = 2 "	'2(生産出庫)

	If cfUpdateSyukkoF(G_CON_EXEC_HURI, "-", agstrSysDate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
	
	' ■ G_在庫Fの消し込み

	'------------------------------
	'入出庫区分： 1(入庫) 
	'------------------------------
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分 = 1 "	'1(入庫)
	
	If cfUpdateZaikoF(G_CON_EXEC_HURI, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
					aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vTsukiKbn) = False Then Exit Function

	'------------------------------
	'入出庫区分： 2(出庫) 
	'------------------------------
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分       = 2 "	'2(出庫)
	
	If cfUpdateZaikoF(G_CON_EXEC_HURI, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
					aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vTsukiKbn) = False Then Exit Function
	
	' ■ G_自動生産F_振替の削除
	If cfDeleteJidouSeisanF(G_CON_EXEC_HURI, xSqlWhereMain) = False Then Exit Function

	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	' ■  自動生産処理を実行
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    ' 自動生産の実行要否チェック
    If cfChkExecJidouSeisan(aglngKigyoCd, aglngMotoTenpoCd, vKigyoSyokuzaiCd, xFlgExecJidouSeisan) = False Then Exit Function
    
	' 自動生産対象ではないので処理を抜ける
	If xFlgExecJidouSeisan = False Then
		afJidouSeisan = True
		Exit Function
	End If

	' ■ ≪振替対象食材≫のレシピ展開処理を実行
	If cfEsecExpandRecipe(1, agstrSysDate, aglngKigyoCd, aglngMotoTenpoCd, 0, vKigyoSyokuzaiCd) = False Then Exit Function

	' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
	If cfLockRecipe(G_CON_RECIPE_HANS, aglngKigyoCd, aglngMotoTenpoCd, vKigyoSyokuzaiCd, agstrFurikaebi) = False Then Exit Function

	' ■ ≪振替対象食材≫自身の自動生産入庫データをG_自動生産F_振替に登録
	xSqlInto = ""
	xSqlSelect = ""
	xSqlInto = xSqlInto & ", 振替元店舗CD " 
	xSqlSelect = xSqlSelect & ", "	& aglngMotoTenpoCd
	xSqlInto = xSqlInto & ", 振替元部門CD "
	xSqlSelect = xSqlSelect & ", "	& aglngMotoBumonCd
	xSqlInto = xSqlInto & ", 振替先店舗CD "
	xSqlSelect = xSqlSelect & ", "	& aglngSakiTenpoCd
	xSqlInto = xSqlInto & ", 振替先部門CD "
	xSqlSelect = xSqlSelect & ", "	& aglngSakiBumonCd
	xSqlInto = xSqlInto & ", 振替日 "
	xSqlSelect = xSqlSelect & ",'"	& agstrFurikaebi & "'"
	xSqlInto = xSqlInto & ", 科目CD "
	xSqlSelect = xSqlSelect & ", "	& vKamokuCd
	xSqlInto = xSqlInto & ", 管理番号 "
	xSqlSelect = xSqlSelect & ",'"	& aglngKanriNumber & "'"
	xSqlInto = xSqlInto & ", 半製品企業食材CD "
	xSqlSelect = xSqlSelect & ",'"	& vKigyoSyokuzaiCd & "'"

	If cfCreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, _
							agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
							vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, agstrFurikaebi, vKigyoSyokuzaiCd, "", 0, 0, 0, 0) = False Then Exit Function

	' ■ ≪振替対象食材≫の自動生産に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
	xRendoCntIn = 0

	If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, aglngKigyoCd, aglngMotoTenpoCd, _
					agstrFurikaebi , vKigyoSyokuzaiCd, xRendoCntIn, xRendoDataIn) = False Then Exit Function

	' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
	If xRendoCntIn > 0 Then
		For xIdx = 0 To Ubound(xRendoDataIn, 2)
			xKeyCd = ""
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"
		
			If cfChkJidouSeisanF(G_CON_EXEC_HURI, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then Exit Function

			' 存在チェックでデータがある場合、入庫数量、金額を加算する
			If xKeyCd <> "" Then
				If cfUpdateJidouSeisanF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub, _
										xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), vFurikaesu) = False Then Exit Function
			' 存在チェックでデータがない場合、データを新規登録する
			Else
				If cfCreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, _
										agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
										vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, agstrFurikaebi, _
										vKigyoSyokuzaiCd, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), _
										xRendoDataIn(G_CON_RECDATA_KAISOU, xIdx), xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdx), _
										xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
			End If
	
		Next
	End If
	' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△

	' ■ ≪振替対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
	' 　 ≪自動生産出庫食材≫の一覧として取得する
	xRendoCntOut = 0
'	If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, aglngKigyoCd, aglngMotoTenpoCd, _
'					agstrFurikaebi , vKigyoSyokuzaiCd, xRendoCntOut, xRendoDataOut) = False Then Exit Function
	If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_SYUKO_SYUK, aglngKigyoCd, aglngMotoTenpoCd, _
					agstrFurikaebi , vKigyoSyokuzaiCd, xRendoCntOut, xRendoDataOut) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽
	If xRendoCntOut > 0 Then
		For xIdx = 0 To Ubound(xRendoDataOut, 2)
			xKeyCd = ""
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"

			If cfChkJidouSeisanF(G_CON_EXEC_HURI, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then Exit Function

			' 存在チェックでデータがある場合、入庫数量、金額を加算する
			If xKeyCd <> "" Then				
				If cfUpdateJidouSeisanF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub, _
										xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), vFurikaesu) = False Then Exit Function
			' 存在チェックでデータがない場合、データを新規登録する
			Else

				' G_在庫Fの存在チェック
				xKeyCd = ""
				If cfChkTankaSetZaikoF(aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), vZaikoNengetsu, xKeyCd) = False Then Exit Function

				' 食材の場合
				If CInt(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
					If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
											agstrFurikaebi, vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vKigyoSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
				' 半製品の場合
				Else
					' 手動半製品、かつ在庫が存在する場合
					If (CInt(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
						If cfCreateJidouSeisanFFromZaiko(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
												vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vKigyoSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
					' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
					ElseIf CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CInt(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
						If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
												agstrFurikaebi, vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vKigyoSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function				
					Else

						If cfCreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, _
												agstrSysDate, xSqlInto, xSqlSelect, vFurikaeGetsudo, _
												vFurikaesu, aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, agstrFurikaebi, _
												vKigyoSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), _
												xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx), _
												xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdx)) = False Then

							Exit Function
						End If
					End If
				End If
			End If
	
		Next
	End If
	' △△△ 取得した≪自動生産出庫食材≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産入庫データを元にG_生産入庫Fを登録する

	' 自動生産入庫データの取得
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "		'1(入庫)
		
	xJidouCntIn = 0
	If cfSelectJidouSeisanF(G_CON_EXEC_HURI, xSqlWhereMain, xSqlWhereSub, xJidouDataIn, xJidouCntIn) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntIn > 0 Then
		For xIdx = 0 To Ubound(xJidouDataIn, 2)

			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

			' G_生産入庫Fの存在チェック
			xKeyCd = ""
			If cfChkSeisanNyuukoF(aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, agstrFurikaebi, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfUpdateSeisanNyuukoF(G_CON_EXEC_HURI, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfCreateSeisanNyuukoF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産出庫データを元にG_出庫Fを登録する

	' 自動生産出庫データの取得
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)

	xJidouCntOut = 0

	If cfSelectJidouSeisanF(G_CON_EXEC_HURI, xSqlWhereMain, xSqlWhereSub, xJidouDataOut, xJidouCntOut) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntOut > 0 Then
		For xIdx = 0 To Ubound(xJidouDataOut, 2)

			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD
		
			' G_出庫Fの存在チェック
			xKeyCd = ""
			If cfChkSyukkooF(aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, agstrFurikaebi, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfUpdateSyukkoF(G_CON_EXEC_HURI, "+", agstrSysDate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfCreateSyukkoF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

	' ○入庫

	' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntIn > 0 Then
		For xIdx = 0 To Ubound(xJidouDataIn, 2)

			'------------------------------
			'入出庫区分： 1(入庫) 
			'------------------------------
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfChkZaikoF(aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfUpdateZaikoF(G_CON_EXEC_HURI, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vTsukiKbn) = False Then Exit Function

			' データが無い場合は登録を行う
			Else
				If cfCreateZaikoF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub, vZaikoNengetsu, vTsukiKbn, G_CON_INOUT_NYUK) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

	' ○出庫

	' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntOut > 0 Then
		For xIdx = 0 To Ubound(xJidouDataOut, 2)

			'------------------------------
			'入出庫区分： 2(出庫) 
			'------------------------------
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
			xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfChkZaikoF(aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfUpdateZaikoF(G_CON_EXEC_HURI, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						aglngKigyoCd, aglngMotoTenpoCd, aglngMotoBumonCd, vTsukiKbn) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfCreateZaikoF(G_CON_EXEC_HURI, agstrSysDate, xSqlWhereMain, xSqlWhereSub, vZaikoNengetsu, vTsukiKbn, G_CON_INOUT_SYUK) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

	afJidouSeisan = True
  
End Function
'Apd -E- Rev 13.6.19

Function afGetPickingDate(apstrKigyoSyokuzaiCd, apstrNouhinbi)
'************************************************************************
'*  関数名　　: function afGetPickingDate()
'*  版数　　　: 001
'*  機能概要　: ﾋﾟｯｷﾝｸﾞ日を返す
'*  引数　　　: 企業食材CD, 納品日
'*  戻り値　　: 正常時: ﾋﾟｯｷﾝｸﾞ日
'*            : 異常時: xxxxxxxxxx (固定)
'*  備考　　　: 
'*  更新履歴　: 2005/12/19 Rev 5.12.21 新規作成 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
	Dim	xSql
	Dim xJoinSql
	Dim	xTikuCd
	Dim	xPickingDay
	Dim	xResult

	' 基本はﾋﾟｯｷﾝｸﾞ日は納品日と同日
	afGetPickingDate = apstrNouhinbi

	' Join用のクエリ部分を作成
	xJoinSql = "select * from M_企業食材 "
	xJoinSql = xJoinSql & " where 企業CD = " & aglngKigyoCd
	xJoinSql = xJoinSql & " and 企業食材CD = '" & apstrKigyoSyokuzaiCd & "' "

	' 振替元が配送部門でなければﾋﾟｯｷﾝｸﾞ日は納品日で設定
	xSql = "select 地区CD from M_店舗 "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 店舗CD = " & aglngSakiTenpoCd
'	xSql = xSql & " and 店舗区分 = 2 "
	xResult = cfGetSearchData(xSql, xTikuCd, false)

	xPickingDay = 0
	If xResult = SQL_SUCCESS Then
		' M_配送ﾋﾟｯｷﾝｸﾞ日に店舗で一致するデータがあるか調べる
		xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
		xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
		xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
		xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
		xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aglngKigyoCd
		xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & aglngMotoTenpoCd
		xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = " & aglngSakiTenpoCd
		xResult = cfGetSearchData(xSql, xPickingDay, false)

		If xResult = SQL_DATA_NONE Then
			' M_配送ﾋﾟｯｷﾝｸﾞ日に地区で一致するデータがあるか調べる
			xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
			xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
			xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
			xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
			xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aglngKigyoCd
			xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & aglngMotoTenpoCd
			xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = 0 "
			xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD = " & xTikuCd
			xResult = cfGetSearchData(xSql, xPickingDay, false)

			If xResult = SQL_DATA_NONE Then
				' M_配送ﾋﾟｯｷﾝｸﾞ日に企業で一致するデータがあるか調べる
				xSql = "select M_配送ﾋﾟｯｷﾝｸﾞ日.ﾋﾟｯｷﾝｸﾞ日 from M_配送ﾋﾟｯｷﾝｸﾞ日 "
				xSql = xSql & " inner join ( " & xJoinSql & " ) M_企業食材 "
				xSql = xSql & " on M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = M_企業食材.企業CD "
				xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送ﾊﾟﾀｰﾝCD = M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
				xSql = xSql & " where M_配送ﾋﾟｯｷﾝｸﾞ日.企業CD = " & aglngKigyoCd
				xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.配送部門CD = " & aglngMotoTenpoCd
				xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.店舗CD = 0 "
				xSql = xSql & " and M_配送ﾋﾟｯｷﾝｸﾞ日.地区CD = 0 "
				xResult = cfGetSearchData(xSql, xPickingDay, false)

				If xResult = SQL_DATA_NONE Then
					' 念のためクリア
					xPickingDay = 0
				End If
			End If
		End If

		If xResult = SQL_SUCCESS Then
			' 取得したﾋﾟｯｷﾝｸﾞ日分納品日から前の日付を計算
			afGetPickingDate = Format(DateAdd("d", -(CLng(xPickingDay)), apstrNouhinbi), "yyyy/mm/dd")
		End If
	Else
		' 振替元が配送部門で無かった場合はﾋﾟｯｷﾝｸﾞ日はなし
		afGetPickingDate = ""
	End If

	If xResult = SQL_NG Then
		' データベースエラー発生
		Call csOutputLogTxt(err.number, "afGetPickingDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf030")
		Call asErrorHTML(99)
		afGetPickingDate = "xxxxxxxxxx"
	End If

	Exit Function
End Function

Sub asOpenSyokuzaiSubWin()
'************************************************************************
'*  関数名      : function asOpenSyokuzaiSubWin()
'*  機能概要    : 企業食材検索用関数作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2002/02/28 Ver 001 版数を001とする  by 田代
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
var SubWin;
function asOpenSyokuzaiSubWin(apstrKaishibi,apstrTenpoCd,apstrBumonCd,apstrProc){

	var url	
	var option
	
	url = '../subwin/syokuzai/syokuzai_serch.asp?cgstrKaishibi=' + apstrKaishibi
	url = url + '&cgstrTenpoCd=' + apstrTenpoCd + '&cgstrBumonCd=' + apstrBumonCd 	
	url = url + '&cgstrHuriKbn=<%=aglngFurikaeKbn%>';
	url = url + '&cgstrProc=' + apstrProc;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	SubWin = window.open(url,'subWindow',option)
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
end sub

Sub afCrtHtml_Table()
'************************************************************************
'*  関数名　　: Sub afCrtHtml_Table()
'*  版数　　　: 001
'*  機能概要　: テーブルHTMLの作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngIdx        'ループカウンタ
%>
function afDispInit()
{
<%
aglngMeisaiCnt = 0
if aglngDataCnt > 0 then
    for aplngIdx = 0 to Ubound(agstrDataTbl,2)
%>
    afAddRow("<%=agstrDataTbl(COLIDX_SYOKUZAICD,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_SYOKUZAINM,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_HATTYUUBI,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_NOUHINBI,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_TANNI,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_SUURYOU,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_TANKA,aplngIdx)%>"
    ,"0"
    ,"<%=agstrDataTbl(COLIDX_HONBUTANKA,aplngIdx)%>"
    ,"<%=agstrDataTbl(COLIDX_KINGAKU,aplngIdx)%>"
	,"<%=agstrDataTbl(COLIDX_ID,aplngIdx)%>"
    );
<%
        aglngMeisaiCnt = aglngMeisaiCnt + 1
    next
end if
%>
   apInnerHtml_DataTbl();
}
<%
end sub

Sub asMakeArraySyokuzai()
'************************************************************************
'*  関数名　　: Sub asMakeArraySyokuzai()
'*  版数　　　: 001
'*  機能概要　: 食材重複チェック用Array作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngIdx        'ループカウンタ
%>
var agstrSyokuzaiArray = new Array();   //登録食材
<%
if aglngSyokuzaiCdCnt > 0 then
    for aplngIdx = 0 to Ubound(agstrSyokuzaiCdTbl,2)
%>
agstrSyokuzaiArray[<%=aplngIdx%>] = "<%=agstrSyokuzaiCdTbl(0,aplngIdx)%>";
<%
    next
end if
%>
<%
end sub

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/12 Rev 5.10.11 客注対応 by 安倍
'************************************************************************
    Dim apstrMsg  'エラーメッセージ

    'エラー分別
    select case apintError
    case 1
        apstrMsg = "検索データはありませんでした"
    case 2
        apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
    case 3    
        apstrMsg = agstrErrMsg & "の在庫締処理が行われていません"
    case 4   
        apstrMsg = "追加した食材は既に登録済みです"
	case 5
		apstrMsg = "更新対象データはありませんでした"
    case 11
        apstrMsg = "更新が終了しました"
	Case 20
		apstrMsg = agstrTaisyoubiFrom & " から " & agstrTaisyoubiTo & " の範囲で振替日を指定してください。"
    case 99
        apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

    agEditFlg = false

    'HTML作成
%>
    <body onload="asReloadCommandAsp('');" onunload="asWindowChk();parent.fraTitle.asWindowChk();">
    <center>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=apstrMsg%></strong></font>
    </td></tr>
    </table>
    </center>

    </body>
    </html>
<%
end sub

Sub asGuideHTML(apintMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2005/04/15 Ver 002 確定日の未来日付チェックを外す  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function afGuideMsg()
	{
		top.location.href = "guide.asp?MsgCode=<% = apintMsg %>";
	}
	-->
	</script>
	<body OnLoad="asOpenerSubmit();afGuideMsg();" onunload="asWindowChk();parent.fraTitle.asWindowChk();"></body>
<%
End Sub
%>
<script language="JavaScript">
<!--
var apstrHtml_Row = new Array();
var aplngRowCnt = -1
var apstrFurikaeSuuryou = new Array();
var apstrUpdFlg_Row = new Array();
<% Call asMakeArraySyokuzai %>

//更新ボタンの活性・非活性制御
function asReloadCommandAsp(apintParam)
{
    parent.fraCommand.location.href = "command.asp?hidCommandPhase=" + apintParam +
         "&hidProcID=<%=agstrProcID%>&hidFuriYMD=" + parent.fraCommand.frmMenu.hidFuriYMD.value +
         "&hidShimeFlg=<%=aglngShimeFlg%>";
}

//ページめくり
function afMeisaiChange(apIdx)
{
	afDisable(true);
    //エラーチェック
    if (afChkError() == false){return;}
    //ページめくり
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}

function afDisable(bMode)
{
<%	Select Case agstrResultFlg %>
<%		Case BUTTON_BOTH %>
			frmMeisai.btnBefore.disabled = bMode;
			frmMeisai.btnAfter.disabled = bMode;
<%		Case BUTTON_NEXT %>
			frmMeisai.btnAfter.disabled = bMode;
<%		Case BUTTON_BACK %>
			frmMeisai.btnBefore.disabled = bMode;
<%	End Select %>

<%	If agblnReadOnly = 0 Then %>
		// 明細追加ボタン有効のときのみ
		frmMeisai.btnAdd.disabled = bMode;
<%	End If %>
	parent.fraCommand.document.imgKakutei.disabled = bMode;
	if(bMode == true){
		parent.fraCommand.document.imgKakutei.src = "../images/kakutei_disable.gif";
	}
	else {
		parent.fraCommand.document.imgKakutei.src = "../images/kakutei.gif";
	}
}

<% Call afCrtHtml_Table()%>
//明細追加
// Upd -S- Rev 13.6.19
//function afMeisaiTsuika(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrTanka,apstrTanka_Hnb)
function afMeisaiTsuika(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrTanka,apstrTanka_Hnb, apintTenkaiFlg)
// Upd -E- Rev 13.6.19
{
    //既に登録されていないかチェック
    for (idx=0;idx<=agstrSyokuzaiArray.length;idx++)
    {
        if (agstrSyokuzaiArray[idx] == apstrSyokuzaiCd){
            return;
        }
    }
    for (idx=0;idx<=frmMeisai.hidMeisaiCnt.value-1;idx++)
    {
		// 同一食材でかつ発注日と納品日が指定されていない場合は明細追加させない
		// (発注分と追加分を分けて見ることができるように... 2005/11/01)
        if (frmMeisai.hidSyokuzaiCd[idx].value == apstrSyokuzaiCd){
            if (frmMeisai.hidHattyuubi_Row[idx].value == ""
                && frmMeisai.hidNouhinbi_Row[idx].value == ""){
                return;
            }    
        }
    }
// Add -S- Rev 13.6.19
	if (apintTenkaiFlg == 1){
		var jTanka;
		$.ajaxSetup({ timeout: 180000, type: "GET" });
		//Ajax処理
		$.ajax({
			url: "../ggf030/meisai_ajax.asp",
			dataType: "html",
			cache: false,
			async: false,
			data: {
				HuriKbn:'<%=aglngFurikaeKbn%>',
				Date:'<%=agstrFurikaebi%>',
				Month:'<%=agstrFuriGetsudo%>',
				KigyoCd:'<%=aglngKigyoCd%>',
				TenpoCd:'<%=aglngMotoTenpoCd%>',
				BumonCd:'<%=aglngMotoBumonCd%>',
				KigyoSyokuzaiCd:apstrSyokuzaiCd
			},
			success: function(data, textStatus){
				jTanka = data;
			},
			error: function(xhr, textStatus, errorThrown){
					// 通信失敗
					alert("非同期通信に失敗しました");
					return false;
			},
			complete: function(data, textStatus){
				apstrTanka = jTanka;
			}
		});
	}
// Add -E- Rev 13.6.19
    //追加
//    afAddRow(apstrSyokuzaiCd,apstrSyokuzaiNm,'','',apstrTaniNm,0,apstrTanka,2,apstrTanka_Hnb,0);
    afAddRow(apstrSyokuzaiCd,apstrSyokuzaiNm,'','',apstrTaniNm,0,apstrTanka,2,apstrTanka_Hnb,0,0);
    apInnerHtml_DataTbl();
    
}

//行の追加
function afAddRow(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrHattyuubi,apstrNouhinbi
    ,apstrTanni,apstrSuuryou,apstrTanka,aplngUpdFlg,apstrTanka_Hnb,apstrKingaku,aplngID)
{
    var apstrHtml;              //HTML

    //行カウントアップ
    aplngRowCnt = aplngRowCnt + 1;
    frmMeisai.hidMeisaiCnt.value = eval(frmMeisai.hidMeisaiCnt.value) + 1;

    //数量の格納
    apstrFurikaeSuuryou[aplngRowCnt] = apstrSuuryou;

    //行変更フラグの格納
    apstrUpdFlg_Row[aplngRowCnt] = aplngUpdFlg;

    //明細追加の場合は画面更新フラグを立てる
    if (aplngUpdFlg == "2"){
        frmMeisai.hidUpFlg.value = "1";
        //件数のカウントアップ
        frmMeisai.hidKensuu.value = eval(frmMeisai.hidKensuu.value) + 1;
        spnKensuu.innerText = frmMeisai.hidKensuu.value;
    }
    
var xFurikaebi;
var xTenpoCd;
var xBumonCd;
var xSyokuzaiCd;
var xFurikaeKbn;
var xProc;

	//振替日
	xFurikaebi='<%=agstrFurikaebi%>';
	xFurikaebi="\"" + xFurikaebi + "\"";
	//店舗CD
	xTenpoCd='<%=aglngMotoTenpoCd%>';
	xTenpoCd="\"" + xTenpoCd + "\"";
	//部門CD
	xBumonCd='<%=aglngMotoBumonCd%>';
	xBumonCd="\"" + xBumonCd + "\"";
	//食材CD
	xSyokuzaiCd="\"" + apstrSyokuzaiCd + "\"";
	//振替区分
	xFurikaeKbn=<%=aglngFurikaeKbn%>;
	
    //HTML作成
    apstrHtml = "<tr height='20px'>"
        + "    <!--食材CD-->"
        + "    <td align='left' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>" + apstrSyokuzaiCd + "<br></td>"
        + "    <input type='hidden' name='hidSyokuzaiCd' value='" + apstrSyokuzaiCd + "'>"
        + "    <!--食材名-->"
        + "    <td align='left' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>" + apstrSyokuzaiNm + "<br></td>"
        + "    <input type='hidden' name='hidSyokuzaiNm' value='" + apstrSyokuzaiNm + "'>"
        + "    <!--発注日-->"
        + "    <td align='center' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>" + apstrHattyuubi + "<br></td>"
        + "    <input type='hidden' name='hidHattyuubi_Row' value='" + apstrHattyuubi + "'>"
        + "    <!--納品日-->"
        + "    <td align='center' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>" + apstrNouhinbi + "<br></td>"
        + "    <input type='hidden' name='hidNouhinbi_Row' value='" + apstrNouhinbi + "'>"
        + "    <!--振替数量-->"
        + "    <td align='right' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>"
        + "        <input name='txtFurikaeSuu' style='text-align:right' style='WIDTH:100%'"
        + "        maxlength='15' value='" + apstrFurikaeSuuryou[aplngRowCnt]
        + "        ' onchange='asChgFurikaeSuu(" + aplngRowCnt + ",false);'>"
        + "    <input type='hidden' name='hidFirstSuu' value='" + apstrFurikaeSuuryou[aplngRowCnt] + "'><br></td>"
        + "    <!--単位-->"
        + "    <td align='center' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>" + apstrTanni + "<br></td>"
        + "    <input type='hidden' name='hidTanni' value='" + apstrTanni + "'>"
        + "    <!--単価-->"
        + "    <td align='right' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>"
        + "    <a href='JavaScript:parent.fraTitle.asOpenWin(" + xFurikaebi + "," + xTenpoCd + "," + xBumonCd + "," + xSyokuzaiCd + "," + xFurikaeKbn + "," + aplngRowCnt + " );'>"
        + "    <span id='spnTanka'>"
        + cfChgNumToStr(cfFmtPoint(apstrTanka,2)) + "<br>"
        + "    </span></td>"
        + "    <input type='hidden' name='hidFurikaeTanka' value='" + apstrTanka + "'>"
        + "    <input type='hidden' name='hidDefFurikaeTanka' value='" + apstrTanka + "'>"
        + "    <!--金額-->"
        + "    <td align='right' bgcolor='<% = GG_TABLE_FIELD %>' nowrap>"
        + "        <span id='spnFurikaeKingaku'>0</span><br></td></tr>"
        + "    <input type='hidden' name='hidFurikaeKingaku' value='" + apstrKingaku + "'>"
        + "    <input type='hidden' name='hidFirstKingaku' value='" + apstrKingaku + "'>"
        + "    <!--更新フラグ-->"
        + "    <input type='hidden' name='hidUpFlg_Row' value='" + aplngUpdFlg + "'>"
        + "    <!--本部最終仕入単価-->"
        + "    <input type='hidden' name='hidHonbuTanka' value='" + apstrTanka_Hnb + "'>"
		+ "    <!-- 振替ID --> "
		+ "    <input type='hidden' name='hidID' value='" + aplngID + "'>";

    //行HTML追加
    apstrHtml_Row[aplngRowCnt] = apstrHtml;

}

//表の挿入
function apInnerHtml_DataTbl(aplngFocus)
{
    var apstrHtml;      //HTML文

    //表HTML作成
    apstrHtml = "<table width='750px' border='1' cellspacing='0' cellpadding='0'"
        + "    bordercolor      ='<% = GG_TABLE_BORDERCOLOR %>'"
        + "    bordercolordark  ='<% = GG_TABLE_BORDERCOLORDARK %>'"
        + "    bordercolorlight ='<% = GG_TABLE_BORDERCOLORLIGHT %>'>"
        + "    <!--見出し部-->"
        + "    <tr>"
        + "        <td width='14%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>食材コード</font></td>"
        + "        <td width='26%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>食材名</font></td>"
        + "        <td width='10%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>発注日</font></td>"
        + "        <td width='10%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>納品日</font></td>"
        + "        <td width='13%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>振替数量</font></td>"
        + "        <td width='7%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>単位</font></td>"
        + "        <td width='10%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>単価</font></td>"
        + "        <td width='10%' height='20px' align='center' bgcolor='<% = GG_TABLE_TITLE %>' nowrap>"
        + "            <font color='white'>金額</font></td></tr>"
    for (idx=0;idx<=aplngRowCnt;idx++)
    {
        apstrHtml = apstrHtml + apstrHtml_Row[idx];
    }
    apstrHtml = apstrHtml + "</table>"
        + "<!--ダミー-->"
        + "<!--食材CD-->"
        + "<input type='hidden' name='hidSyokuzaiCd'>"
        + "<!--食材名-->"
        + "<input type='hidden' name='hidSyokuzaiNm' value=''>"
        + "<!--発注日-->"
        + "<input type='hidden' name='hidHattyuubi_Row' value=''>"
        + "<!--納品日-->"
        + "<input type='hidden' name='hidNouhinbi_Row' value=''>"
        + "<!--振替数量-->"
        + "<input type='hidden' name='txtFurikaeSuu'>"
        + "<input type='hidden' name='hidFirstSuu'>"
        + "<!--単価-->"
        + "<span id='spnFurikaeTanka'></span>"
        + "<input type='hidden' name='hidFurikaeTanka'>"
        + "<input type='hidden' name='hidDefFurikaeTanka'>"
        + "<!--金額-->"
        + "<span id='spnFurikaeKingaku'></span>"
        + "<input type='hidden' name='hidFurikaeKingaku'>"
        + "<input type='hidden' name='hidFirstKingaku'>"
        + "<!--更新フラグ-->"
        + "<input type='hidden' name='hidUpFlg_Row' value='0'>"
        + "<!--本部最終仕入単価-->"
        + "<input type='hidden' name='hidHonbuTanka'>";
		+ "<!-- ID --> "
		+ "<input type='hidden' name='hidID'>";

    //HTML
    spnTable.innerHTML = apstrHtml;

    //データが存在する
    if (aplngRowCnt >= 0){
        //数量セット
        for (idx=0;idx<=aplngRowCnt;idx++)
        {
            frmMeisai.txtFurikaeSuu[idx].value = apstrFurikaeSuuryou[idx];
        }

        //金額計算
        for (idx=0;idx<=aplngRowCnt;idx++)
        {
            //振替数量チェック
            asChgFurikaeSuu(idx,false);
        }

        frmMeisai.txtFurikaeSuu[aplngRowCnt].focus();
        frmMeisai.txtFurikaeSuu[aplngRowCnt].select();
    }
}
<% if agEditFlg = true then %>
//更新
function afUpdate()
{
	afDisable(true);
    //エラーチェック
    if (afChkError() == false){return;}
    //更新確認
	if(confirm("更新しますか") == false) {
		afDisable(false);
		return;
	}
    //更新
    frmMeisai.hidUpFlg.value = "2";
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.submit();
}
//エラーチェック
function afChkError()
{
<% if agblnReadOnly = "0" then %>
    var apstrDate;

    //入力データが存在するかチェック
    if (aplngRowCnt == -1){
        alert("入力データがありません");
		afDisable(false);
        return false;
    }
<% if agstrProcID = "GGF010" then %>

    //振替日の妥当性チェック
    if (asChkDate(frmMeisai.selYear,frmMeisai.selMonth,frmMeisai.selDay)==false){
		afDisable(false);
		return false;
	}

    apstrDate = frmMeisai.selYear.value + "/" + frmMeisai.selMonth.value
        + "/" + frmMeisai.selDay.value;

//未来日付チェックを外す → 変更
//    //未来日付は指定できない
//	if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
//		alert("未来日付は指定できません");
//		parent.fraList.frmSearch.selYear.focus();
//		return false;
//	}

    //日付範囲チェック
    if ((apstrDate < "<%=agstrTaisyoubiFrom%>") || (apstrDate > "<%=agstrTaisyoubiTo%>")){
        alert("在庫管理日付範囲以外の入力はできません");
		afDisable(false);
        parent.fraList.frmSearch.selYear.focus();
        return false;
    }
<% end if %>
    for (aplngIdx=0;aplngIdx<=aplngRowCnt;aplngIdx++)
    {
        //行変更フラグの格納
        frmMeisai.hidUpFlg_Row[aplngIdx].value = apstrUpdFlg_Row[aplngIdx];
        //行変更フラグの設定
        if (apstrUpdFlg_Row[aplngIdx] != "0"){
            frmMeisai.hidUpFlg.value = "1";
        }
        //振替数量チェック
        if(asChgFurikaeSuu(aplngIdx,true)==false){
			afDisable(false);
			return false;
		}
    }
<% end if %>
    return true;
}

//振替数量チェック
function asChgFurikaeSuu(aplngIdx,aplngMsgFlg)
{
    var aplngFurikaeSuu;
	var aplngFurikaeTanka;

    //値の変更があった場合、行変更フラグを立てる
    if (apstrFurikaeSuuryou[aplngIdx] != frmMeisai.txtFurikaeSuu[aplngIdx].value
        && frmMeisai.hidUpFlg_Row[aplngIdx].value == "0"){
        apstrUpdFlg_Row[aplngIdx] = "1";
    }

    apstrFurikaeSuuryou[aplngIdx] = frmMeisai.txtFurikaeSuu[aplngIdx].value;

    //数値チェック
    if (afIsNumeric(frmMeisai.txtFurikaeSuu[aplngIdx],7,3,true,aplngMsgFlg)==false){
        frmMeisai.hidFurikaeKingaku[aplngIdx].value = "0";
        spnFurikaeKingaku[aplngIdx].innerText = "0";
        return false;
    }
    aplngFurikaeSuu = frmMeisai.txtFurikaeSuu[aplngIdx].value;
    apstrFurikaeSuuryou[aplngIdx] = frmMeisai.txtFurikaeSuu[aplngIdx].value;

      //数値チェック
    if (afIsNumeric(frmMeisai.hidFurikaeTanka[aplngIdx],7,3,true,aplngMsgFlg)==false){
        frmMeisai.hidFurikaeKingaku[aplngIdx].value = "0";
        spnFurikaeKingaku[aplngIdx].innerText = "0";
        return false;
    }
    aplngFurikaeTanka = frmMeisai.hidFurikaeTanka[aplngIdx].value;

   //フォーマット
    cfFormatNumber(frmMeisai.txtFurikaeSuu[aplngIdx],7,3)
    cfFormatNumber(frmMeisai.hidFurikaeTanka[aplngIdx],7,3)
   
    if (apstrFurikaeSuuryou[aplngIdx] != frmMeisai.hidFirstSuu[aplngIdx].value){
    
		//金額の計算
		frmMeisai.hidFurikaeKingaku[aplngIdx].value
//		    = eval(aplngFurikaeSuu) * eval(frmMeisai.hidFurikaeTanka[aplngIdx].value);
		    = eval(aplngFurikaeSuu) * eval(aplngFurikaeTanka);
		frmMeisai.hidFurikaeKingaku[aplngIdx].value
		    = csRoundNumber(frmMeisai.hidFurikaeKingaku[aplngIdx].value,1,1);

		//金額の数値チェック
		if((frmMeisai.hidFurikaeKingaku[aplngIdx].value > 99999999)
		|| (frmMeisai.hidFurikaeKingaku[aplngIdx].value < -99999999) ){
		    if (aplngMsgFlg == true){
		        alert("規定以上の数値を入力しています");
		        frmMeisai.txtFurikaeSuu[aplngIdx].focus();
		    }
		    frmMeisai.hidFurikaeKingaku[aplngIdx].value = "0";
		    spnFurikaeKingaku[aplngIdx].innerText = "0";
		    return false;
		}
	}else{

		//金額に初期値をセット
		frmMeisai.hidFurikaeKingaku[aplngIdx].value
			= frmMeisai.hidFirstKingaku[aplngIdx].value;
	}

	//フォーマット
	frmMeisai.hidFurikaeKingaku[aplngIdx].value =
	    cfChgNumToStr(frmMeisai.hidFurikaeKingaku[aplngIdx].value);

	//金額の表示
	spnFurikaeKingaku[aplngIdx].innerText = frmMeisai.hidFurikaeKingaku[aplngIdx].value;
	
    return true;
}

//単価変更処理
function asChgFurikaeTanka(agstrRowCnt,apstrTanka,apstrTanka_Hnb)
{
	var aplngFurikaeSuu;
	var aplngFurikaeTanka;
		
	if (frmMeisai.hidMeisaiCnt.value==1) {
		//店舗単価をセット：データが一件のみ
		spnTanka.innerText = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
	}else{
		//店舗単価をセット：データが複数
		spnTanka[agstrRowCnt].innerText = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
	}
	
	frmMeisai.hidFurikaeTanka[agstrRowCnt].value = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
	//本部最終仕入単価をセット
	frmMeisai.hidHonbuTanka[agstrRowCnt].value = apstrTanka_Hnb;

    //単価の変更があった場合、行変更フラグを立てる
    if (spnTanka[agstrRowCnt] != frmMeisai.hidDefFurikaeTanka[agstrRowCnt].value
        && frmMeisai.hidUpFlg_Row[agstrRowCnt].value == "0"){
        apstrUpdFlg_Row[agstrRowCnt] = "1";
    }

    //数値チェック
    if (afIsNumeric(frmMeisai.txtFurikaeSuu[agstrRowCnt],7,3,true,false)==false){
        frmMeisai.hidFurikaeKingaku[agstrRowCnt].value = "0";
        spnFurikaeKingaku[agstrRowCnt].innerText = "0";
        return false;
    }
    aplngFurikaeSuu = frmMeisai.txtFurikaeSuu[agstrRowCnt].value;
    apstrFurikaeSuuryou[agstrRowCnt] = frmMeisai.txtFurikaeSuu[agstrRowCnt].value;
 
     //数値チェック
    if (afIsNumeric(frmMeisai.hidFurikaeTanka[agstrRowCnt],7,3,true,false)==false){
        frmMeisai.hidFurikaeKingaku[agstrRowCnt].value = "0";
        spnFurikaeKingaku[agstrRowCnt].innerText = "0";
        return false;
    }
    aplngFurikaeTanka = frmMeisai.hidFurikaeTanka[agstrRowCnt].value;

    //フォーマット
    cfFormatNumber(frmMeisai.txtFurikaeSuu[agstrRowCnt],7,3)
    cfFormatNumber(frmMeisai.hidFurikaeTanka[agstrRowCnt],7,3)

	//金額の計算
	frmMeisai.hidFurikaeKingaku[agstrRowCnt].value
	    = eval(aplngFurikaeSuu) * eval(aplngFurikaeTanka);
	frmMeisai.hidFurikaeKingaku[agstrRowCnt].value
	    = csRoundNumber(frmMeisai.hidFurikaeKingaku[agstrRowCnt].value,1,1);
	//金額の数値チェック
	if((frmMeisai.hidFurikaeKingaku[agstrRowCnt].value > 99999999)
	|| (frmMeisai.hidFurikaeKingaku[agstrRowCnt].value < -99999999) ){
	    frmMeisai.hidFurikaeKingaku[agstrRowCnt].value = "0";
	    spnFurikaeKingaku[agstrRowCnt].innerText = "0";
	    return false;
	}

	//フォーマット
	frmMeisai.hidFurikaeKingaku[agstrRowCnt].value =
	    cfChgNumToStr(frmMeisai.hidFurikaeKingaku[agstrRowCnt].value);

	//金額の表示
	spnFurikaeKingaku[agstrRowCnt].innerText = frmMeisai.hidFurikaeKingaku[agstrRowCnt].value;
	
    return true;

}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数

    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
    //日付チェック
    <% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}
<% end if %>

//本部振替未確定一覧のSubmit
function asOpenerSubmit()
{
	parent.opener.asSubmit();
}

-->
</script>
