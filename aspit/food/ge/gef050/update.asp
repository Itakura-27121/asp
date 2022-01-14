<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/06 Ver 001 版数を001とする  by 田代
'*  　　　　      : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%

    '◆ 変数宣言 ◆
    Dim aglngKigyoCd            '引継企業CD
    Dim aglngMotoTenpoCd        '引継店舗CD(所属店舗)

    '検索部
    Dim agintKbn_Sel            '店舗区分
    Dim agintKensu_Sel          '表示件数
    Dim agintKensakuHoukou_Sel  '検索方向
    Dim agintRcdNumber_Sel      '表示データ先頭
    Dim agstrKensakuJyouken_Sel '検索条件
    Dim agstrYearFrom_Sel       '対象年(From)
    Dim agstrMonthFrom_Sel      '対象月(From)
    Dim agstrDayFrom_Sel        '対象日(From)
    Dim agstrDateFrom           '対象年月日(From)
    Dim agstrYearTo_Sel         '対象年(To)
    Dim agstrMonthTo_Sel        '対象月(To)
    Dim agstrDayTo_Sel          '対象日(To)
    Dim agstrDateTo             '対象年月日(To)
    Dim aglngTenpo_Sel          '店舗
    Dim agintSyainKbn_Sel       '従業員区分
    Dim aglngSyainCd_Sel        '従業員

    '入力部
    Dim agstrNengappi           '年月日
    Dim agstrYear               '年
    Dim agstrMonth              '月
    Dim agstrDay                '日
    Dim aglngSyainCd            '従業員コード
    Dim agstrSyainNm            '従業員名
    Dim agintKinmuKbn           '勤務区分
    Dim aglngTenpoCd            '店舗コード
    Dim agstrTenpoNm            '店舗名
    Dim aglngBusyoCd            '部署コード
    Dim agstrSyukkin_Key        '出勤時間（キー）
    Dim agstrSyukkin            '出勤時間
    Dim aglngSyukkinHH          '出勤時間HH
    Dim aglngSyukkinNN          '出勤時間NN
    Dim agstrTaikin             '退勤時間
    Dim aglngTaikinHH           '退勤時間HH
    Dim aglngTaikinNN           '退勤時間N
    Dim agstrRiyuu              '理由

	'Ins Hayashida 2002/03/05 応援元店舗コード、応援元部署コード
    Dim aglngSyozokuTenpoCd     '応援元店舗コード
    Dim aglngSyozokuBusyoCd     '応援元部署コード

    Dim agintPhase              'フェイズ【0:登録 1:更新】
    Dim agintExeFlg             '実行フラグ【0:登録 1:更新 2:削除 99:未実行】

    Dim agstrTenpoDataTbl()     '店舗名保存配列
    Dim agintTenpoDataCnt       '店舗名保存配列・件数
    Dim agstrBusyoDataTbl()     '部署名保存配列
    Dim agintBusyoDataCnt       '部署名保存配列・件数
    Dim agstrSyainData()        '社員検索結果データ
    Dim aglngSyainTotalData     '社員検索データ総数
    Dim agstrResultFlg          '検索結果フラグ

    Dim agintExistKinmuKbn      '既存データ勤務区分

    CONST COLIDX_SYAINCD = 0            '社員CD
    CONST COLIDX_SYAINNM = 1            '氏名
    CONST COLIDX_OUENKBN = 2            '応援区分
    CONST COLIDX_TENPOCD = 3            '店舗CD
    CONST COLIDX_BUSYOCD = 4            '部署CD
    CONST COLIDX_SHINTENPO_KAISHI = 5   '新店舗開始日
    CONST COLIDX_SHIN_TENPOCD = 6       '新店舗CD
    CONST COLIDX_SHIN_BUSYOCD = 7       '新部署CD
    CONST COLIDX_KBN = 8                '区分
    CONST COLIDX_NYUUSYA = 9            '入社年月日
    CONST COLIDX_TAISYA = 10            '退社年月日

    'メイン
    call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrTemp()
    Dim apintTemp
    Dim apstrToday

    'セッションチェック
    if not cfSessionChk then exit sub

    'データを変数に格納
    call agGetMaeGamenData()

    '社員マスタの情報取得
    if afGetSyainM() = false then exit sub

    '本部の場合のみ店舗マスタの情報取得
    if afGetTenpo() = false then exit sub

    '部署マスタの情報取得
    if afGetBusyo() = false then exit sub

    '実行フラグが「99:未実行」以外の場合
    if agintExeFlg <> 99 then
        '実行処理
        if afExecuteDone() = false then exit sub
        call asKoushinHTML
    else
        call asNyuuryokuHTML
    end if
end sub

Sub agGetMaeGamenData()
'************************************************************************
'*  関数名　　: Sub agGetMaeGamenData()
'*  版数　　　: 001
'*  機能概要　: 遷移元のデータを変数に格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************

    aglngKigyoCd = Session("wk_ComCD")                          '引継企業CD

    agintPhase = Request("hidPhase")                            'フェーズ
    agintExeFlg = Request("hidExeFlg")                          '実行フラグ

    '検索部
    agintKbn_Sel = Request("hidKbn")                            '店舗区分
    agintKensu_Sel = Request("selHyoujiKensuList")              '表示件数
    agintKensakuHoukou_Sel = Request("hidKensakuHoukou")        '検索方向
    agintRcdNumber_Sel = Request("hidRdNumber")                 '表示データ先頭
'    agstrKensakuJyouken_Sel = Request("radKensakuJyouken")      '検索条件
    agstrYearFrom_Sel = Request("selYearFrom")                  '対象年(From)
    agstrMonthFrom_Sel = Request("selMonthFrom")                '対象月(From)
    agstrDayFrom_Sel = Request("selDayFrom")                    '対象日(From)
    agstrDateFrom = agstrYearFrom_Sel & "/" & agstrMonthFrom_Sel & "/" & agstrDayFrom_Sel
    agstrYearTo_Sel = Request("selYearTo")                      '対象年(To)
    agstrMonthTo_Sel = Request("selMonthTo")                    '対象月(To)
    agstrDayTo_Sel = Request("selDayTo")                        '対象日(To)
    agstrDateTo = agstrYearTo_Sel & "/" & agstrMonthTo_Sel & "/" & agstrDayTo_Sel
    aglngTenpo_Sel = Request("selTenpo")                        '店舗
    agintSyainKbn_Sel = cint(Request("radSyainKbn"))            '従業員区分
    aglngSyainCd_Sel = Request("txtSyainCd")                    '従業員

    '入力部
    agstrNengappi = Request("hidNengappi")                      '年月日
    agstrYear = DatePart("yyyy",agstrNengappi)                  '年
    agstrMonth = Right("00" & DatePart("m",agstrNengappi),2)    '月
    agstrDay = Right("00" & DatePart("d",agstrNengappi),2)      '日
    aglngSyainCd = Request("selSyainCd")                        '従業員コード
    agstrSyainNm = Request("hidSyainNm")                        '従業員名
    agintKinmuKbn = cint(Request("selKinmuKbn"))                '勤務区分
    aglngTenpoCd = Request("selTenpoCd")                        '店舗コード
    aglngBusyoCd = Request("selBusyoCd")                        '部署コード
    agstrSyukkin_Key = Request("hidSyukkin_Key")                '出勤時間（キー）
    aglngSyukkinHH = Request("selSyukkinHH")                    '出勤時間HH
    aglngSyukkinNN = Request("selSyukkinNN")                    '出勤時間NN
    aglngTaikinHH = Request("selTaikinHH")                      '退勤時間HH
    aglngTaikinNN = Request("selTaikinNN")                      '出勤時間NN
    agstrRiyuu = Request("txtRiyuu")                            '理由

	'Ins Hayashida 2002/03/05 応援元店舗コード、応援元部署コード
    aglngSyozokuTenpoCd = Request("hidMotoTenpo")				'応援元店舗コード
    aglngSyozokuBusyoCd = Request("hidMotoBusyo")				'応援元部署コード
	
End sub

function afGetSyainM()
'************************************************************************
'*  関数名　　: function afGetSyainM()
'*  版数　　　: 001
'*  機能概要　: 検索条件の社員Mデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL        'SQL文

    afGetSyainM = false

'    if agstrKensakuJyouken_Sel = "0" and agintPhase = "0" then
    if agintPhase = "0" then
    'ドロップダウンリスト用
        'SQL文
        apstrSQL = "SELECT 社員CD,氏名,応援区分"
        apstrSQL = apstrSQL & ",店舗CD,部署CD,新店舗開始日,新店舗CD,新部署CD"
        apstrSQL = apstrSQL & ",0 as 区分,入社年月日,退社年月日 FROM M_社員 WHERE 企業CD=" & aglngKigyoCd
        select case agintSyainKbn_Sel
        case 0
            apstrSQL = apstrSQL & " AND 社員区分=0"
        case 1
            apstrSQL = apstrSQL & " AND 社員区分<>0"
        end select
        if aglngTenpo_Sel <> "NOSELECT" then
'            apstrSQL = apstrSQL & " AND " & aglngTenpo_Sel & " = CASE"
'            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrNengappi & "' THEN 店舗CD"
'            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrNengappi & "' THEN 新店舗CD"
'            apstrSQL = apstrSQL & " END"
            apstrSQL = apstrSQL & " AND (" & aglngTenpo_Sel & " = CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateFrom & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END OR " & aglngTenpo_Sel & " = CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateTo & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateTo & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END)"
        end if
        if not aglngSyainCd_Sel = "" then
            apstrSQL = apstrSQL & " AND  社員CD = " & aglngSyainCd_Sel
        end if
        
        apstrSQL = apstrSQL & " AND (入社年月日<'" & agstrDateFrom & "' AND 退社年月日>='" & agstrDateTo & "')"
        
        if aglngTenpo_Sel <> "NOSELECT" then
            apstrSQL = apstrSQL & " UNION SELECT 社員CD,氏名,応援区分"
            apstrSQL = apstrSQL & ",店舗CD,部署CD,新店舗開始日,新店舗CD,新部署CD"
            apstrSQL = apstrSQL & ",1 as 区分,入社年月日,退社年月日 FROM M_社員 WHERE 企業CD=" & aglngKigyoCd
            select case agintSyainKbn_Sel
            case 0
                apstrSQL = apstrSQL & " AND 社員区分=0"
            case 1
                apstrSQL = apstrSQL & " AND 社員区分<>0"
            end select
'            apstrSQL = apstrSQL & " AND " & aglngTenpo_Sel & " <> CASE"
'            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrNengappi & "' THEN 店舗CD"
'            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrNengappi & "' THEN 新店舗CD"
'            apstrSQL = apstrSQL & " END"
'            apstrSQL = apstrSQL & " AND 応援区分=1 "
            apstrSQL = apstrSQL & " AND ((" & aglngTenpo_Sel & " <> CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateFrom & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END AND 応援区分=1) OR"
            apstrSQL = apstrSQL & " (" & aglngTenpo_Sel & " <> CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateTo & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateTo & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END AND 応援区分=1))"
            if not aglngSyainCd_Sel = "" then
                apstrSQL = apstrSQL & " AND  社員CD = " & aglngSyainCd_Sel
            end if

			apstrSQL = apstrSQL & " AND (入社年月日<'" & agstrDateFrom & "' AND 退社年月日>='" & agstrDateTo & "')"

        end if
        apstrSQL = apstrSQL & " ORDER BY 区分,社員CD"
    else
    '従業員情報取得用
        apstrSQL = "SELECT 社員CD,氏名,応援区分"
        apstrSQL = apstrSQL & ",店舗CD,部署CD,新店舗開始日,新店舗CD,新部署CD"
        apstrSQL = apstrSQL & ",0 as 区分,入社年月日,退社年月日"
        apstrSQL = apstrSQL & " FROM M_社員 WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
        if aglngTenpo_Sel <> "NOSELECT" then
            apstrSQL = apstrSQL & " AND (" & aglngTenpo_Sel & " = CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateFrom & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END OR " & aglngTenpo_Sel & " = CASE"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrDateTo & "' THEN 店舗CD"
            apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrDateTo & "' THEN 新店舗CD"
            apstrSQL = apstrSQL & " END OR 応援区分=1)"
        end if
    end if

    '検索データの取得
    agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngSyainTotalData,agstrSyainData,True)

    select case agstrResultFlg
    case SQL_DATA_NONE,SQL_DATA_DEL
    'データ無し処理
        call asErrorHTML(0)
        exit function
    case SQL_NG
    'Dbエラー時処理
        call asErrorHTML(99)
        exit function
    end select

    '社員指定時
    if aglngSyainCd_Sel <> "" then
'        if agstrKensakuJyouken_Sel = "0" and agintPhase = "0" then
        if agintPhase = "0" then
        '年月日
            '入社年月日チェック
            if agstrSyainData(COLIDX_NYUUSYA,0) > agstrNengappi then
            '入社前
                call asErrorHTML(9)
                exit function
            end if
            '退社年月日チェック
            if agstrSyainData(COLIDX_TAISYA,0) < agstrNengappi then
            '退社後
                call asErrorHTML(10)
                exit function
            end if
        else
        '従業員
            '入社年月日チェック
            if agstrSyainData(COLIDX_NYUUSYA,0) > agstrDateTo then
            '入社前
                call asErrorHTML(9)
                exit function
            end if
            '退社年月日チェック
            if agstrSyainData(COLIDX_TAISYA,0) < agstrDateFrom then
            '退社後
                call asErrorHTML(10)
                exit function
            end if
        end if
    end if

    afGetSyainM = true

end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo()
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetTenpo = false

    '企業仕入先マスタからデータ取得
    apstrSQL = "SELECT 店舗CD,店舗名称 "
    apstrSQL = apstrSQL & " FROM M_店舗 "
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " ORDER BY 店舗CD"

    select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
    case SQL_NG
    'エラー
        call asErrorHTML(99)
        exit function
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(0)
        exit function
    case SQL_SUCCESS

    end select

    afGetTenpo = true
End function

function afGetBusyo()
'************************************************************************
'*  関数名　　: function afGetBusyo()
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetBusyo = false

    '企業仕入先マスタからデータ取得
    apstrSQL = "SELECT 部署CD,部署名称"
    apstrSQL = apstrSQL & " FROM M_部署"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " ORDER BY 部署CD"

    select case cfMkArraySearchData(apstrSQL,agintBusyoDataCnt,agstrBusyoDataTbl,True)
    case SQL_SUCCESS
    case SQL_NG
    'エラー
        call asErrorHTML(99)
        exit function
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(1)
        exit function
    end select

    afGetBusyo = true

End function

function afExecuteDone()
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 実行処理
'*  引数　　　: なし
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL        'SQL文
    Dim apintRecCont    '更新レコード件数
    Dim apstrResult     '結果

    afExecuteDone = false

    '出勤時間、退勤時間編集
    if aglngSyukkinHH = "" then
        agstrSyukkin = "99:99"
    else
        agstrSyukkin = aglngSyukkinHH & ":" & aglngSyukkinNN
    end if
    if aglngTaikinHH = "" then
        agstrTaikin = "99:99"
    else
        agstrTaikin = aglngTaikinHH & ":" & aglngTaikinNN
    end if

    'データベース接続
    if not(cfConnectDatabase) then
        call asErrorHTML(99)
        exit function
    end if

    '実行前チェック
    if agintExeFlg <> 2 then
        select case agintKinmuKbn
        case 0,1
        '出勤
            '時間重複チェック
            if afJyuufukuChk() = false then
                'データベース接続解除
                call cfCloseDatabase
                exit function
            end if
        case else
        '休日
            '同一キー存在チェック
            apstrSQL = "SELECT 勤務区分 FROM E_ｼﾌﾄ申請F"
            apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
            apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
            apstrSQL = apstrSQL & " AND 年月日='" & agstrNengappi & "'"
            apstrSQL = apstrSQL & " AND 出勤時間<>'" & agstrSyukkin_Key & "'"
            select case cfGetSearchData(apstrSql,apstrResult,false)
            case SQL_SUCCESS
                agintExistKinmuKbn = apstrResult
                call asErrorHTML(8)
                'データベース接続解除
                call cfCloseDatabase
                exit function
            case SQL_DATA_NONE
            case SQL_NG
                call asErrorHTML(99)
                'データベース接続解除
                call cfCloseDatabase
                exit function
            end select
        end select

        '社員マスタのデータ取得
        apstrSQL = "SELECT 企業CD FROM M_社員"
        apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
        apstrSQL = apstrSQL & " AND ((" & aglngTenpoCd & " = CASE"
        apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrNengappi & "' THEN 店舗CD"
        apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrNengappi & "' THEN 新店舗CD"
        apstrSQL = apstrSQL & " END"
        apstrSQL = apstrSQL & " AND " & aglngBusyoCd & " = CASE"
        apstrSQL = apstrSQL & " WHEN 新店舗開始日 > '" & agstrNengappi & "' THEN 部署CD"
        apstrSQL = apstrSQL & " WHEN 新店舗開始日 <= '" & agstrNengappi & "' THEN 新部署CD"
        apstrSQL = apstrSQL & " END) OR 応援区分=1)"
        apstrSQL = apstrSQL & " AND 入社年月日 <= '" & agstrNengappi & "' "
        apstrSQL = apstrSQL & " AND (退社年月日 >= '" & agstrNengappi & "' OR 退社年月日 IS NULL OR 退社年月日='') "
        select case cfGetSearchData(apstrSql,apstrResult,false)
        case SQL_SUCCESS
        case SQL_DATA_NONE
            call asErrorHTML(0)
            'データベース接続解除
            call cfCloseDatabase
            exit function
        case SQL_NG
            call asErrorHTML(99)
            'データベース接続解除
            call cfCloseDatabase
            exit function
        end select
    end if

    objConn.begintrans

	'Ins Hayashida 2002/03/05 応援元店舗コード、応援元部署コード
    '実行
    'SQL文作成
    select case agintExeFlg
    case 0
        '登録
        apstrSQL = "INSERT INTO E_ｼﾌﾄ申請F (企業CD,社員CD,年月日,店舗CD,部署CD"
        apstrSQL = apstrSQL & ",勤務区分,出勤時間,退勤時間,理由,応援元店舗CD,応援元部署CD,ﾕｰｻﾞID,更新日付)VALUES("
        apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngSyainCd
        apstrSQL = apstrSQL & ",'" & agstrNengappi & "'," & aglngTenpoCd
        apstrSQL = apstrSQL & "," & aglngBusyoCd & "," & agintKinmuKbn
        apstrSQL = apstrSQL & ",'" & agstrSyukkin & "'" & ",'" & agstrTaikin & "'"
        apstrSQL = apstrSQL & ",'" & agstrRiyuu & "'"
        apstrSQL = apstrSQL & "," & aglngSyozokuTenpoCd & "," & aglngSyozokuBusyoCd
        apstrSQL = apstrSQL & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"
    case 1
        '更新
        apstrSQL = "UPDATE E_ｼﾌﾄ申請F SET"
        apstrSQL = apstrSQL & " 店舗CD=" & aglngTenpoCd
        apstrSQL = apstrSQL & ",部署CD=" & aglngBusyoCd
        apstrSQL = apstrSQL & ",勤務区分=" & agintKinmuKbn
        apstrSQL = apstrSQL & ",出勤時間='" & agstrSyukkin & "'"
        apstrSQL = apstrSQL & ",退勤時間='" & agstrTaikin & "'"
        apstrSQL = apstrSQL & ",理由='" & agstrRiyuu & "'"
        apstrSQL = apstrSQL & ",応援元店舗CD=" & aglngSyozokuTenpoCd
        apstrSQL = apstrSQL & ",応援元部署CD=" & aglngSyozokuBusyoCd
        apstrSQL = apstrSQL & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
        apstrSQL = apstrSQL & ",更新日付='" & cfSetDatetime() & "'"
        apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
        apstrSQL = apstrSQL & " AND 年月日='" & agstrNengappi & "'"
        apstrSQL = apstrSQL & " AND 出勤時間='" & agstrSyukkin_Key & "'"
    case 2
        '削除
        apstrSQL = "DELETE FROM E_ｼﾌﾄ申請F "
        apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
        apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
        apstrSQL = apstrSQL & " AND 年月日='" & agstrNengappi & "'"
        apstrSQL = apstrSQL & " AND 出勤時間='" & agstrSyukkin_Key & "'"
    end select

    objConn.execute apstrSQL,apintRecCont

    'ﾛｸﾞ出力
    if ERR.NUMBER = 0 then
        '実行成功
        call csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
    else
        '実行失敗
        call csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,false)

        select case agintExeFlg
        case 0
            '登録失敗
            call asErrorHTML(21)
        case 1
            '更新失敗
            call asErrorHTML(22)
        case 2
            '削除失敗
            call asErrorHTML(23)
        end select

        objconn.rollbacktrans

        'データベース接続解除
        call cfCloseDatabase
        exit function
    end if

    objconn.committrans

    'データベース接続解除
    call cfCloseDatabase

    afExecuteDone = true

end function

Sub asNyuuryokuHTML()
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 入力時ののHtml作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngIdx        'ループカウンタ
%>
<body onload="afSetDefaultValue();asCngSyainCd();">
    <center>
    <form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
        <table width="600px" align="center" border="1" cellspacing="0" cellpadding="0"
               bordercolor      ="<% = GE_TABLE_BORDERCOLOR %>"
               bordercolordark  ="<% = GE_TABLE_BORDERCOLORDARK %>"
               bordercolorlight ="<% = GE_TABLE_BORDERCOLORLIGHT %>">
<%' if agstrKensakuJyouken_Sel = "0" then %>
            <!--見出し部-->
            <tr height="18px">
<!-- 2002/03/04 Hayashida 入力部の変更 -S-               
				<td nowrap width="20%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">従業員</font></td>
                <td width="6%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">勤務区分</font></td>
                <td width="22%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">店舗名</font></td>
                <td width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">部署名</font></td>
                <td nowrap width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">出勤時間</font></td>
                <td nowrap width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">退勤時間</font></td>
  2002/03/04 Hayashida 入力部の変更 -S- -->
				<td nowrap width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">日</font></td>
				<td width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">従業員</font></td>
				<td width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">勤務区分</font></td>
				<td width="20%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
				<td nowrap width="20%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">部署名</font></td>
<%    if agintPhase = "0" then %>
                <td nowrap width="4%" align="left" rowspan="4" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input type="button" name="btnAdd" value="登録"
                    name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}"></td></tr>
<%    else %>
                <td nowrap width="4%" align="left" rowspan="4" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input type="button" name="btnUpd" value="更新"
                        name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
                    <input type="button" name="btnAdd" value="削除"
                        name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}"></td></tr>
<%    end if %>
           <tr height="18px">
<!-- 2002/03/04 Hayashida 入力部の変更 -S-               
					<td nowrap width="96%" colspan="6" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color=white>理由</font></td>
  2002/03/04 Hayashida 入力部の変更 -E- -->
				<td nowrap width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">出勤時間</font></td>
				<td width="16%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">退勤時間</font></td>
				<td nowrap width="45%" colspan="3" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color=white>理由</font></td>
			</tr>

            <tr height="20px">
<%    if agintPhase = "0" then %>
<!-- 日付 -->
                <td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=apCrtHtml_InputDay("selDay","lblYoubi","afGetYoubi();asCngSyainCd();")%></td>
<!-- 従業員 -->
                <td nowrap align="right" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selSyainCd" style="WIDTH:100%" size="1" onchange="asCngSyainCd();">
<%        call csMakeList(agstrSyainData,0,1,0,false,aglngSyainTotalData) %>
                    </select></td>
<%    else %>
<!-- 日付 -->
                <td nowrap align="Left" bgcolor="<% = GE_TABLE_FIELD %>"><label id="lblDay"></label></td>
<!-- 従業員 -->
                <input type="hidden" name="selSyainCd" value='<%=aglngSyainCd%>'>
                <td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>"><label id="lblSyainNm"></label></td>
<%    end if %>
<!-- 従業員 -->
<!-- 2002/03/04 Hayashida 入力部の変更 -S- -->
<%'    if agintPhase = "0" then  %>
<!--                <td nowrap align="right" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selSyainCd" style="WIDTH:100%" size="1" onchange="asCngSyainCd();">
<%'       call csMakeList(agstrSyainData,0,1,0,false,aglngSyainTotalData) %>
                    </select></td>
<%'    else %>
                <input type="hidden" name="selSyainCd" value='<%=aglngSyainCd%>'>
                <td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>"><label id="lblSyainNm"></label></td> -->
<%'    end if %>
<!-- 2002/03/04 Hayashida 入力部の変更 -E- -->
<!-- 勤務区分 -->
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputKinmuKbun("selKinmuKbn")%></td>
<!-- 店舗名 -->
                <td width="10%" align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selTenpoCd" style="WIDTH:100%" size="1">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",false,agintTenpoDataCnt) %>
                    </select></td>
<!-- 部署名 -->
                <td width="10%" align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selBusyoCd" style="WIDTH:100%" size="1">
<% call csMakeList(agstrBusyoDataTbl,0,1,"NOSELECT",false,agintBusyoDataCnt) %>
                    </select></td>
<!-- 2002/03/04 Hayashida 入力部の変更 -S- -->
<!-- 出勤時間 
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selSyukkinHH","selSyukkinNN")%></td>-->
<!-- 退勤時間 
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selTaikinHH","selTaikinNN")%></td>-->
<!-- 2002/03/04 Hayashida 入力部の変更 -E- -->
            <tr height="20px">
<!-- 出勤時間 -->
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selSyukkinHH","selSyukkinNN")%></td>
<!-- 退勤時間 -->
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selTaikinHH","selTaikinNN")%></td>
<!-- 理由 -->
                <td nowrap align="left" colspan="3" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input name="txtRiyuu" maxlength="50" style="width:100%"></td></tr>
<% 'ここ以降は使用しない Del 2002/03/04 Hayashida -S-
'	else %>
            <!--見出し部-->
<!--            <tr height="20px">
                <td nowrap width="10%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">日</font></td>
                <td width="6%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">勤務区分</font></td>
                <td width="24%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">店舗名</font></td>
                <td width="20%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">部署名</font></td>
                <td nowrap width="18%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">出勤時間</font></td>
                <td nowrap width="18%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color="white">退勤時間</font></td>
<%    if agintPhase = "0" then %>
                <td nowrap width="4%" align="left" rowspan="4" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input type="button" name="btnAdd" value="登録"
                    name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}"></td></tr>
<%    else %>
                <td nowrap width="4%" align="left" rowspan="4" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input type="button" name="btnUpd" value="更新"
                        name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
                    <input type="button" name="btnAdd" value="削除"
                        name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}"></td></tr>
<%    end if %>
            <tr height="20px">
                <td nowrap width="96%" colspan="6" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
                    <font color=white>理由</font></td>
            <tr height="20px">
<%    if agintPhase = "0" then %>
                <td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=apCrtHtml_InputDay("selDay","lblYoubi","afGetYoubi();asCngSyainCd();")%></td>
<%    else %>
                <td nowrap align="center"><label id="lblDay"></label></td>
<%    end if %>
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputKinmuKbun("selKinmuKbn")%></td>
                <td width="10%" align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selTenpoCd" style="WIDTH:100%" size="1">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",false,agintTenpoDataCnt) %>
                    </select></td>
                <td width="10%" align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <select name="selBusyoCd" style="WIDTH:100%" size="1">
<% call csMakeList(agstrBusyoDataTbl,0,1,"NOSELECT",false,agintBusyoDataCnt) %>
                    </select></td>
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selSyukkinHH","selSyukkinNN")%></td>
                <td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afCrtHtml_InputTime("selTaikinHH","selTaikinNN")%></td>
            <tr height="20px">
                <td nowrap align="left" colspan="6" bgcolor="<% = GE_TABLE_FIELD %>">
                    <input name="txtRiyuu" maxlength="50" style="width:100%"></td></tr>
            <input type="hidden" name="selSyainCd" value='<%=aglngSyainCd%>'>-->
<%' end if %>
        </table>
        <!--検索部の情報-->
        <input type="hidden" name="hidKbn" value="<%=agintKbn_Sel%>">                       <!--店舗区分-->
        <input type="hidden" name="selHyoujiKensuList"value="<%=agintKensu_Sel%>">          <!--表示件数-->
        <input type="hidden" name="hidKensakuHoukou">                                       <!--検索方向-->
        <input type="hidden" name="hidRcdNumber" value="<%=agintRcdNumber_Sel%>">           <!--表示データ先頭-->
<!--        <input type="hidden" name="radKensakuJyouken"value="<%=agstrKensakuJyouken_Sel%>">-->  <!--検索条件-->
        <input type="hidden" name="selYearFrom"value="<%=agstrYearFrom_Sel%>">              <!--対象年(From)-->
        <input type="hidden" name="selMonthFrom"value="<%=agstrMonthFrom_Sel%>">            <!--対象月(From)-->
        <input type="hidden" name="selDayFrom"value="<%=agstrDayFrom_Sel%>">                <!--対象日(From)-->
        <input type="hidden" name="selYearTo"value="<%=agstrYearTo_Sel%>">                  <!--対象年(To)-->
        <input type="hidden" name="selMonthTo"value="<%=agstrMonthTo_Sel%>">                <!--対象月(To)-->
        <input type="hidden" name="selDayTo"value="<%=agstrDayTo_Sel%>">                    <!--対象日(To)-->
        <input type="hidden" name="selTenpo"value="<%=aglngTenpo_Sel%>">                    <!--従業員-->
        <input type="hidden" name="radSyainKbn"value="<%=agintSyainKbn_Sel%>">              <!--従業員区分-->
        <input type="hidden" name="txtSyainCd"value="<%=aglngSyainCd_Sel%>">                <!--従業員-->
        <!--遷移元の情報-->
        <input type="hidden" name="hidNengappi" value="<%=agstrNengappi%>">                 <!--年月日-->
        <input type="hidden" name="hidYear" value="<%=agstrYear%>">                         <!--年-->
        <input type="hidden" name="hidMonth" value="<%=agstrMonth%>">                       <!--月-->
        <input type="hidden" name="hidDay" value="<%=agstrDay%>">                           <!--日-->
        <input type="hidden" name="hidSyainNm" value="<%=agstrSyainNm%>">                   <!--従業員名-->
        <input type="hidden" name="hidSyukkin_Key" value="<%=agstrSyukkin_Key%>">           <!--出勤時間（キー）-->
        <input type="hidden" name="hidPhase" value="<%=agintPhase%>">                       <!--フェイズ-->
        <input type="hidden" name="hidExeFlg" value="<%=agintExeFlg%>">                     <!--実行フラグ-->
		<!-- Ins Hayashida 2002/03/05 応援元店舗コード、応援元部署コード取得 -->
        <input type="hidden" name="hidMotoTenpo">						                    <!--応援元店舗コード-->
        <input type="hidden" name="hidMotoBusyo">										    <!--応援元部署コード-->
    </form>
    </center>
</body>

</html>

<script language="JavaScript">
<!--
var agstrOuenKbn = new Array();     //社員情報
<%
for aplngIdx = 0 to aglngSyainTotalData - 1
%>
    agstrOuenKbn[<%=aplngIdx%>] = new Array();
    agstrOuenKbn[<%=aplngIdx%>][0] = <%=agstrSyainData(COLIDX_OUENKBN,aplngIdx)%>;              //応援区分
    agstrOuenKbn[<%=aplngIdx%>][1] = <%=agstrSyainData(COLIDX_TENPOCD,aplngIdx)%>;              //店舗CD
    agstrOuenKbn[<%=aplngIdx%>][2] = <%=agstrSyainData(COLIDX_BUSYOCD,aplngIdx)%>;              //部署CD
    agstrOuenKbn[<%=aplngIdx%>][3] = "<%=agstrSyainData(COLIDX_SHINTENPO_KAISHI,aplngIdx)%>";   //新店舗開始日
    agstrOuenKbn[<%=aplngIdx%>][4] = <%=agstrSyainData(COLIDX_SHIN_TENPOCD,aplngIdx)%>;         //新部署CD
    agstrOuenKbn[<%=aplngIdx%>][5] = <%=agstrSyainData(COLIDX_SHIN_BUSYOCD,aplngIdx)%>;         //新店舗CD
<%
next
%>
-->
</script>
<%
end sub

Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
%>

<body onload="frmMeisai.submit();frmMeisai.action='update.asp';frmMeisai.target='fraUpdate';frmMeisai.submit();">
<!--<body onload="parent.fraMeisai.frmMeisai.submit();">-->
    <form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
        <!--検索部の情報-->
        <input type="hidden" name="hidKbn" value="<%=agintKbn_Sel%>">                       <!--店舗区分-->
        <input type="hidden" name="selHyoujiKensuList"value="<%=agintKensu_Sel%>">          <!--表示件数-->
        <input type="hidden" name="hidKensakuHoukou" value="0">                             <!--検索方向-->
        <input type="hidden" name="hidRcdNumber" value="<%=agintRcdNumber_Sel%>">           <!--表示データ先頭-->
<!--        <input type="hidden" name="radKensakuJyouken"value="<%=agstrKensakuJyouken_Sel%>">-->  <!--検索条件-->
        <input type="hidden" name="selYearFrom"value="<%=agstrYearFrom_Sel%>">              <!--対象年(From)-->
        <input type="hidden" name="selMonthFrom"value="<%=agstrMonthFrom_Sel%>">            <!--対象月(From)-->
        <input type="hidden" name="selDayFrom"value="<%=agstrDayFrom_Sel%>">                <!--対象日(From)-->
        <input type="hidden" name="selYearTo"value="<%=agstrYearTo_Sel%>">                  <!--対象年(To)-->
        <input type="hidden" name="selMonthTo"value="<%=agstrMonthTo_Sel%>">                <!--対象月(To)-->
        <input type="hidden" name="selDayTo"value="<%=agstrDayTo_Sel%>">                    <!--対象日(To)-->
        <input type="hidden" name="selTenpo"value="<%=aglngTenpo_Sel%>">                    <!--店舗-->
        <input type="hidden" name="radSyainKbn"value="<%=agintSyainKbn_Sel%>">              <!--従業員区分-->
        <input type="hidden" name="txtSyainCd"value="<%=aglngSyainCd_Sel%>">                <!--従業員-->
        <!--遷移元の情報-->
        <input type="hidden" name="hidNengappi" value=
            "<%=agstrYearFrom_Sel & "/" & agstrMonthFrom_Sel & "/" & agstrDayFrom_Sel%>">   <!--年月日-->
        <input type="hidden" name="hidYear" value="<%=agstrYearFrom_Sel%>">                 <!--年-->
        <input type="hidden" name="hidMonth" value="<%=agstrMonthFrom_Sel%>">               <!--月-->
        <input type="hidden" name="hidDay" value="<%=agstrDayFrom_Sel%>">                   <!--日-->
        <input type="hidden" name="selSyainCd" value="<%=aglngSyainCd_Sel%>">               <!--従業員コード-->
        <input type="hidden" name="hidSyainNm" value="">                                    <!--従業員名-->
        <input type="hidden" name="selKinmuKbn" value="2">                                  <!--勤務区分-->
        <input type="hidden" name="selTenpoCd" value="<%=aglngTenpo_Sel%>">                 <!--店舗コード-->
        <input type="hidden" name="selBusyoCd" value="">                                    <!--部署コード-->
        <input type="hidden" name="selSyukkinHH" value="">                                  <!--出勤時間HH-->
        <input type="hidden" name="selSyukkinNN" value="">                                  <!--出勤時間NN-->
        <input type="hidden" name="selTaikinHH" value="">                                   <!--退勤時間HH-->
        <input type="hidden" name="selTaikinNN" value="">                                   <!--退勤時間NN-->
        <input type="hidden" name="txtRiyuu" value="">                                      <!--理由-->
        <input type="hidden" name="hidPhase" value="0">                                     <!--フェイズ-->
        <input type="hidden" name="hidExeFlg" value="99">                                   <!--実行フラグ-->
    </form>
</body>
</html>

<%
End Sub

function afJyuufukuChk()
'************************************************************************
'*  関数名　　: function afJyuufukuChk()
'*  版数　　　: 001
'*  機能概要　: 勤務時間の重複チェック
'*  引数　　　: なし
'*  戻り値　　: True:エラーなし、False:エラー
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL        'SQL
    Dim aplngIdx        'ループカウンタ
    Dim aplngIdx2       'ループカウンタ
    Dim apstrDataTbl()  'E_ｼﾌﾄ申請F 取得データ
    Dim aplngDataCnt    'E_ｼﾌﾄ申請F 取得データ件数
    Dim aplngTime(95)   '重複チェック用時間配列
    Dim apstrSyukkin    '出勤時間
    Dim apstrTaikin     '退勤時間

    afJyuufukuChk = false

    '同一キー存在チェック
    apstrSQL = "SELECT 勤務区分,出勤時間,退勤時間 FROM E_ｼﾌﾄ申請F"
    apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
    apstrSQL = apstrSQL & " AND 社員CD=" & aglngSyainCd
    apstrSQL = apstrSQL & " AND 年月日='" & agstrNengappi & "'"
    apstrSQL = apstrSQL & " AND 出勤時間<>'" & agstrSyukkin_Key & "'"

    select case cfMkArraySearchData(apstrSQL,aplngDataCnt,apstrDataTbl,false)
    case SQL_SUCCESS
    case SQL_DATA_NONE
    '検索データ無し
        afJyuufukuChk = true
        exit function
    case SQL_NG
    'エラー
        call asErrorHTML(99)
        exit function
    end select

    '初期化
    for aplngIdx = 0 to 95
        aplngTime(aplngIdx) = 0
    next

    '既存データの勤務時間表を作成
    for aplngIdx = 0 to aplngDataCnt -1

        '休暇のデータが登録済みでないかチェック
        agintExistKinmuKbn = cint(apstrDataTbl(0,aplngIdx))
        if agintExistKinmuKbn <> agintKinmuKbn then
            call asErrorHTML(8)
            exit function
        end if

        apstrSyukkin = cdate(apstrDataTbl(1,aplngIdx)) / cdate("15分")
        apstrTaikin = cdate(apstrDataTbl(2,aplngIdx)) / cdate("15分")

        if apstrSyukkin <= apstrTaikin then
            for aplngIdx2 = apstrSyukkin to apstrTaikin - 1
                aplngTime(aplngIdx2) = 1
            next
        else
            for aplngIdx2 = apstrSyukkin to 95
                aplngTime(aplngIdx2) = 1
            next
            for aplngIdx2 = 0 to apstrTaikin
                aplngTime(aplngIdx2) = 1
            next
        end if

    next

    '既存データと重複していないか
    apstrSyukkin = cdate(agstrSyukkin) / cdate("15分")
    apstrTaikin = cdate(agstrTaikin) / cdate("15分")

    if apstrSyukkin <= apstrTaikin then
        for aplngIdx2 = apstrSyukkin to apstrTaikin - 1
            if aplngTime(aplngIdx2) = 1 then
                '勤務時間重複エラー
                call asErrorHTML(7)
                exit function
            end if
        next
    else
        for aplngIdx2 = apstrSyukkin to 95
            if aplngTime(aplngIdx2) = 1 then
                '勤務時間重複エラー
                call asErrorHTML(7)
                exit function
            end if
        next
        for aplngIdx2 = 0 to apstrTaikin
            if aplngTime(aplngIdx2) = 1 then
                '勤務時間重複エラー
                call asErrorHTML(7)
                exit function
            end if
        next
    end if

    afJyuufukuChk = true

end function

function afCrtHtml_InputKinmuKbun(apObj)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 勤務区分入力部のHtml作成
'*  引数　　　: ByVal apObj 勤務区分のオブジェクト名
'*  戻り値　　: 勤務区分入力部のHtml
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrHtml       'HTML文

    afCrtHtml_InputKinmuKbun = ""

    apstrHtml = "<select name='" & apObj & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='asCngSyainCd()'>" & vbCrlf
    apstrHtml = apstrHtml & "    <option value='0'>出勤</option>" & vbCrlf
    apstrHtml = apstrHtml & "    <option value='2'>欠勤</option>" & vbCrlf

'---- 2002/03/04 Hayashida 勤務区分を2つに変更 -S-

'    apstrHtml = apstrHtml & "    <option value='0'>通常</option>" & vbCrlf
'    apstrHtml = apstrHtml & "    <option value='1'>休出</option>" & vbCrlf
'    apstrHtml = apstrHtml & "    <option value='3'>有給</option>" & vbCrlf
'    apstrHtml = apstrHtml & "    <option value='4'>代休</option>" & vbCrlf

'---- 2002/03/04 Hayashida 勤務区分を2つに変更 -E-

    apstrHtml = apstrHtml & "</select>" & vbCrlf

    afCrtHtml_InputKinmuKbun = apstrHtml

end function

function afGetKinmuKbn(apintKbn)
'************************************************************************
'*  関数名　　: function afGetKinmuKbn(apintKbn)
'*  版数　　　: 001
'*  機能概要　: 勤務区分（日本語）を取得
'*  引数　　　: 勤務区分（数値）
'*  戻り値　　: 勤務区分（日本語）
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************

    afGetKinmuKbn = ""

'---- 2002/03/04 Hayashida 勤務区分を2つに変更 -S-

	if cint(apintKbn) = 0 then
		afGetKinmuKbn = "出勤"
	else
		afGetKinmuKbn = "欠勤"
	end if

'    select case cint(apintKbn)
'    case 0
'        afGetKinmuKbn = "通常"
'    case 1
'        afGetKinmuKbn = "休出"
'    case 2
'        afGetKinmuKbn = "公休"
'    case 3
'        afGetKinmuKbn = "有給"
'    case 4
'        afGetKinmuKbn = "代休"
'    case 5
'        afGetKinmuKbn = "欠勤"
'    case 6
'        afGetKinmuKbn = "忌引"
'    end select

'---- 2002/03/04 Hayashida 勤務区分を2つに変更 -E-

end function

function afCrtHtml_InputTime(apObjHH,apObjNN)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputTime()
'*  版数　　　: 001
'*  機能概要　: 時間入力部のHtml作成
'*  引数　　　: ByVal apObjHH 時のオブジェクト名
'*  　　　　　: ByVal apObjNN 分のオブジェクト名
'*  戻り値　　: 時間入力部のHtml
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrHtml       'HTML文
    Dim aplngIdx        'ループカウンタ

    afCrtHtml_InputTime = ""

    '時
    apstrHtml = apstrHtml & "<select name='" & apObjHH & "' size='1' style='HEIGHT: 20px; WIDTH: 40px'>" & vbCrlf
    apstrHtml = apstrHtml & "    <option value=''></option>" & vbCrlf
    for aplngIdx = 0 to 23
        aplngIdx = cfZeroFmt(aplngIdx,2)
        apstrHtml = apstrHtml & "    <option value='" & aplngIdx & "'>" &  aplngIdx & "</option>" & vbCrlf
    next
    apstrHtml = apstrHtml & "</select>時" & vbCrlf
    '分
    apstrHtml = apstrHtml & "<select name='" & apObjNN & "' size='1' style='HEIGHT: 20px; WIDTH: 40px'>" & vbCrlf
    apstrHtml = apstrHtml & "    <option value=''></option>" & vbCrlf
    for aplngIdx = 0 to 45 step 15
        aplngIdx = cfZeroFmt(aplngIdx,2)
        apstrHtml = apstrHtml & "    <option value='" & aplngIdx & "'>" &  aplngIdx & "</option>" & vbCrlf
    next
    apstrHtml = apstrHtml & "</select>分" & vbCrlf

    afCrtHtml_InputTime = apstrHtml

end function

function apCrtHtml_InputDay(apstrDate,apstrYoubi,apstrGetYoubi)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputTime()
'*  版数　　　: 001
'*  機能概要　: 日入力部のHtml作成
'*  引数　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日表示関数名
'*  戻り値　　: 日入力部のHtml
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrHtml       'HTML文
    Dim aplngIdx        'ループカウンタ

    apCrtHtml_InputDay = ""

    '日
    apstrHtml = apstrHtml & "<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & "'>" & vbCrlf
    for aplngIdx = 1 to 31
        apstrHtml = apstrHtml & "    <option value='" & right("00" & aplngIdx,2) & "'>" & aplngIdx & "</option>" & vbCrlf
    next
    apstrHtml = apstrHtml & "</select>" & vbCrlf
    '曜日
    apstrHtml = apstrHtml & "<font id='" & apstrYoubi & "'></font>" & vbCrlf

    apCrtHtml_InputDay = apstrHtml

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError)
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrMsg  'エラーメッセージ

    'エラー分別
    select case apintError
    case 0
        apstrMsg = "該当する社員が存在しませんでした"
    case 1
        apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
    case 2
        apstrMsg = "部署マスタに必要なデータが存在しませんでした"
    case 3,4
        apstrMsg = "「" & agstrDate & "」の勤務区分が出勤ではありません"
    case 5
        apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
        apstrMsg = apstrMsg & "年月日「" & agstrNengappi & "」は既に登録済みです"
    case 6
        apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
        apstrMsg = apstrMsg & "年月日「" & agstrNengappi & "」はデータが削除されています"
    case 7
        apstrMsg = "勤務時間が重複しています"
    case 8
        apstrMsg = afGetKinmuKbn(agintExistKinmuKbn) & "で既に登録済みです"
    case 9
        apstrMsg = "入社年月日前のデータは入力できません"
    case 10
        apstrMsg = "既に退職している社員です"
    case 11
        apstrMsg = "登録に失敗しました"
    case 12
        apstrMsg = "更新に失敗しました"
    case 13
        apstrMsg = "削除に失敗しました"
    case 99
        apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

%>

    <body>
    <center>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
    </td></tr>
    </table>
    </center>

    </body>
    </html>

<%
end sub
%>
<script language="JavaScript">
<!--

// 初期値設定
function afSetDefaultValue()
{
<%' if agstrKensakuJyouken_Sel = "0" then %>
<%    if agintPhase = "1" then %>
        lblSyainNm.innerText = "<%=agstrSyainNm%>";                         //社員名
<%    end if %>
<%' else %>
<%    if agintPhase = "0" then %>
        document.frmNyuryoku.selDay.value
            = "<%=Right("00" & DatePart("d",agstrNengappi),2)%>";           //日
        afGetYoubi();
<%    else %>
        lblDay.innerText = "<%=DatePart("d",agstrNengappi) & "日(" & weekdayname(weekday(agstrNengappi),true) & ")"%>";           //日
<%    end if %>
<%' end if %>
    document.frmNyuryoku.selKinmuKbn.value = "<%=agintKinmuKbn%>";          //勤務区分
<%if aglngTenpoCd <> "" and aglngTenpoCd <> "NOSELECT" then %>
        document.frmNyuryoku.selTenpoCd.value = "<%=aglngTenpoCd%>";        //店舗コード
<% end if %>
<%if aglngBusyoCd <> "" then %>
        document.frmNyuryoku.selBusyoCd.value = "<%=aglngBusyoCd%>";        //部署コード
<% end if %>
    document.frmNyuryoku.selSyukkinHH.value = "<%=aglngSyukkinHH%>";        //出勤時間(HH)
    document.frmNyuryoku.selSyukkinNN.value = "<%=aglngSyukkinNN%>";        //出勤時間(NN)
    document.frmNyuryoku.selTaikinHH.value = "<%=aglngTaikinHH%>";          //退勤時間(HH)
    document.frmNyuryoku.selTaikinNN.value = "<%=aglngTaikinNN%>";          //退勤時間(NN)
    document.frmNyuryoku.txtRiyuu.value = "<%=agstrRiyuu%>";                //理由

<% if agintPhase = 0 then %>
<%'     if agstrKensakuJyouken_Sel = 0 then %>
    document.frmNyuryoku.selSyainCd.focus();
<%'     else %>
    document.frmNyuryoku.selDay.focus();
<%'     end if %>
<% else %>
    document.frmNyuryoku.selKinmuKbn.focus();
<% end if %>

    //検索ボタンのdisabledを解除
    parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
}

//社員選択時
function asCngSyainCd()
{
    var aplngSelectIdx = 0
    var xYear;
    var xMonth;
    var xDay;
    var xDate;

<% 'if agintPhase = 0 and agstrKensakuJyouken_Sel = 0 then
	if agintPhase = 0 then %>
		aplngSelectIdx = document.frmNyuryoku.selSyainCd.selectedIndex;
<%  end if %>

<%' if agstrKensakuJyouken_Sel = "1" then %>
<%    if agintPhase = "0" then %>
		xDay = document.frmNyuryoku.selDay.value;
<%    else %>
		xDay = "<%=Right("00" & DatePart("d",agstrNengappi),2)%>";
<%    end if %>
    if (xDay < <%=agstrDayFrom_Sel%>){
        if (<%=agstrMonthFrom_Sel%> == 12) {
            xYear = "<%=cint(agstrYearFrom_Sel)+1%>";
            xMonth = "01";
        }else{
            xYear = "<%=agstrYearFrom_Sel%>";
            xMonth = "<%=right("00"&cint(agstrMonthFrom_Sel)+1,2)%>";
        }
    }else{
        xYear = "<%=agstrYearFrom_Sel%>";
        xMonth = "<%=agstrMonthFrom_Sel%>";
    }
    xDate = xYear + "/" + xMonth + "/" + xDay;


    //店舗、部署の初期値設定
<%    if agintPhase = "1" then %>
	if (document.frmNyuryoku.selKinmuKbn.value == 0){
		document.frmNyuryoku.selTenpoCd.value = <%=aglngTenpoCd%>;
		document.frmNyuryoku.selBusyoCd.value = <%=aglngBusyoCd%>;
	}else{
		if (agstrOuenKbn[aplngSelectIdx][3] > xDate){
		    document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][1]
		    document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][2]
		}else{
		    document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][4]
		    document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][5]
		}
	}
<%    else %>
	if (agstrOuenKbn[aplngSelectIdx][3] > xDate){
	    document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][1]
	    document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][2]
	}else{
	    document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][4]
	    document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][5]
	}
<%    end if %>

<%' else %>
/*    if (agstrOuenKbn[aplngSelectIdx][3] > "<%=agstrDateFrom%>"){
        document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][1]
        document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][2]
    }else{
        document.frmNyuryoku.selTenpoCd.value = agstrOuenKbn[aplngSelectIdx][4]
        document.frmNyuryoku.selBusyoCd.value = agstrOuenKbn[aplngSelectIdx][5]
    }*/
<%' end if %>

    //応援区分が無か、勤務区分が休みの場合は
    if (agstrOuenKbn[aplngSelectIdx][0] == 0 ||
        document.frmNyuryoku.selKinmuKbn.value > 0){
    //自店舗固定
        document.frmNyuryoku.selTenpoCd.disabled = true;
        document.frmNyuryoku.selBusyoCd.disabled = true;
    }else{
    //選択可
        document.frmNyuryoku.selTenpoCd.disabled = false;
        document.frmNyuryoku.selBusyoCd.disabled = false;
    }
}

//曜日取得
function afGetYoubi()
{
    var xYear;
    var xMonth;
    var xDay = document.frmNyuryoku.selDay.value;
    var xDate;
    var chkMonth;
    var daynum

    if (xDay < <%=agstrDayFrom_Sel%>){
        if (<%=agstrMonthFrom_Sel%> == 12) {
            xYear = <%=cint(agstrYearFrom_Sel)+1%>;
            xMonth = 1;
        }else{
            xYear = <%=agstrYearFrom_Sel%>;
            xMonth = <%=cint(agstrMonthFrom_Sel)+1%>;
        }
    }else{
        xYear = <%=agstrYearFrom_Sel%>;
        xMonth = <%=agstrMonthFrom_Sel%>;
    }
    xDate = new Date(xYear,xMonth-1,xDay);

    chkMonth = xDate.getMonth();
    if (xMonth - 1 != chkMonth){
        lblYoubi.innerText="　　";
        return false;
    }
    daynum = xDate.getDay();
    if (daynum == 0){
        lblYoubi.innerText="(日)";
        return true;
    }
    if (daynum == 1){
        lblYoubi.innerText="(月)";
        return true;
    }
    if (daynum == 2){
        lblYoubi.innerText="(火)";
        return true;
    }
    if (daynum == 3){
        lblYoubi.innerText="(水)";
        return true;
    }
    if (daynum == 4){
        lblYoubi.innerText="(木)";
        return true;
    }
    if (daynum == 5){
        lblYoubi.innerText="(金)";
        return true;
    }
    if (daynum == 6){
        lblYoubi.innerText="(土)";
        return true;
    }
}

//登録ボタン押下時データ処理
function afTourokuChk()
{
	
    //実行前当チェック
    if (afErrorChk()==false){return false};
    //登録確認
    <%
    'if agstrKensakuJyouken_Sel = "0" then
    '    csAskAdd "document.frmNyuryoku.selSyainCd"
    'else
        csAskAdd "document.frmNyuryoku.selDay"
    'end if
    %>
    //値を取得
    document.frmNyuryoku.hidPhase.value=0;
    document.frmNyuryoku.hidExeFlg.value=0;

	//応援元店舗・部署をゲット
    if (afTenpoSet()==false){return false};

    //非活性の項目を活性に(値が取得できなくなる為)
    asCngEnable();
    return true;
}
//更新ボタン押下時データ処理
function afKousinChk()
{
    //実行前当チェック
    if (afErrorChk()==false){return false};
    //更新確認
    <% csAskEdit "document.frmNyuryoku.selKinmuKbn" %>
    //値を取得
    document.frmNyuryoku.hidPhase.value=0;
    document.frmNyuryoku.hidExeFlg.value=1;

	//応援元店舗・部署をゲット
    if (afTenpoSet()==false){return false};

    //非活性の項目を活性に(値が取得できなくなる為)
    asCngEnable();
    return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{
    //削除確認
    <% csAskDel "document.frmNyuryoku.selKinmuKbn" %>
    //値を取得
    document.frmNyuryoku.hidPhase.value=0;
    document.frmNyuryoku.hidExeFlg.value=2;
    //非活性の項目を活性に(値が取得できなくなる為)
    asCngEnable();
    return true;
}

//Ins Hayashida 2002/03/05 応援元店舗コード、応援元部署コードを取得
function afTenpoSet()
{
    var xYear;
    var xMonth;
    var xDay;
    var xDate;
    var xSelect;
    
	//選択された日付
<%	if agintPhase = "0" then %>
		xDay = document.frmNyuryoku.selDay.value;
<%  else %>
		xDay = "<%=Right("00" & DatePart("d",agstrNengappi),2)%>";
<%  end if %>

    if (xDay < <%=agstrDayFrom_Sel%>){
        if (<%=agstrMonthFrom_Sel%> == 12) {
            xYear = "<%=cint(agstrYearFrom_Sel)+1%>";
            xMonth = "01";
        }else{
            xYear = "<%=agstrYearFrom_Sel%>";
            xMonth = "<%=right("00"&cint(agstrMonthFrom_Sel)+1,2)%>";
        }
    }else{
        xYear = "<%=agstrYearFrom_Sel%>";
        xMonth = "<%=agstrMonthFrom_Sel%>";
    }
	//選択された年月日
    xDate = xYear + "/" + xMonth + "/" + xDay;

	//配列用インデックスを獲得
<%	if agintPhase = "0" then %>
		xSelect=document.frmNyuryoku.selSyainCd.selectedIndex;
<%  else %>
		xSelect=0;
<%  end if %>

	//新店舗開始日より店舗・部署をセット
    if (agstrOuenKbn[xSelect][3] > xDate){
		document.frmNyuryoku.hidMotoTenpo.value=agstrOuenKbn[xSelect][1];
		document.frmNyuryoku.hidMotoBusyo.value=agstrOuenKbn[xSelect][2];
	}else{
		document.frmNyuryoku.hidMotoTenpo.value=agstrOuenKbn[xSelect][4];
		document.frmNyuryoku.hidMotoBusyo.value=agstrOuenKbn[xSelect][5];
	}

    return true;
}

//日付妥当チェック
function afErrorChk()
{
    var apintKinmuKbn = document.frmNyuryoku.selKinmuKbn.value;     //勤務区分
    var apstrSyukkinHH = document.frmNyuryoku.selSyukkinHH.value;   //出勤時間(HH)
    var apstrSyukkinNN = document.frmNyuryoku.selSyukkinNN.value;   //出勤時間(MM)
    var apstrTaikinHH = document.frmNyuryoku.selTaikinHH.value;     //退勤時間(HH)
    var apstrTaikinNN = document.frmNyuryoku.selTaikinNN.value;     //退勤時間(MM)

    //勤務区分と時間の相関チェック
    if (apintKinmuKbn == 0 || apintKinmuKbn == 1){
        //勤務区分が「0:通常」｢1:休出」の場合は時間の入力が必要
        if (apstrSyukkinHH == "" || apstrSyukkinNN == ""){
            alert("時間が入力されていません");
            document.frmNyuryoku.selSyukkinHH.focus();
            return false;
        }
        if (apstrTaikinHH == "" || apstrTaikinNN == ""){
            alert("時間が入力されていません");
            document.frmNyuryoku.selTaikinHH.focus();
            return false;
        }
    }else{
        //勤務区分が「0:通常」｢1:休出」以外の場合は時間の入力が不要
        if (apstrSyukkinHH != "" || apstrSyukkinNN != ""){
            alert("時間の入力は不要です");
            document.frmNyuryoku.selSyukkinHH.focus();
            return false;
        }
        if (apstrTaikinHH != "" || apstrTaikinNN != ""){
            alert("時間の入力は不要です");
            document.frmNyuryoku.selTaikinHH.focus();
            return false;
        }
    }

    //理由　桁数チェック
    if (afChkLength(frmNyuryoku.txtRiyuu)==false){return false;}
    //理由　SQLチェック
    if (afChkSQL(frmNyuryoku.txtRiyuu)==false){return false;}

// Del 2002/03/04 Hayashida
<%' if agstrKensakuJyouken_Sel = "1" and agintPhase = 0 then %>
<% if agintPhase = 0 then %>
    var xYear;
    var xMonth;
    var xDay = document.frmNyuryoku.selDay.value;
    var xDate;
    var xDateFrom = "<%=agstrYearFrom_Sel & "/" & agstrMonthFrom_Sel & "/" & agstrDayFrom_Sel%>";
    var xDateTo = "<%=agstrYearTo_Sel & "/" & agstrMonthTo_Sel & "/" & agstrDayTo_Sel%>";
    var chkMonth;

    // 日付の妥当性チェック
    if (xDay < <%=agstrDayFrom_Sel%>){
        if (<%=agstrMonthFrom_Sel%> == 12) {
            xYear = "<%=cint(agstrYearFrom_Sel)+1%>";
            xMonth = "01";
        }else{
            xYear = "<%=agstrYearFrom_Sel%>";
            xMonth = "<%=right("00"&cint(agstrMonthFrom_Sel)+1,2)%>";
        }
    }else{
        xYear = "<%=agstrYearFrom_Sel%>";
        xMonth = "<%=agstrMonthFrom_Sel%>";
    }

    document.frmNyuryoku.hidYear.value = xYear;
    document.frmNyuryoku.hidMonth.value = xMonth;

    xDate = new Date(xYear,xMonth-1,xDay);
    chkMonth = xDate.getMonth();
    if (xMonth-1 != chkMonth){
        alert("日付の設定が誤っています");
        document.frmNyuryoku.selDay.focus();
        return false;
    }

    xDate = xYear + "/" + xMonth + "/" + xDay;
    if (xDate < xDateFrom ||
        xDate > xDateTo){
        alert("日付の設定が指定範囲外です");
        document.frmNyuryoku.selDay.focus();
        return false;
    }

    document.frmNyuryoku.hidNengappi.value = xDate;

<% end if %>

    return true;
}
//桁数チェック
function afChkLength(obj)
{
    <% csChkLength "obj","50" %>
}
//SQLチェック
function afChkSQL(obj)
{
    <% csChkSQL "obj" %>
}
//非活性の項目を活性に
function asCngEnable()
{
    //非活性の項目を活性に(値が取得できなくなる為)
    if (document.frmNyuryoku.selTenpoCd.disabled == true){
    //無
        document.frmNyuryoku.selTenpoCd.style.color = "gray";
        document.frmNyuryoku.selTenpoCd.disabled = false;
        document.frmNyuryoku.selBusyoCd.style.color = "gray";
        document.frmNyuryoku.selBusyoCd.disabled = false;
    }
}
-->
</script>
