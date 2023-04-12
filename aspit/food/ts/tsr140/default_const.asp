<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.11  No.453 納品明細書の保持期間の延長対応 by 吉田
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TS_CSS '画面に合わせて'
    apstrProgramCss = "../tsr140/default.css?20141211a"
    apstrProgramJs  = "../tsr140/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "納品/返品明細書"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18010
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面
Const P_CON_COL_KIGYO_DENPYO_NO   = 2    '-- 企業伝票番号

'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE      = 103       '仕入先マスタが登録されていません。
'TODO: 2023/04/11 以下1行追加（このコメントは削除します）　【処理内容：結果コードの設定】？？？数値は必要？？？
Const P_CON_RESULT_CODE_SANSHOUKIKAN_GAI            = 104       '参照期間外です。<br>yyyy/mm/dd以降のデータが参照可能です。

'【区分値】
Const P_CON_SEISIKI_MEISHO     = 1  '正式名称 
Const P_CON_RYAKUSHO           = 2  '略称

'【出力形式】
Const P_CON_OUTPUT_METHOD_TANPYO  = 0   '単票
Const P_CON_OUTPUT_METHOD_ICHIRAN = 1   '一覧

'【表示条件】
Const P_CON_OUTPUT_CONDITION_SUBJECTS = 0   '科目計出力
Const P_CON_OUTPUT_CONDITION_TOTAL    = 1   '総計出力

'【控え出力方法】
Const P_CON_AHEAD_EVERY = 0     '伝票毎
Const P_CON_AHEAD_END   = 1     '伝票毎

'【出力対象】
Const P_CON_OUTPUT_TARGET_REPORT = 0    '納品明細書
Const P_CON_OUTPUT_TARGET_AHEAD  = 1    '納品明細書(控)

'【伝票番号】
Const P_CON_DENPYO_VALUE  = 0	'値指定
Const P_CON_DENPYO_VALUES = 1	'複数指定
Const P_CON_DENPYO_RANGE  = 2	'範囲指定

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
'TODO:★P_CON_MIN_YEARに対し、共通関数を用いて参照期間の年を設定する。【17行追加】（このコメントは削除します）
'TODO:kensaku_vbs.aspに記述した参照日取得の処理で取得した参照年度を代入したいが、kensaku_vbs.aspより先に処理が走ってしまうため処理を記述。※ここはSQLNG（このコメントは削除します）
Dim xResultCode
Dim xReferLimitDate
xResultCode = cfGetReferLimitDateByKey_ForKigyoUser("SAMPLE", xReferLimitDate)
Select Case xResultCode
Case SQL_SUCCESS
    'ＯＫ
    P_CON_MIN_YEAR = xReferLimitDate.LimitNendo
    Call csWriteDebugLog("sample", "参照下限期間年度＝" & xReferLimitDate.LimitNendo)
Case Else
    'SQL_NG
    If cfSystemRetryPossible(xResultCode) Then
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Else
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
End Select

'TODO:P_CON_MIN_YEARに対するコメントアウトは最終的に処理ごと削除します（このコメントは削除します）
'P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100
        
'処理対象テーブル区分
Const P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE = 1 '[SVS_納品明細書]など
Const P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE  = 2 '[SVS_納品明細書k]など
Const P_CON_SHORI_TARGET_TABLE_4DENPYO       = 3 '[SVS_納品明細書4伝票k]など

'仕入日検索モード(aplngShiirebiSearchMode)
Const P_CON_SHIIREBI_SEARCH_MODE_NONE          = 0 '対象なし
Const P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE = 1 '軽減税率より前
Const P_CON_SHIIREBI_SEARCH_MODE_AFTER_REDUCE  = 2 '軽減税率以降
Const P_CON_SHIIREBI_SEARCH_MODE_BOTH          = 3 '軽減税率を跨ぐ

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH

'【SVS_納品明細書4伝票k.表示ﾌﾗｸﾞ】
Const P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM                    = 0     '伝票計
Const P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI                       = 1     '明細
Const P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_KAMOKUSUM          = 2     '科目計前の空行
Const P_CON_WK_NOHINMEISAI_DISPFLG_KAMOKUSUM                    = 3     '科目計
Const P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_ALLSUM             = 4     '総合計前の空行
Const P_CON_WK_NOHINMEISAI_DISPFLG_SUM_1                        = 5     '合計行1
Const P_CON_WK_NOHINMEISAI_DISPFLG_SUM_2                        = 6     '合計行2
Const P_CON_WK_NOHINMEISAI_DISPFLG_ALLSUM                       = 7     '総合計

%>
