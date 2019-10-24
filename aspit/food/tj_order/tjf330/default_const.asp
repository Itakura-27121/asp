<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Dim apblnIsShiire                           '仕入先ユーザログインの場合True
Dim apblnIsTenpo                            '店舗ユーザログインの場合True
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

    apstrProgramCss = "../tjf330/default.css?20141211e"
    apstrProgramJs  = "../tjf330/default.js?20141211b"
    apblnIsShiire   = (apstrWkComType = CON_SIIRE)
    apblnIsTenpo    = (apstrWkComType = CON_TENPO)
    
    
    If apstrWkComType = CON_SIIRE Then
        apstrSystemCss = TJ_CSS '画面に合わせて'
    Else
        apstrSystemCss = TH_CSS '画面に合わせて'
    End If

'【タイトル】
Const P_CON_TITLE_BROWSER = "登録依頼一覧（食材・見積）"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10008
Const P_CON_SUB_TITLE_NO = 0

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim aplngMstReferType
aplngMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_ONLY_TENPO            = 0    '店舗のみ
Const P_CON_ONLY_KIGYO            = 1    '企業のみ
Const P_CON_NOT_REFER_TORIHIKI    = 0    '取引設定参照なし

Const P_CON_SHORI_MODE_SYOKUZAI_TOUROKU = 1 '食材登録依頼
Const P_CON_SHORI_MODE_MITSUMORI        = 2 '見積依頼

'【仕入先リスト絞り込み】
Dim aplngShiiresakiListWhere

If apblnIsTenpo Then
    aplngShiiresakiListWhere = P_CON_ONLY_TENPO
Else
    aplngShiiresakiListWhere = P_CON_ONLY_KIGYO
End If

'【依頼取消モード】
Const P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_SHOKUZAI  = 1 '食材登録依頼(仕入先) 
Const P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_MITSUMORI = 2 '見積依頼(仕入先)
Const P_CON_IRAI_TORIKESHI_MODE_KIGYO_SHOKUZAI       = 3 '食材登録依頼(本部) 
Const P_CON_IRAI_TORIKESHI_MODE_KIGYO_MITSUMORI      = 4 '見積依頼(本部)
Const P_CON_IRAI_TORIKESHI_MODE_TENPO_SHOKUZAI       = 5 '食材登録依頼(店舗)
Const P_CON_IRAI_TORIKESHI_MODE_TENPO_MITSUMORI      = 6 '見積依頼(店舗)

'【依頼取消ボタン】
Const P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE         = 1 '実行ボタン
Const P_CON_IRAI_TORIKESHI_BUTTON_SHONIN          = 2 '承認ボタン
Const P_CON_IRAI_TORIKESHI_BUTTON_REJECT          = 3 '却下ボタン
Const P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI   = 4 '依頼取消ボタン

'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE             = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE             = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE       = 103       '受注基本マスタが登録されていません。
Const P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK = 104       '単価変更無し一括回答時、実行前チェック。
Const P_CON_RESULT_CODE_TARGET_KIGYO_NONE             = 105       'ソフトメリット連携の対象企業がありません。
Const P_CON_RESULT_CODE_TARGET_NONE                   = 106       '対象企業ではありません。
Const P_CON_RESULT_CODE_SHIIRESAKI_NONE               = 107       '仕入先マスタが登録されていません。
Const P_CON_RESULT_CODE_IRAI_TORIKESHI_EXECUTE        = 108      '依頼取消の実行が正しく行われました。
Const P_CON_RESULT_CODE_IRAI_TORIKESHI_SHONIN         = 109       '依頼取消の承認が正しく行われました。
Const P_CON_RESULT_CODE_IRAI_TORIKESHI_REJECT         = 110       '依頼取消の却下が正しく行われました。

    
'【ﾒｯｾｰｼﾞ】

Const P_CON_MESSAGE_SHOKUZAI_CODE_DUPLICATE = "単価変更無し一括回答は、一つの食材について一つのみ選択してください。<br>複数選択されている企業食材コード：{0}"
Const P_CON_MESSAGE_FUTUREDATE_CONFIG       = "登録済の新単価開始日が未来の日付で、まだ適用されていないため、単価変更無し一括回答をできません。<br>一括回答できない企業食材コード：{0}"
Const P_CON_MESSAGE_PASTDATE_CHECK          = "選択された食材の新単価開始日が、登録済の新単価開始日以前の日付であるため、単価変更無し一括回答をできません。<br>一括回答できない企業食材コード：{0}"
Const P_CON_MESSAGE_AFTER_IRAI_TORIKESHI    = "<br>内容を確認するには、再度検索実行を押してください。"

'【区分値】



'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
Dim P_CON_MAX_YEAR_KAITOU
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = Year(Now)
P_CON_MAX_YEAR_KAITOU = (Year(Now)+1)
'最大明細表示レコード件数
Const P_CON_MAX_RECORD_NUMBER = 5000
Const P_CON_RESULT_MAX_RECORD_NUMBER_OVER = 5
'コメント最大値
Const P_CON_INPUT_COMMENT_LIMIT = 200

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    If apstrWkComType = CON_SIIRE Then
        P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ
        P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ
    Else
        P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH
        P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH
    End If

'種別ラジオボタン用定数
Const P_CON_ENTRY_TYPE_SHOKUZAI         = 1 '食材登録依頼
Const P_CON_ENTRY_TYPE_MITSUMORI        = 2 '見積依頼
Const P_CON_ENTRY_TYPE_ALL              = 3 '全て
    
'日付指定ラジオボタン用定数
Const P_CON_DATE_SHITEI_NOTHING         = 1 '指定無し
Const P_CON_DATE_SHITEI_MULTIPLE        = 2 '範囲指定

'対象指定ラジオボタン用定数
Const P_CON_TARGET_SHORI_NOT_COMPLETE   = 1 '未処理
Const P_CON_TARGET_SHORI_COMPLETE       = 2 '処理済
Const P_CON_TARGET_SHORI_TORIKESHI      = 3 '取消一覧
Const P_CON_TARGET_SHORI_ALL            = 4 '全て

'単価終了日一括置換チェックボックス
Const P_CON_END_DAY_NOT_ALL_UPDATE      = 0 '一括置換を行わない
Const P_CON_END_DAY_ALL_UPDATE          = 1 '一括置換を行う

'ステータス区分
Const P_CON_STATUS_KUBUN_NOT_SHORI                  = 1 '未処理
Const P_CON_STATUS_KUBUN_FINISH_SHORI               = 5 '処理済
Const P_CON_STATUS_KUBUN_IRAI_TORIKESHI_NOT_FINISH  = 2 '依頼取消
Const P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH      = 4 '依頼取消確定済
Const P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT      = 3 '依頼取消却下

%>
