<!-- const.asp -->
<%
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Response.Charset = "Shift_JIS"

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  グローバル変数のデバッグモードフラグに反映
    agblnDebugMode = apblnConst_DebugMode


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO


'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸分析比較表"    'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle


'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7004
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType         = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI = 1   '明細検索・表示画面表示

'【エラーコード】
Const P_CON_ERROR_CODE_KIGYO_NONE       = 1   '企業マスタデータ無し
Const P_CON_ERROR_CODE_TENPO_NONE       = 2   '店舗マスタデータ無し
Const P_CON_ERROR_CODE_SHIIRE_NONE      = 3   '仕入先マスタデータ無し
Const P_CON_ERROR_CODE_DAIBUNRUI_NONE   = 4   '大分類マスタデータ無し
Const P_CON_ERROR_CODE_ZAIKOKIHON_NONE  = 5   '在庫基本マスタデータ無し
Const P_CON_ERROR_CODE_KESSAN_FAILED    = 6   '決算日取得失敗
Const P_CON_ERROR_CODE_ELSE             = 99  'その他エラー


'【区分値】
'M_在庫ｺﾝﾄﾛｰﾙ取得関数の呼び出し元区分
Const P_CON_CALL_KUBUN_DEFAULT      = 0  '初期処理から呼び出し
Const P_CON_CALL_KUBUN_KIGYO_CHANGE = 1  '企業変更時のAjax処理から呼び出し

'対象期間
Const P_CON_KIKAN_GATSUDO      = 0  '月度
Const P_CON_KIKAN_DATE_RANGE   = 1  '日付範囲

'未入力食材表示(棚卸理論値使用区分=1の企業でのみ使用)
Const P_CON_DISPLAY_NOT_INPUTTED        = 1     '未入力として表示
Const P_CON_DISPLAY_THEORETICAL_VALUE   = 2     '理論値で表示


'表示順
Const P_CON_ORDER_SHOKUZAI_CODE         = 0 '食材コード
Const P_CON_ORDER_USE_KINGAKU           = 1 '使用量(金額)
Const P_CON_ORDER_KAITENSU              = 2 '回転数
Const P_CON_ORDER_TANAOROSHI_KINGAKU    = 3 '今回棚卸金額
Const P_CON_ORDER_TANAOROSHI_TANKA      = 4 '今回単価
'表示順（昇順/降順）
Const P_CON_DIRECTION_ASC  = 1 '昇順
Const P_CON_DIRECTION_DESC = 2 '降順

'単価計算区分
Const P_CON_TANKA_CALC_LAST_SHIIRE = 0   '最終仕入単価
Const P_CON_TANKA_CALC_MONTH_AVG   = 1   '月別総平均単価
Const P_CON_TANKA_CALC_MASTER      = 2   'マスタ単価
Const P_CON_TANKA_CALC_FIRST_IO    = 3   '先入先出法

'単価計算区分2
Const P_CON_TANKA_CALC_2_BUMON     = 0   '部門単位
Const P_CON_TANKA_CALC_2_TENPO     = 1   '店舗単位

'単価計算区分_半製品
Const P_CON_TANKA_CALC_KUBUN_HAN_NORMAL = 1     '食材の設定に準拠する
Const P_CON_TANKA_CALC_KUBUN_HAN_MASTER = 2     'マスタ単価

'【メッセージ】
'食材明細非表示で、理論値で計算した食材を含んで集計した場合の注意書き
Const P_CON_ATTENTION_MESSAGE = "※実際使用金額には、棚卸未実施食材の理論値が加味されています。"
'食材明細表示で、部門計を出力しない場合の単価に関する注意書き
Const P_CON_TANKA_ATTENTION_MESSAGE = "※単価は店舗内の最大値を表示しています。"

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

Const P_CON_TENPO_ALL = "9"

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now))


'【画像パス】

'【明細のテーブル幅】
Const P_CON_MEISAI_TABLE_WIDTH = "1100px"

'【明細の列INDEX】
Const P_CON_COL_DAIBUNRUI_CD        = 0     '大分類CD
Const P_CON_COL_DAIBUNRUI_NM        = 1     '大分類名称
Const P_CON_COL_CHUBUNRUI_CD        = 2     '中分類CD
Const P_CON_COL_CHUBUNRUI_NM        = 3     '中分類名称
Const P_CON_COL_SHOKUZAI_CD         = 4     '企業食材CD
Const P_CON_COL_SHOKUZAI_NM         = 5     '企業食材名称
Const P_CON_COL_TANI                = 6     '単位名称
Const P_CON_COL_ZENKAI_TANKA        = 7     '前回単価
Const P_CON_COL_KONKAI_TANKA        = 8     '今回単価
Const P_CON_COL_ZENKAI_SURYO        = 9     '前回棚卸数
Const P_CON_COL_ZENKAI_KINGAKU      = 10    '前回棚卸金額
Const P_CON_COL_TAISHO_SURYO        = 11    '対象期間入荷
Const P_CON_COL_TAISHO_KINGAKU      = 12    '対象期間入荷金額
Const P_CON_COL_KONKAI_SURYO        = 13    '今回棚卸数
Const P_CON_COL_KONKAI_KINGAKU      = 14    '今回棚卸金額
Const P_CON_COL_JISSAI_SURYO        = 15    '実際使用量
Const P_CON_COL_KJISSAI_KINGAKU     = 16    '実際使用金額
Const P_CON_COL_KAITENSU            = 17    '回転数
Const P_CON_COL_JISSEKI             = 18    '実績
Const P_CON_COL_CHUBUNRUI_FLG       = 19    '中分類計フラグ
Const P_CON_COL_DAIBUNRUI_FLG       = 20    '大分類計フラグ
Const P_CON_COL_GOKEI_FLG           = 21    '合計フラグ
Const P_CON_COL_TAISHOKIKAN         = 22    '対象期間
Const P_CON_COL_ZENKAI_TANAOROSHIBI = 23    '前回棚卸日
Const P_CON_COL_KONKAI_TANAOROSHIBI = 24    '今回棚卸日
Const P_CON_COL_ZAIKO_SHIME         = 25    '在庫締表示
Const P_CON_COL_ZENTANA_IS_BLANK    = 26    '前回棚卸未入力
Const P_CON_COL_KONTANA_IS_BLANK    = 27    '今回棚卸未入力

'【食材コード複数指定時最大数】
Const P_CON_MAX_JYOKEN_MULTI = 500


'【結果コード定数】
Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT = 6   'バッチが処理中である場合

%>
