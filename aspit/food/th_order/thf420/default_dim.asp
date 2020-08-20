<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
'agblnDebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】※food/common/const.aspで定義
'Ajax呼出時は適切に受け渡すこと
'Dim agstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【エラーコード】
Dim aplngErrorCode
    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日

'【タイトル部用】
Dim apstrCurrentTime            '現在時刻

'【検索条件用】
Dim aplngDisplayCount                       '表示件数
Dim apdateOrderingAssumedDate               '発注想定日
Dim apdateDisplayPeriodCoveredFrom          '表示対象期間(From)
Dim apdateDisplayPeriodCoveredTo            '表示対象期間(To)
Dim apdateReferenceDate                     '基準日
Dim aplngInputMethod                        '入力方法
Dim apstrLogisticsCenterValue               '物流センター(Value)
Dim apstrLogisticsCenterText                '物流センター(Text)
Dim apStrArrShiiresakiCdButsuryuCenterCd    '物流センターCD配列(入力方法=食材単位の場合のみ設定される)
Dim apIsIncludeLogisticsCenterNoSelect      '選択した物流センターに"選択無し"を含む場合 True(入力方法=食材単位の場合のみ設定される)
Dim apstrHandlingCommodityGroupValue        '取扱商品グループ(Value)
Dim apstrOrderClassificationValue           '発注分類発注分類(Value)
Dim apstrSupplierValue                      '仕入先(Value)
Dim apstrDeliveryPatternValue               '配送パターン(Value)
Dim apstrLargeClassificationValue           '大分類(Value)
Dim apstrIngredientsCodeFrom                '食材コード(From)
Dim apstrIngredientsCodeTo                  '食材コード(To)
Dim apstrIngredientsCode                    '食材コード(複数)
Dim aplngIngredientsCodeMethod              '食材コード(指定条件)
Dim apstrIngredientsName                    '食材名
Dim aplngRefiner                            '絞込み条件
Dim aplngDisplayOrder                       '表示順
Dim aplngOrderEnteredSearchFlg              '発注入力済検索フラグ(0：検索実行、1：発注入力済検索)

'【検索処理用】
Dim aplngOldKigyoCd             '旧企業CD
Dim aplngResultCode             '結果コード
Dim apIngredientsDBResult       '食材データ用のDBResult
Dim apDeliveryDBResult          '配送データ用のDBResult
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apInputPeriodCoveredDayCount'入力対象期間の日数
Dim apInputPeriodCoveredFromIdx '入力対象期間Fromのインデックス
Dim apDBResult_MultipleStoreIngredients         '店舗設定が複数ある食材のDBResult
Dim apMeisaiDBResult                            '明細表示用のDBResult(表示区分=7、発注数、メイン)
Dim apMeisaiDBResult_ScheduledReceiveCount      '明細表示用のDBResult(表示区分=1、入荷予定数)
Dim apMeisaiDBResult_ReceiveCount               '明細表示用のDBResult(表示区分=2、入荷数)
Dim apMeisaiDBResult_ShipmentCount              '明細表示用のDBResult(表示区分=3、出荷数)
Dim apMeisaiDBResult_WithoutSlipShipmentCount   '明細表示用のDBResult(表示区分=4、伝なし出庫数)
Dim apMeisaiDBResult_WithoutSlipMoveCount       '明細表示用のDBResult(表示区分=5、伝なし移動数)
Dim apMeisaiDBResult_TheoryStockCount           '明細表示用のDBResult(表示区分=6、理論在庫数)
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove



Dim apDisplayPeriodCoveredDayCount  '表示対象期間の日数
Dim apWeekDayColorDBResult          '曜日背景色用のDBResult
Dim apServerName                    'サーバー名
%>
