<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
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
Dim apstrKitenDay               '基点日（発注想定日）


'【検索画面用】
Dim apstrServerDateTime     'サーバー日時(YYYY/MM/DD HH:MM:SS形式)
Dim apstrKensakuType        '検索タイプ（"imgCmdSearch":検索実行、"imgCmdOrderEnteredSearch":発注入力済検索）
Dim apdateNouhinDate        '納品日
Dim aplngKamoku             '科目
Dim apstrShiiresakiHaisou   '仕入先・配送部門
Dim aplngShiiresaki         '仕入先
Dim aplngHaisou             '配送部門
Dim apstrShiiresakiName     '仕入先名称
Dim aplngHaisouPattern      '配送パターン
Dim apstrKigyoShokuzai      '企業食材
Dim aplngDisplayCount       '表示件数
Dim aplngSortOrder          '表示順
Dim apstrGyotai             '業態
Dim apstrChiku              '地区
Dim apstrTenpo              '店舗
Dim apstrBumonCdFrom        '部門コード(From)
Dim apstrBumonCdTo          '部門コード(To)
Dim apstrBumonCd            '部門コード(複数)
Dim aplngBumonCdShiteiMethod'部門コード(指定条件)
Dim apstrBumonName          '部門名称
Dim apblnOnlyNoBumon        '部門が無い店舗のみ表示する
Dim apblnWithoutNoOrderbook 'オーダーブック未登録店舗は表示しない
Dim apblnEditablKamoku      '科目指定可否（True:発注時に科目指定を許可）
Dim apstrNouhinDateLabel    '納品日ラベル（※特別ﾗﾍﾞﾙ置換対応）
Dim apstrKigyoShokuzaiName  '[企業食材]食材名称
Dim apstrKikaku             '[企業食材]規格
Dim apstrHacchuTani         '[企業食材]発注単位
Dim aplngHacchuIrisu        '[企業食材]発注入数
Dim apblnExistsBumon        '部門の存在有無
Dim apblnUseSafetyFood      '食の安心情報の使用有無
Dim apblnRequireHacchuTani  '発注単位・発注入数の表示要否
Dim apblnExistsNotUpdated   '未更新存在フラグ（表示範囲外の分）
Dim aplngResultCode         '結果コード
Dim apstrWorkCreateDate     'ワーク作成日時
Dim apstrUpdateDate         '更新日付
Dim apShokuzaiDBResult      '食材情報データ（明細ヘッダ部）表示用のDBResult
Dim apTotalDBResult         '合計データ（明細ヘッダ部）表示用のDBResult
Dim apMeisaiDBResult        '明細表示用のDBResult
Dim aplngPageHoukou         '0:初回,1:次ページ処理,2:前ページ処理
Dim aplngRcdNumber          '検索開始レコード位置
Dim apstrSourceId           'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

'仕入先検索レイヤで必要
Dim apintReqTenpoCD
Dim apstrReqHatchuSoteibi
Dim apstrReqWorkCreateDateTime_THF100
    apintReqTenpoCD                   = 0
    apstrReqWorkCreateDateTime_THF100 = ""

%>
