<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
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

'【結果コード】
Dim aplngResultCode
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日（発注想定日）


'【検索画面用】
Dim apstrServerDateTime         'サーバー日時(YYYY/MM/DD HH:MM:SS形式)
Dim apstrKensakuType            '検索タイプ（"imgCmdSearch":検索実行、"imgCmdOrderEnteredSearch":発注入力済検索）
Dim aplngTenpo                  '店舗
Dim aplngTenpoCd                '店舗CD
Dim aplngDateType               '日付指定
Dim apstrReqHatchuSoteibi       '発注想定日/納品日
Dim apstrNouhinDate             '納品日
Dim apstrHacchuBunrui           '発注分類
Dim apstrShiiresakiHaisou       '仕入先・配送部門
Dim aplngShiiresaki             '→仕入先CD(※詳細入力レイヤでも利用)
Dim aplngShokuzaiDaiBunrui      '食材大分類
Dim aplngShokuzaiChuBunrui      '食材中分類 
Dim apstrShokuzaiCdFrom         '食材コード(From)
Dim apstrShokuzaiCdTo           '食材コード(To)
Dim apstrShokuzaiCd             '食材コード(複数)(※詳細入力レイヤでも利用)
Dim aplngShokuzaiCdShiteiMethod '食材コード(指定条件)
Dim apstrShokuzaiName           '食材名称
Dim aplngDisplayCount           '表示件数
Dim aplngSortOrder              '表示順
Dim apSortOrderDBResult         '表示順リスト用のDBResult
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngMaxHacchuCount         '抽出最大件数
Dim apdateNouhinDate            '納品日(※詳細入力レイヤで使用)
Dim apTeikyoTimeDBResult        '提供時間リスト用のDBResult
Dim apShokuzaiInfoDBResult      '食材情報用のDBResult
Dim apblnExistsNotUpdated       '未更新存在フラグ（表示範囲外の分）
Dim aplngPageHoukou             '0:初回,1:次ページ処理,2:前ページ処理
Dim aplngRcdNumber              '検索開始レコード位置
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

'仕入先検索レイヤで必要
Dim apintReqTenpoCD
Dim apstrReqWorkCreateDateTime_THF100
    apintReqTenpoCD                   = cfIIf(apblnIsTenpo, aplngLogonTenpoCd, 0)
    apstrReqWorkCreateDateTime_THF100 = ""

%>
