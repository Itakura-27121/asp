<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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


'【検索画面用】
Dim aplngKikanKbn               '対象期間区分(1:月度 2:日付)
Dim aplngShiteiKbn              '範囲指定区分
Dim apstrMenuCodeFrom           'メニューコード(From)
Dim apstrMenuCodeTo             'メニューコード(To)
Dim apstrMenuCode               'メニューコード(複数)
Dim aplngMenuCodeMethod         'メニューコード(指定条件)
Dim apstrMenuName               'メニュー名称
Dim aplngSelectChikuCd          '選択地区CD
Dim aplngSelectGyotaiCd         '選択業態CD
Dim apstrSelectTenpoCdCsv       '選択店舗CDリストCSV
Dim aplngSelectTenpoCdList      '選択店舗CDリスト
Dim aplngSelectMenuGroupCd      '選択メニューグループCD
Dim aplngSelectMenuBumonCd      '選択メニュー部門CD
Dim apdateRangeDateFrom         '日付範囲(From)
Dim apdateRangeDateTo           '日付範囲(To)
Dim aplngRangeDateDays          '日付範囲(日数)
Dim apstrRangeDate              '日付範囲(From～To)
Dim apstrKijiName               '生地名
Dim aplngOutputKbn              '出力区分
Dim aplngHyojiKbn               '表示順
Dim aplngSortKbn                'ソート順
Dim aplngCurrentTenpoCd         '明細表示対象店舗CD
Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apTenpoDBResult             '明細対象店舗セレクトのDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim apblnExpandRecipeFlg
Dim apstrPdfName

'明細画面用
Dim apMochikomiSuuGoukei    '持込み数合計
Dim apSeisanSuuGoukei       '店内生産数合計
Dim apMochidashiSuuGoukei   '持出し数合計
Dim apGoukeiSuuGoukei       '合計数合計
Dim apGoukeiKingakuGoukei   '合計金額合計
Dim apLoss1SuuGoukei        'ﾛｽ1数合計
Dim apLoss2SuuGoukei        'ﾛｽ2数合計
Dim apLoss3SuuGoukei        'ﾛｽ3数合計
Dim apLossKingakuGoukei     'ﾛｽ金額合計
Dim apLossLateGoukei        'ﾛｽ率合計
Dim apSellSuuGoukei         '販売数量合計
Dim apUriageKingakuGoukei   '売上金額合計
Dim apGenkaKingakuGoukei    '原価金額合計
Dim apGenkaRateGoukei       '原価率合計

'帳票設定取得用
Dim apJoinSql
Dim apItemKigyoL_CD
Dim apItemKigyoL_NM
Dim apItemKigyoR_NM
Dim apItemTenpoNM
%>
