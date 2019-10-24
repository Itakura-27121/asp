<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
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
Dim aplngDisplayCount           '表示件数
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim aplngHyojijun               '表示順
Dim apdateHacchuDateFrom        '発注日(From)
Dim apstrHacchuDateWeekNameFrom '発注日[曜日](From)
Dim apdateHacchuDateTo          '発注日(To)
Dim apstrHacchuDateWeekNameTo   '発注日[曜日](To)
Dim aplngHacchuDateShiteiMethod '発注日指定区分
Dim apstrTenpoCdCsv             '店舗インデックス(カンマ区切り)
Dim apstrTenpoName              '店舗名

'【ダウンロード用】
Dim aplngDownloadShoriId       'ダウンロードするファイルの処理ID
Dim aplngDownloadFileKubun     'ダウンロードするファイル区分(0:ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ　1:ｴﾗｰﾌｧｲﾙ)
Dim apstrDownloadFileName       'ダウンロードするファイルの名前
Dim apstrDownloadFilePass       'ダウンロードするファイルのパス

%>
