<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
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
Dim apstrHachuNouhinNoFrom      '発注書兼納品書No. 値指定用
Dim apstrHachuNouhinNo          '発注書兼納品書No. 複数指定用
Dim aplngHachuNouhinNoMethod    '発注書兼納品書No. ラジオボタン 1：値指定 2：複数指定
Dim apstrBikouFrom              '備考 値指定用
Dim aplngBikouMethod            '備考 ラジオボタン 1：値指定 2：完全一致 3:前方一致 4:後方一致
Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrWorkCreateDate_PDF     '帳票用ワーク作成日時
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim aplngShiireDayShitei        '仕入日付指定
Dim apdateShiireDayDateFrom     '仕入日(From)
Dim apdateShiireDayDateTo       '仕入日(To)
Dim aplngNouhinDayShitei        '納品日付指定
Dim apdateNouhinDayDateFrom     '納品日(From)
Dim apdateNouhinDayDateTo       '納品日(To)
Dim aplngHikaeOutput            '控えの出力
Dim apstrSelectEigyoshoCode     '選択営業所CD
Dim apstrKigyoCode              '企業CD
Dim apstrSelectKigyoCode        '選択企業CD
Dim apstrKigyoName              '選択企業名
Dim apstrTenpoCode              '店舗CD
Dim apstrSelectTenpoCode        '選択店舗CD
Dim apstrTenpoName              '選択店舗名
Dim apstrShiireCode             '仕入先CD
Dim apstrSelectShiireCode       '選択仕入先CD
Dim apstrShiireName             '選択仕入先名

Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim aplngAllSelectOrCansel

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名


%>
