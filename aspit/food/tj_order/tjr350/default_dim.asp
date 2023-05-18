<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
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

'【検索画面用】
Dim aplngResultCode             '結果コード
Dim apstrSessionId              'セッションID
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
    
Dim aplngOutputExtensionKubun   '出力拡張子区分
Dim aplngShoriKubun             '処理区分
    
Dim aplbltextNohinYoteiDate     '納品予定日ラベルテキスト
Dim apdateNouhinYoteiDateFrom   '納品予定日(From)
Dim apdateNouhinYoteiDateTo     '納品予定日(To)
Dim aplngSelectEigyoshoCd       'ログインor選択営業所CD
Dim aplngKigyoCode              '企業CD
Dim apstrKigyoName              '企業名
Dim aplngDispJoken              '表示条件
Dim aplngOutputKubun            '出力条件
Dim aplngDispTanni              '表示単位
Dim aplngSabunOutput            '差分出力

Dim aplngDispSearchOptionFlg    '検索オプションの表示非表示のﾌﾗｸﾞ

Dim aplngGyoshaShokuzaiCodeMethod  '業者食材コード - 指定条件
Dim apstrGyoshaShokuzaiCodeFrom    '業者食材コード(From)
Dim apstrGyoshaShokuzaiCodeTo      '業者食材コード(To)
Dim apstrGyoshaShokuzaiCode        '業者食材コード(複数)
Dim apstrGyoshaShokuzaiName        '業者食材名称
    
Dim aparrHaisouRouteGroupDBResult    '配送ルートグループリスト DBResult
Dim aplngHaisouRouteGroup            '選択された配送ルートグループリスト値
Dim apstrHaisouRouteGroupName        '選択された配送ルートグループリスト名称
Dim aparrHaisouRouteDBResult         '配送ルートリスト DBResult
Dim aplngHaisouRoute                 '選択された配送ルートリスト値
Dim apstrHaisouRouteName             '選択された配送ルートリスト名称
Dim aparrShiwakeGroupDBResult        '仕分グループリスト DBResult
Dim aplngShiwakeGroup                '選択された仕分グループリスト値
Dim apstrShiwakeGroupName            '選択された仕分グループリスト名称

Dim aplngKaiPageHaisouPattern        '配送パターンごとに改ページしない(=0) , 配送パターンごとに改ページする(=1)
Dim aplngHaisouPatternCode           '配送ﾊﾟﾀｰﾝCD
Dim apstrHaisouPatternCodeName       '配送ﾊﾟﾀｰﾝ名称

Dim apstrSabunRirekiId               '差分履歴ID
Dim aplngHistoryCreateFlg            '履歴作成ﾌﾗｸﾞ
Dim aplngNextWeekFlg                 '翌週履歴作成ﾌﾗｸﾞ

'【検索実行履歴レイヤ用】
Dim aplngRdoReferenceDateKubun       '参照期間区分

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名

Dim aplngFormatPage               'ページ番号フォーマット
Dim aplngFormatDate               '出力日付フォーマット
Dim aplngFormatTime               '出力時間フォーマット

%>
