<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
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
Dim apstrKitenDay                                       '基点日

'【メニューフェイズ】
Dim aplngMenuPhase

'【検索画面用】
Dim aplngDisplayCount                                   '表示件数

Dim aplngTaishoDateMethod                               '対象日(指定条件)
Dim apblnIsKaikakezumi                                  '買掛締め済み区分
Dim aplngKaiPageTani       		                        '改ページ単位
Dim aplngGokeiSum       		                        '合計金額欄
Dim aplngMeisaiDetail       	                        '明細出力内容
Dim aplngKingakuDisp       		                        '金額表示区分
Dim aplngTaxRateCalculateKubun                          '消費税計算区分

Dim apblnIsTenpoShokei                                  '店舗小計表示
Dim apblnIsBumonShokei                                  '部門小計表示
Dim apblnIsEigyousyoShokei                              '営業所小計表示
Dim apblnIsKamokuShokei                                 '科目小計表示
Dim apblnIsDenpyoShokei                                 '伝票小計表示

Dim aplngIsMessageInvoiceAfter                          '明細画面に[M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]以降のメッセージ表示フラグ
Dim aplngIsMessageReduceStartDateStraddle               '明細画面に[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]の月度を跨ぐ場合のメッセージ表示フラグ
Dim aplngIsMessageTaxRateCalculateChangeGetsudoStraddle '明細画面に[M_企業仕入先].[消費税計算方法切替月度]を跨ぐ場合のメッセージ表示フラグ
Dim aplngIsOldFormat                                    '明細画面を旧フォーマットで表示するフラグ
Dim apstrStraddleKigyoCode                              '[軽減税率開始日]または、[消費税計算方法切替月度]を跨いでいる企業

Dim apdateDateFrom                                      '対象日(From)
Dim apdateDateTo                                        '対象日(To)
Dim apdateGetsudoDate                                   '対象年月度
Dim aplngKingakuDispFlg       	                        '金額表示区分判定ﾌﾗｸﾞ(0:表示しない,1:表示する)
Dim aplngSelKigyoCd       	                            '選択企業CD
Dim apstrSelKigyoNm                                     '選択企業名

Dim aplngSelEigyoshoCd       	                        '選択営業所CD
Dim apstrSelEigyoshoNm                                  '選択営業所名
Dim aplngSelTenpoCd       	                            '選択店舗CD
Dim apstrSelTenpoNm                                     '選択店舗名

Dim aplngResultCode                                     '結果コード
Dim apstrWorkCreateDate                                 'ワーク作成日時
Dim apstrUpdateDate                                     '更新日付
Dim aplngDataCount                                      'データ件数
Dim apMeisaiDBResult                                    '明細表示用のDBResult
Dim aplngCurrentPage                                    '現在ページ
Dim apstrSourceId                                       'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim apstrShoriId                                        '処理ID
Dim aplngDataCount_On                                   '非表示ページ分の出力区分が選択ありのデータ件数

Dim apHistoryDBResult                                   '（出力履歴画面）明細表示用のDBResult
Dim apHistoryJyokenDBResult                             '（出力履歴画面）検索条件用のDBResult

'【帳票出力用】
'Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
'Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名

'--帳票設定用
Dim aplngFormatPage               'ページ番号フォーマット
Dim aplngFormatDate               '出力日付フォーマット
Dim aplngFormatTime               '出力時間フォーマット

%>
