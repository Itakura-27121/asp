<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'1.検索画面
Dim aplngTenpo                  '店舗INDEX
Dim apdateTargetDate            '対象日付
Dim aplngDisplayCount           'メニュー表示件数
'2.生産実績入力画面
Dim aplngTenpoCd                '店舗CD
Dim apstrTenpoName              '店舗名称
Dim aplngGyotaiCd               '業態CD
Dim apstrWorkCreateDate         'ワーク作成日時
Dim aplngJissekiCount           '実績件数
Dim aplngKeikakuCount           '計画件数
Dim apstrSourceId               'イベント起動元ID
Dim aplngDataCount              'データ件数
Dim apJikantaiDBResult          '時間帯用のDBResult
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apTotalDBResult             '合計表示用のDBResult
Dim aplngNebikiKingaku          '値引金額
Dim apblnShowKeikakuWarn        '計画警告表示フラグ
Dim aplngCurrentPage            '現在ページ
Dim apstrUpdateDate             '更新日付

'汎用
Dim aplngResultCode             '結果コード
Dim apRequestDataMap
Dim apPageMoveUtil
%>
