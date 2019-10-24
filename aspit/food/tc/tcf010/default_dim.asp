<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
Dim apstrTenpo                  '店舗INDEX(複数)
Dim apdateRangeDateFrom         '日付範囲(From)
Dim apdateRangeDateTo           '日付範囲(To)
Dim aplngRangeDateDays          '日付範囲(日数)
Dim aplngDisplayCount           'メニュー表示件数
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrSourceId               'イベント起動元ID
'2.店舗別日別明細画面
Dim apMeisaiDBResult            '明細表示用のDBResult
'3.ﾒﾆｭｰ別生産計画入力画面
Dim aplngTenpoCd                '店舗CD
Dim apdateTargetDate            '対象年月日
Dim apblnEditable               '編集可否
Dim apstrMenuWorkCreateDate     'ワーク作成日時(ﾒﾆｭｰ別生産計画入力画面)
Dim aplngMenuDataCount          'データ件数(ﾒﾆｭｰ別生産計画入力画面)
Dim apJikantaiDBResult          '時間帯用のDBResult(ﾒﾆｭｰ別生産計画入力画面)
Dim apMenuMeisaiDBResult        '明細表示用のDBResult(ﾒﾆｭｰ別生産計画入力画面)
Dim apMenuTotalDBResult         '合計表示用のDBResult(ﾒﾆｭｰ別生産計画入力画面)
Dim aplngCurrentPage            '現在ページ
Dim apstrReferDate              '反映用参照日
'汎用
Dim aplngResultCode             '結果コード
Dim apRequestDataMap
Dim apPageMoveUtil
%>
