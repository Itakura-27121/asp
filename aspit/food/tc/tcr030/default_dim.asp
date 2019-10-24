<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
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
Dim apdateRangeDateFrom         '生産計画対象期間(From)
Dim apdateRangeDateTo           '生産計画対象期間(To)
Dim aplngRangeDateDays          '生産計画対象期間(日数)

Dim apstrWorkCreateDate         'ワーク作成日時
Dim aplngDataCount              'データ件数

Dim apRequestDataMap
Dim apPageMoveUtil

'【帳票出力用】
Dim aplngTenpoIdx
Dim aplngTenpoCd

Dim aplngGyotaiCd
Dim apblnTenpoMenuFlg           '店舗メニューフラグ(True：店舗ﾒﾆｭｰ、False：ﾒﾆｭｰ)
Dim apHibetsuDBResult           'C_日別生産計画FのDBResult
Dim apJikanItem()
Dim aplngJikanCnt               'M_生産時間帯の時間帯設定件数

Dim aplngResultCode             '結果コード
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                
Dim apstrPdfName                'PDFファイル名

%>
