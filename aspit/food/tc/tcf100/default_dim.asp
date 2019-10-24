<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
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
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI



'【検索画面用】
Dim apstrChouriKouteihyoId      '調理工程表ID
Dim aplngChouriKouteiKubun      '調理工程区分（1:半製品食材 2:業態ﾒﾆｭｰ 3:店舗ﾒﾆｭｰ）
Dim apblnIsExistTenpoMenu       '[M_店舗ﾒﾆｭｰ]存在ﾌﾗｸﾞ（True：存在する False：存在しない）

Dim apRirekiInfoDBResult        '調理工程表履歴情報(直近3世代分)格納用DBResult
Dim aplngCompareGeneration      '比較データの世代（1:1世代前 2:2世代前）
Dim apstrRirekiKoukaiDatetime_0 '公開日時(最新)
Dim apstrRirekiKoukaiDatetime_1 '公開日時(1世代前)
Dim apstrRirekiKoukaiDatetime_2 '公開日時(2世代前)
Dim apstrFileId                 '画像ファイルID
Dim apstrFileName               '画像ファイル名
Dim apstrFileSize               '画像ファイルサイズ
Dim apstrReferUrl               '画像参照先URL


Dim apstrWorkCreateDate         'ワーク作成日時
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apRequestDataMap
Dim apPageMoveUtil

%>
