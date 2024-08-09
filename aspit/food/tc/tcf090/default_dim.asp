<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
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
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_CREATE

'【コマンド実行ボタン名】
Dim apstrSourceCommandName

'【基本データ：調理工程表】
Dim apstrBaseKouteihyoId        '調理工程表ID（ProcessIdだと名前が紛らわしいのでKouteihyo：PG統一で「調理工程表＝Kouteihyo」とする）
Dim aplngBaseLayoutCode         'レイアウトCD
Dim aplngBaseKouteiKubun        '調理工程区分（店舗CD（0か否か）とﾒﾆｭｰ区分（半製品か否か）で決める）
Dim apstrKoukaiLogShoriId       'L_調理工程表公開処理ログの処理ID
Dim apstrCopyKouteihyoId        '複写元の調理工程表ID
Dim aplngBaseZeihyojiKubun      '税表示区分

'【基本データ：メニュー】（C_調理工程表のUniqueKey）
Dim aplngBaseKigyoCode          '企業CD
Dim aplngBaseGyotaiCode         '業態CD
Dim aplngBaseTenpoCode          '店舗CD
Dim aplngBaseMenuKubun          'ﾒﾆｭｰ区分
Dim apstrBaseMenuCode           'ﾒﾆｭｰCD
Dim aplngBaseNewOldKubun        '新旧区分
Dim aplngBaseRecipeKubun        'ﾚｼﾋﾟ区分（レシピ設定単位）
Dim aplngBaseSubMenuCode        'ｻﾌﾞﾒﾆｭｰCD（未使用）

'【処理用変数】
Dim apstrOperationStartDatetime '作業開始日時（他ユーザーとの処理競合チェック用に使用）
Dim aplngCreateStatus           '作成ステータス
Dim aplngKoukaiStatus           '公開ステータス
Dim apblnUseFDB                 'FDB使用フラグ
Dim apstrRecipeBaseDate         'レシピ基準日
Dim aplngTenpoIdx               '店舗CDに伴う表示順（レシピマスタに使用）
Dim apcurMasterAmount           'レシピ登録数（M_ﾚｼﾋﾟより取得のマスタ値、小数もあるのでcurで持つ）

'【Dictionary】※Setは各Add時直前に行う
Dim apDicInitialValues          '初期値保持用（表示内容ID=>ロードした初期値）
Dim apDicInitialValuesStandard  '初期値保持用（C_調理工程表詳細からの一次取得用）
Dim apDicInitialValuesTemporary '初期値保持用（C_一時保存_調理工程表詳細からの一次取得用）
Dim apDicInitialValuesMenu      '初期値保持用＿メニュー
Dim apDicInitialValuesRecipe()  '初期値保持用＿レシピ
Dim apDicInitialValuesFDBAllergen   '初期値保持用＿FDBアレルゲン
Dim apDicInitialValuesImage     '初期値保持用_画像（Key：ファイルID、Value：ReferURL）
Dim apDicInputValues            '画面入力内容（表示内容ID=>画面の入力・表示内容）
Dim apDicChohyoKoumokuId        '表示内容IDに対する帳票項目ID（表示内容ID=>帳票項目ID）
Dim apDicLatestKoukaiValues     '初期値保持用（最新公開情報）

'【DB取得データ用領域】
Dim apDBResult_Standard_ChouriKouteihyo          'C_調理工程表
Dim apDBResult_Temporary_ChouriKouteihyo         'C_一時保存_調理工程表
Dim apDBResult_History_ChouriKouteihyo           'C_履歴_調理工程表（スナップショット）
Dim apDBResult_History_ChouriKouteihyoDetail     'C_履歴_調理工程表詳細（スナップショット）
Dim apDBResult_Layout                            'M_調理工程表
Dim apDBResult_LayoutDetail                      'M_調理工程表詳細
Dim apDBResult_LayoutDetailJoin                  'M_調理工程表詳細（MNTの調理工程と表示内容JOIN版）
Dim apDBResult_TenpoMenu                         'M_店舗ﾒﾆｭｰ
Dim apDBResult_GyotaiMenu                        'M_ﾒﾆｭｰ
Dim apDBResult_Hanseihin                         'M_企業食材（半製品）
Dim apDBResult_ChohyoKoumokuAllergen             'MNT_調理工程表_帳票項目IDより「アレルゲン」情報の詳細
Dim apDBResult_ChohyoKoumokuCalory               'MNT_調理工程表_帳票項目IDより「カロリー」情報の詳細

Dim apRecipiTableInfoLatestList()       'レシピ表示内容のテーブルリスト（最新マスタ）                     
Dim apRecipiTableInfoKoukaiList()       'レシピ表示内容のテーブルリスト（公開情報）

'【タブ表示有無】
Dim apblnUseMenu                 'メニュータブ使用有無（基本常に「True」）
Dim apblnUseShokuzai             '使用食材タブ使用有無
Dim apblnUseKoutei               '調理工程タブ使用有無
Dim apblnUseAllergen             'アレルゲン使用有無
Dim apblnUseCallory              'カロリー使用有無

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim apRequestDataMap
Dim apPageMoveUtil


'************************************************************************
'*  クラス名    : Class RecipeTableInfo
'*  機能概要    : レシピのテーブル表示用クラス
'*  備考        : 連想配列のValue側に設定を想定、Key側は「連番」の設定を前提（Key=0はヘッダ部）
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
Class RecipeTableInfo
    '各値の配列は、0からで列順を左から
    Public HyojiNaiyoId       '表示内容ID
    Public ChohyoKoumokuId    '帳票項目ID
    Public Kubun              '対象帳票レイアウトの表示内容の区分
    Public FormatType         '対象帳票レイアウトの書式種別
    Public HasuKubun          '対象帳票レイアウトの端数処理区分
    Public HasuKeta           '対象帳票レイアウトの端数処理有効桁数
    Public Value              '値（C_**調理工程表詳細の入力値、ヘッダ時はタイトル）
    Public Source             'DB値参照時の「MNT_調理工程表_表示内容ID.入力元」の値
    Public Width              'セル幅
    Public Position           '表示位置（クラス名に指定するcell_center／cell_left／cell_rightを記載）
    Public Status             '0：一致、1：変更あり、2：削除（タイトル時は0）

    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
End Class
%>
