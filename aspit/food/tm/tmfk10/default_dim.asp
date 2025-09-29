<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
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
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
Dim apdateSearchDateFrom        '検索日付(From)
Dim apdateSearchDateTo          '検索日付(To)
Dim apdateRangeDateFrom         '日付範囲(From)
Dim apdateRangeDateTo           '日付範囲(To)
Dim aplngRangeDateDays          '日付範囲(日数)
Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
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
Dim aplngCSVDownloadResultCode  'CSVダウンロードの終了値

    Dim apstrSessionId

    Dim aplngMasterData                 'M_売上ﾃﾞｰﾀ取込管理を含むマスタからとってきたデータ内容
    Dim apblnUriageSokuhouTorikomiFlg   '速報フォルダ作成のとき速報を取り込む店舗か判断するためのフラグ

    '各ワークテーブルに対応したバッファ
    Dim apWorkKanri                 'WM_売上ﾃﾞｰﾀ取込管理
    Dim apWorkFuka                  'WM_売上ﾃﾞｰﾀ取込管理_付加情報
    Dim apWorkUriageKubun           '売上区分ワーク
    Dim apWorkUriageRenkei          '売上区分連携ワーク
    Dim apWorkNebikiKubun           '値引区分ワーク
    Dim apWorkNebikiRenkei          '値引区分連携ワーク
    Dim apWorkTaxType               'WM_売上ﾃﾞｰﾀ取込_税種類設定
    Dim apstrSetKanri(69)           'WM_売上ﾃﾞｰﾀ取込管理の「更新（DEL-INS）」用配列【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
    Dim apstrSetFuka(20)            'WM_売上ﾃﾞｰﾀ取込管理_付加情報の「更新（DEL-INS）」用配列
    Dim apstrSetUriageKubun()       'WM_売上区分の更新用配列
    Dim apstrSetUriageRenkei()      'WM_売上区分連携の更新用配列
    Dim apstrSetNebikiKubun()       'WM_値引区分の更新用配列
    Dim apstrSetNebikiRenkei()      'WM_値引区分連携の更新用配列
    Dim apstrSetTaxType()           'WM_売上ﾃﾞｰﾀ取込_税種類設定の更新用配列

    Dim aplngUriageUsed             '画面での売上区分使用数（No未入力はカウントしない）
    Dim aplngNebikiUsed             '画面での売上区分使用数（No未入力はカウントしない）

    Dim aplngKigyoCd                '企業CD
    Dim aplngTenpoCd                '店舗CD
    Dim aplngPosType                'POS種別
    Dim aplngPosType_Old            '画面で変更する前のPOS種別（変更有無により処理分岐ありのため比較用）
    Dim apstrFormatName             'フォーマット名称（POS種別名称）
    Dim apdateLastShushinDay        '指定の最終集信日
    Dim aplngNewOrUpdMode           '新規／更新モード（新規：0、更新：1）
    Dim aplngJissekiDispCount       '売上実績取込設定画面表示回数
    Dim aplngUriageDispCount        '売上区分設定画面表示回数
    Dim aplngNebikiDispCount        '値引区分設定画面表示回数

    Dim aplngPosKubun               'POS区分（M_売上区分、M_値引区分のPOS区分）

    Dim aplngConfigZentenElse       '全店設定が他にあるかどうか
    Dim aplngFollowZentenOrNot      '全店設定に対する全店準拠店舗の有無判定
    Dim aplngZentenFollowTenpo      '全店準拠店舗か否か

    Dim aplngKigyoCdCopyWith        '企業CD（コピー元）
    Dim aplngTenpoCdCopyWith        '店舗CD（コピー元）
    Dim aplngPosTypeCopyWith        'POS種別（コピー元）
    Dim aplngKeiroCdCopyWith        '経路CD（コピー元）
    Dim apMasterFukaCopyWith        'コピー元の付加情報
        
    Dim aplngMakerCd                'メーカーCD
    Dim apstrMakerName              'メーカー名
    Dim apstrPosName                '機種名
    Dim aplngKeiroCd                '経路CD
    Dim aplngKeiroCd_Old            '経路CD（画面で変更する前）
    Dim apstrKeiroName              '経路名
    Dim aplngSotsuResultCd          '疎通結果CD
    Dim apstrSotsuResultName        '疎通結果名称
    Dim apstrTanmatsuNo             '端末番号（POS店舗CDも兼用）
    Dim aplngPosKigyoCd             'POS企業CD

    Dim apbolNeedDisplayUriageKubun '売上区分の連携設定が必要か否か設定
    Dim apbolNeedDisplayNebikiKubun '値引区部の連携設定が必要か否か設定

    Dim apPosTypeInformation        '取得したPOS種別（フォーマット）の基本情報

    Dim apZentenInformation         '全店設定の情報（基本１）

    Dim apFixedName                 '売上区分、値引区分の「固定名」情報

    Dim apUsableKigyo               '使用可能企業
    Dim apUsableTenpoCount          '使用可能店舗カウント（カウント変数要）
    Dim apUsableTenpo               '使用可能店舗
    Dim apUsableMaker               '使用可能POSメーカー
    Dim apUsableFormat              '使用可能POS種別（フォーマット）
    Dim apUsablePosName             '使用可能機種名
    Dim apUsableKeiro               '使用可能経路
    Dim apUsableTicket              '使用可能チケット

    Dim apMakerAndFormat            'メーカーとフォーマットの情報同時取得

    Dim apdateShushinEndDay         '集信終了設定時の設定日付

    Dim apSelectedKigyo             '選択企業情報
    Dim apSelectedTenpo             '選択店舗情報
    Dim apSelectedMaker             '選択メーカー情報
    Dim apSelectedFormat            '選択フォーマット（POS種別）情報
    Dim apSelectedKeiro             '選択経路
    Dim apSotsuWork                 '疎通結果ワーク
    Dim apSotsuWorkBefore           '事前疎通結果ワーク
    Dim apZentenKeiro               '全店準拠時の全店設定分経路情報

    Dim apJisseki                   '売上実績取込設定フラグ情報
    Dim apMaster                    'マスタ取込設定フラグ情報
    Dim apJissekiChohyoSoukan       '売上実績と帳票の相関情報
    Dim apDetail                    '詳細フラグ情報カウント

    Dim aplngGamenUseFullCount      '使用可能画面最大数
    Dim aplngGamenCountFromFirst    '画面の最初から数えて何番目の画面か（1～8）
    Dim aplngLastGamenFlg           '最終画面フラグ（1：最終）

    Dim aplngSourceGamenNo          '呼び出し元画面の画面番号
    Dim aplngNextGamenNo            '次に表示する画面の画面番号
    Dim aplngCommitMode             '確定か否か（更新ボタン押下、1が確定）
    Dim aplngPrevNextMode           '次へ／前へいずれか
    Dim aplngCopyWithMode           '「コピー新規」のONOFF（0：OFF、1：ON）
    Dim aplngFollowZenten           '全店設定準拠か否か（0：否、1：全店設定準拠）

    Dim aplngZentenNextButton
    Dim aplngZentenCommitButton
    
    Dim aplngValidatePosKigyoCd     'PosKigyoCdの重複チェック（0：正常、<>0：重複エラー）
    Dim aplngValidateTanmatsuNo     '端末番号の重複チェック（0：正常、<>0：重複エラー）

    Dim aplngUpdateButtonFlag       '更新ボタン使用ONOFF（0：OFF、1：ON）
    Dim aplngDisplayPrevButton      '前へ使用ONOFF（0：OFF、1：ON）

    Dim aplngGamenUsable(9)         '画面の使用可不可（0：不可、1：使用可）※IDX1～を使用
    Dim aplngProgressBar(9)         '進捗バーのｽﾃｰﾀｽ（0：OFF、1：ON、9：非表示）※IDX1～を使用

    Dim aplngRunSotsu               '疎通要否（0：否、1：要、2：疎通データすでにあり）
    Dim aplngResultSotsu            '疎通結果（0：未完、1：OK、8：不要、9：失敗）

    Dim apTargetInformation         'レイヤ等に使用する、対象データ１件絞込み情報

    Dim aplngSearchYetMode          '検索実行済みの場合の再検索モード（0：OFF、1：ON）

    Dim aplngYoutoCSV               'CSV用の用途（店舗単位／企業設定）の値（0：店舗単位、1：企業設定）
%>


