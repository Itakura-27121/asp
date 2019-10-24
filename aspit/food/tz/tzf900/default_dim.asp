<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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

'【結果コード】
Dim aplngResultCode

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【標準定義変数（テンプレートで使用など）】
'・テンプレート内
Dim apRequestDataMap                  'パラメータリスト取得用
Dim apPageMoveUtil                    'プログラム間画面遷移用
'・セレクト・レイヤ向け               
Dim apstrKitenDay                     '基点日
Dim aplngKessanDay                    '決算日
Dim aplngGatsudoFlg                   '月度ﾌﾗｸﾞ
Dim apstrGatsudo                      '月度
Dim apstrEndDay                       '月度終了日
'・Ajax処理で頻出                     
Dim apstrWorkCreateDate               'ワーク作成日時
Dim apstrSourceId                     'イベント起動元ID
                                      
'【検索画面用】                       
Dim apstrAnkenNum_NenFrom             '案件ナンバー(年From)
Dim apstrAnkenNum_BangoFrom           '案件ナンバー(通番From)
Dim apstrAnkenNum_NenTo               '案件ナンバー(年To)
Dim apstrAnkenNum_BangoTo             '案件ナンバー(通番To)
Dim apstrSaisyuAnkenNum_Layer         '最終案件ナンバー
Dim aplngAnkenKanriCodeMethod         'コード(指定条件)
Dim apstrAnkenName                    '案件名
Dim apstrTantoName                    '担当者名
Dim apstrKintoneID                    'KintoneID
Dim apstrSaisyuAnkenNum               '最終案件NO(年)
Dim apstrSaisyuAnkentuban             '最終案件NO(通番)
Dim aplngDisplayCount                 '表示件数
Dim apstrReleasePhase                 'リリースフェーズ(検索画面)
Dim apblnKaihatuOnly                  '開発中のみ
Dim apblnKetugouOnly                  '結合ﾘﾘｰｽのみ
Dim apblnTestOnly                     'テストﾘﾘｰｽのみ
Dim apblnHonbanOnly                   '本番ﾘﾘｰｽのみ
Dim apblnIsError                      'エラー区分
Dim aplngPageHoukou                   '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
Dim aplngRcdNumber                    '検索開始レコード位置
Dim aplngRegistMode                   '処理モード
Dim aplngResultMessage                '処理結果メッセージ
Dim aplngKensakuflg                   
Dim aplngAnkenObjRecordTotal          '案件オブジェクト数の合計
Dim aplngDataCount                    'データ件数
Dim apMeisaiDBResult                  '明細表示用のDBResult
Dim aplngCurrentPage                  '現在ページ

'【案件管理情報レイヤ(新規登録,更新)用】
Dim apKetugouDate                     '結合リリース
Dim apTestDate                        'テストリリース
Dim apDemoDate                        'デモリリース
Dim apHonbanDate                      '本番リリース
Dim apstrAnkenNum_Layer               '案件ナンバー(案件管理情報)
Dim aplngReleasePhase_Layer           'リリースフェーズ(案件管理情報)
Dim apstrKintoneID_Layer              'KintoneID(案件管理情報)
Dim apstrAnkenName_Layer              '案件名(案件管理情報)
Dim apstrTantoName_Layer              '担当者名(案件管理情報)
Dim aplngAnkenHoshuKubun_Layer        '案件保守区分
Dim apstrAnkenNaiyou_Layer            '案件内容説明
Dim aplngHyoujyunKobetsuKubun_Layer   '標準個別区分        

'【案件オブジェクト設定レイヤ用】
Dim apstrObjName_ObjLayer             'オブジェクト名
Dim apstrHenkouNaiyou_ObjLayer        '変更内容
Dim aplngObjKubun_ObjLayer            'オブジェクト区分
Dim aplngSinkiTourokuflg_ObjLayer     '新規区分
Dim apAddAnkenObjRecord               '表示されてレコードの数
Dim aparrObjKubunSelectHtml           '案件オブジェクト区分セレクターのHTML
%>
