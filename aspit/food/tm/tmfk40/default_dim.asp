<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
Dim aplngDisplayCount           '表示件数
Dim apdateKijunDate             '基準日
Dim apblnToriatsukai            '基準日時点で取扱中
Dim apblnToriatsukaiMae         '基準日時点で取扱前
Dim apblnToriatsukaiEnd         '基準日時点で終了
Dim apstrMenuCodeFrom           'コード(From)
Dim apstrMenuCodeTo             'コード(To)
Dim apstrMenuCode               'コード(複数)
Dim aplngMenuCodeMethod         'コード(指定条件)
Dim apstrMenuName               '名称
Dim aplngKanriTaisyo            '管理対象
Dim apblnMochikomiAri           '持込み有り
Dim apblnMochidashiAri          '持出し有り

Dim apstrSyokuzaiCodeFrom           'コード(From)
Dim apstrSyokuzaiCodeTo             'コード(To)
Dim apstrSyokuzaiCode               'コード(複数)
Dim aplngSyokuzaiCodeMethod         'コード(指定条件)
Dim apstrSyokuzaiName               '名称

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

Dim apstrTenpoName              '店舗名称
Dim aplngTenpoCode              '選択店舗CD
Dim aplngSelTenpoCd             '選択店舗CD(INDEX)
Dim apstrSelMenuGroupCdCsv      '選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCDCsv
Dim apstrSelMenuBumonCdCsv      '選択ﾒﾆｭｰ部門CDCsv
Dim aplngSelMenuGroupCdList     '選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCDリスト
Dim aplngSelMenuBumonCdList     '選択ﾒﾆｭｰ部門CDリスト

    
Dim aplngGyotaiTenpoMenuKubun   '1：業態メニュー使用　2：店舗メニュー使用
Dim aplngGyotaiCode             '業態CD

    
Dim apintSearchResult       '検索結果
Dim apintPageHoukou         '検索ページ方向(IN)
Dim agintMaxCount           '1ページ最大表示件数(IN)
Dim aplngRcdNum             '検索開始レコード位置(IN/OUT)
Dim apRcdTbl()              '検索結果テーブル
Dim aplngRcdCount           '検索結果数
    
Dim aplngTenpoIdx_FukushaMoto 
Dim aplngTenpoCode_FukushaMoto      '複写元店舗CD
Dim apstrTenpoName_FukushaMoto
Dim aplngGyotaiCode_FukushaMoto
Dim apstrGyotaiName_FukushaMoto
Dim aplngGyotaiCode_FukushaSaki 
Dim aplngGyotaiCode_FukushaSaki_Old
Dim apstrTenpoIdx_FukushaSaki 
Dim aplngSetteiJokyo          
Dim apintCurrentPage          
Dim apintDisplayCount         
Dim apFukushaMeisaiCheckedFlg 
Dim aplngSetteiKensu_FukushaMoto    '複写元店舗のM_生産管理対象ﾒﾆｭｰの設定件数
Dim apblnFukushaError 


	
%>
