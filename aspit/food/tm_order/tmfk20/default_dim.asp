<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 22.6.9   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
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


'【起動時引数情報】
Dim aplngRequest_StartMode
Dim aplngRequest_KensakuKijunKubun
Dim aplngRequest_KigyoCd
Dim apstrRequest_KigyoShokuzaiCd
Dim apstrRequest_ShiiresakiCd
Dim apstrRequest_GyoshaShokuzaiCd
Dim aplngRequest_GyotaiCd
Dim aplngRequest_TenpoCd
Dim aplngRequest_SearchTenpoSiiresakiCd
Dim aplngRequest_OrderByKubun
Dim apstrRequest_PopupMotoId
Dim aplngRequest_MenuSiyoFlg            
Dim apstrRequest_SyokuzaiSearchCdFrom   
Dim apstrRequest_SyokuzaiSearchCdTo     
Dim aplngRequest_ShiiresakiCd           
Dim aplngRequest_DaiBunruiCd            
Dim aplngRequest_ChuBunruiCd            
Dim apstrRequest_SyokuzaiSearchNm       
Dim aplngRequest_SearchExecuteFlg       

'【画面初期値】
Dim aplngInitKensakuKijunKubun
'食材タブ
Dim aplngInitKigyoCd_Shokuzai
Dim aplngInitGyotaiCd_Shokuzai
Dim aplngInitTenpoCd_Shokuzai
Dim apstrInitKigyoShokuzaiCd_Shokuzai
Dim apstrInitShiiresakiCd_Shokuzai
Dim apstrInitGyoshaShokuzaiCd_Shokuzai
Dim aplngInitOrderByChecked_Shokuzai(10)
Dim aplngInitShiirsakiCd_Shokuzai
'業態タブ
Dim aplngInitKigyoCd_Gyotai
Dim aplngInitGyotaiCd_Gyotai
Dim aplngInitTenpoCd_Gyotai
Dim apstrInitKigyoShokuzaiCd_Gyotai
Dim aplngInitOrderByChecked_Gyotai(10)
Dim aplngInitShiirsakiCd_Gyotai
'店舗タブ
Dim aplngInitKigyoCd_Tenpo
Dim aplngInitGyotaiCd_Tenpo
Dim aplngInitTenpoCd_Tenpo
Dim apstrInitKigyoShokuzaiCd_Tenpo
Dim aplngInitOrderByChecked_Tenpo(10)
Dim aplngInitShiirsakiCd_Tenpo

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日（各共通SELECTBOXリスト存在チェックのための日付）
Dim apstrKijunDay               '基準日（画面検索時に指定する日付、基本値は処理日）
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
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
Dim apKensakuJyokenInfo         '検索条件表示用情報の保持領域（DBResult）
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim apDetailSearchResult        '確認画面検索用のDBResult
Dim apPerTenpoTankaUsing        '店舗毎単価の使用有無

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名


    '【変数宣言】
	Dim apblnEnabledZaiko			'在庫が有効な場合取扱日終了日区分を表示
	Dim apblnEnabledOBKubun			'オーダーブック区分が有効か否か
	Dim apblnEnabledFcKubun			'FC区分が有効か否か
    Dim apblnIsExistsChuBunrui      '中分類リストの存在有無（true：在り／false：なし）
    Dim apblnEnabledGyotaiBase      '業態基準の使用可不可（true：使用可／false：使用不可）

    Dim aplngSearchMode             '検索モード（値はCONST参照）
    Dim aplngKensakuKijunKubun      '検索基準区分（タブの種類）
	Dim apstrKigyoShokuzaiCd		'企業食材CD
	Dim apstrGyoshaShokuzaiCd		'業者食材CD
	Dim aplngShiiresakiCd		    '仕入先CD
	Dim aplngKigyoCd				'企業CD
    Dim aplngEigyoshoCd             '営業所CD
	Dim apstrGyotaiCdCSV			'業態CD（文字列：複数選択コンマ区切り）
	Dim aplngGyotaiCd				'業態CD（単独指定時）
	Dim apstrTenpoCdCSV				'店舗CD（文字列：複数選択コンマ区切り）
	Dim aplngTenpoCd				'店舗CD（単独指定時）
	Dim apstrShiiresakiCdCSV   		'仕入先CD（文字列：複数選択コンマ区切り）
	Dim apstrChikuCdCSV				'地区CD（文字列：複数選択コンマ区切り）
	Dim aplngDaiBunruiCd			'大分類CD
	Dim aplngChuBunruiCd			'中分類CD
    Dim apstrKigyoShokuzaiCdDirect  '企業食材CD(食材指定時の食材CD)
    Dim apstrKigyoShokuzaiCdFrom    '企業食材CD(FROM)
    Dim apstrKigyoShokuzaiCdTo      '企業食材CD(TO)
    Dim apstrShokuzaiName           '食材名称
    Dim apintHacchuShiire           '発注仕入（0：全店、1：利用可能のみ、2：利用不可のみ）
    Dim apintChkNoTrade             '取引がない店舗は出力しない
    Dim apintZaikoTanaoroshi        '在庫棚卸（0：全店、1：利用可能のみ、2：利用不可のみ）
    Dim apintChkZaikoTanaoroshiZero '現時点で在庫＝０の店舗のみ出力
    Dim apintOBHacchu               'OB登録（発注）（0：全店舗、1：登録がある店舗のみ、2：登録がない店舗のみ）
    Dim apintOBZaiko                'OB登録（在庫）（0：全店舗、1：登録がある店舗のみ、2：登録がない店舗のみ）
    Dim apstrGyotaiOBCSV            'オーダーブック（業態基準、複数選択コンマ区切り）
    Dim apstrTenpoOBCSV             'オーダーブック（店舗基準、複数選択コンマ区切り）
    Dim apintChkTradeOnTenpo        '自営業所と取引のある店舗のみ表示
    Dim aplngOutputCondition        '出力条件（0：食材単位、1：オーダーブック、食材単位）

    Dim apintSortOrder				'表示順
	Dim apblnToriatsukai_Hacchu		'取扱終了日区分（発注・仕入）
	Dim apblnToriatsukai_Zaiko		'取扱終了日区分（在庫）
	Dim apdateKijunDate				'取扱基準日

	Dim apstrTenpoCodeFrom			'店舗コード(From)
	Dim apstrTenpoCodeTo			'店舗コード(To)
	Dim apstrTenpoCode				'店舗コード(複数)
	Dim apintTenpoCodeMethod		'店舗コード(指定条件)
	Dim apstrTenpoName				'店舗名称
	Dim apintFcKubun				'FC区分
	Dim apintOrderbookKubun			'「オーダーブックに登録が有る店舗のみ出力」の区分

    Dim apSiyoShokuzaiKubun             '使用食材区分設定
    Dim apSiyoShokuzaiKubun_Shiiresaki  '使用食材区分設定（仕入先）
    Dim aplngSiyoShokuzaiKubunValue     '使用食材区分設定の値のみ（0：業態、1：店舗、9：両方）
    Dim aplngGyotaiEndSiyoKubunValue    '業態仕様終了設定区分の値のみ（0：業態基準検索利用不可、1：業態基準検索利用可能）

    Dim aplngOutputCSV              '0：CSVでない（画面検索）、1：CSV出力
    Dim aplngWorkKigyoCd            '処理時ワーク企業CD（本部ログイン時はログイン企業CD、仕入先ログイン時は画面指定企業CD）

    Dim aplngZaikoExists            '在庫有無（M_在庫ｺﾝﾄﾛｰﾙの有無／企業単位）
    Dim aplngShokuzaiID             '食材ID

    Dim aplngRowIndex               '検索結果行番号（詳細レイヤに引渡し）
    Dim aplngApprovalStatus         '承認ステータス（詳細レイヤに引渡し）
    Dim apblnPerTenpoTankaUsing     '店舗毎単価使用有無（詳細レイヤに引き渡し）
    
    '詳細レイヤ表示用
    Dim apShokuzaiSetteiKubun       '使用食材設定区分取得結果
    Dim apTenpoTankaUse_Tenpo       '店舗単価使用区分（食材／店舗）取得結果
    Dim apTenpoTankaUse_Gyotai      '店舗単価使用区分（業態）取得結果
    Dim apKigyoShokuzaiMaster       '企業食材マスタ関連情報取得結果
    Dim apGyoshaShokuzaiCount       '食材IDに紐づく業者食材のカウント
    Dim apShokuzaiShiiresakiConfig_Tenpo    '食材詳細（店舗検索）   
    Dim apShokuzaiShiiresakiConfig_Gyotai   '食材詳細（業態検索）
    Dim apGyoshaShokuzaiMaster      '業者食材マスタ関連情報取得結果
    Dim apTenpoShiireTanka_Tenpo        '店舗仕入単価設定（店舗検索）
    Dim apTenpoShiireTankaHasu_Tenpo    '店舗仕入単価端数設定（店舗検索）
    Dim apUsingTanka_Tenpo              '使用中単価取得（店舗検索）
    Dim apTenpoShiireTanka_Gyotai       '店舗仕入単価設定（業態検索）
    Dim apTenpoShiireTankaHasu_Gyotai   '店舗仕入単価端数設定（業態検索）
    Dim apUsingTanka_Gyotai             '使用中単価取得（業態検索）
    Dim apShokuzaiUseOnOff_Tenpo    '食材使用可否・取扱終了日設定（店舗検索）
    Dim apShokuzaiUseOnOff_Gyotai   '食材使用可否・取扱終了日設定（業態検索）
    Dim apOrderBook_Tenpo           'オーダーブック設定（店舗）
    Dim apOrderBook_Gyotai          'オーダーブック設定（業態）

    Dim apblnKigyoShokuzaiMasterExist       '企業食材マスタ存在フラグ
%>
