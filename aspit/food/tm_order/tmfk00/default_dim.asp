<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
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
Dim aplngRequest_GyotaiCd
Dim aplngRequest_TenpoCd
Dim aplngRequest_SearchTenpoSiiresakiCd
Dim aplngRequest_OrderByKubun
Dim aplngRequest_GyotaiOptionCount
Dim aplngRequest_SearchExecuteFlg
Dim apstrRequest_PopupMotoMotoId

'【食材検索強制フラグ】
Dim aplngSearchFlag_ShokuzaiForce

'【画面初期値】
Dim aplngInitKensakuKijunKubun
'食材
Dim aplngInitKigyoCd_Shokuzai
Dim aplngInitGyotaiCd_Shokuzai
Dim aplngInitTenpoCd_Shokuzai
Dim apstrInitKigyoShokuzaiCd_Shokuzai
Dim aplngInitOrderByChecked_Shokuzai(10)
Dim aplngInitShiirsakiCd_Shokuzai
'業態
Dim aplngInitKigyoCd_Gyotai
Dim aplngInitGyotaiCd_Gyotai
Dim aplngInitTenpoCd_Gyotai
Dim apstrInitKigyoShokuzaiCd_Gyotai
Dim aplngInitOrderByChecked_Gyotai(10)
Dim aplngInitShiirsakiCd_Gyotai
'店舗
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
Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apMaxShokuzaiEndDate        'DBResult中、最大の食材取扱終了日（9999/99/99が最大）
Dim apConfirmSearchResult       '確認画面検索用のDBResult
Dim apKensakuJyokenInfo         '検索条件表示用情報の保持領域（DBResult）
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim apdateSystemDate
apdateSystemDate = Left(Now(), 10)  'yyyy/mm/dd形式 システム日付（明細背景色制御用）

	'■変数宣言
	Dim apblnEnabledZaiko			'在庫が有効な場合取扱日終了日区分を表示
	Dim apblnEnabledOBKubun			'オーダーブック区分が有効か否か
    Dim apblnIsExistsChuBunrui      '中分類リストの存在有無（true：在り／false：なし）

    Dim aplngKensakuKijunKubun      '検索基準区分（タブの種類）
	Dim apstrKigyoShokuzaiCd		'企業食材CD
	Dim apintSortOrder				'表示順
	Dim apblnToriatsukai_Hacchu		'取扱終了日区分（発注・仕入）
	Dim apblnToriatsukai_Zaiko		'取扱終了日区分（在庫）
	Dim apdateKijunDate				'取扱基準日
    Dim aplngEigyoshoCd             '営業所CD（単一選択のみのためlng）
	Dim apstrShiiresakiCdCSV   		'仕入先CD（文字列：複数選択コンマ区切り）
	Dim apstrChikuCdCSV				'地区CD（文字列：複数選択コンマ区切り）
	Dim aplngKigyoCd				'企業CD
	Dim apstrGyotaiCdCSV			'業態CD（文字列：複数選択コンマ区切り）
	Dim aplngGyotaiCd				'業態CD（単独指定時、業態タブでのみ使用）
    Dim aplngGyotaiOptionCount      '業態タブの業態セレクトボックス要素数（0の場合ありのため）
	Dim apstrTenpoCdCSV				'店舗CD（文字列：複数選択コンマ区切り）
	Dim aplngTenpoCd				'店舗CD（単独指定時、店舗タブでのみ使用）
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
    Dim aplngSetteiTani(1)          '設定単位ONOFF（配列0：業態単位、配列1：店舗単位）
    Dim aplngDisabledKey            '初期ロード時の設定単位Cookie値による非活性有無（非活性時「1」）
    Dim aplngKigyoShiiresakiCd      '企業仕入先CD（食材タブ検索条件表示に使用）

	Dim apstrTenpoCodeFrom			'店舗コード(From)
	Dim apstrTenpoCodeTo			'店舗コード(To)
	Dim apstrTenpoCode				'店舗コード(複数)
	Dim apintTenpoCodeMethod		'店舗コード(指定条件)
	Dim apstrTenpoName				'店舗名称
	Dim apintFcKubun				'FC区分
	Dim apintOrderbookKubun			'「オーダーブックに登録が有る店舗のみ出力」の区分

    Dim aplngConfirmColumunCount    '変更確認レイヤの、テーブルカラム数

	'■変数宣言(ajax処理用)
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apblnRequireShiiresaki		'明細の仕入先要否
    Dim apSiyoShokuzaiKubun         '使用食材区分設定
    Dim apSiyoShokuzaiKubun_Shiiresaki  '使用食材区分設定（仕入先）
    Dim aplngSiyoShokuzaiKubunValue     '使用食材区分設定の値のみ（0：業態、1：店舗、9：両方）
    Dim aplngGyotaiEndSiyoKubunValue    '業態仕様終了設定区分の値のみ（0：業態基準検索利用不可、1：業態基準検索利用可能）
    Dim aplngSiyoShokuzaiKubunValue_Shiiresaki  '使用食材区分設定の値のみ（0：不可、1：可）
    Dim aplngGyotaiNoUseOnOff       '業態編集使用不可の場合1、それ以外0（仕入先ログイン時のみ1の可能性あり）

	Dim apstrShiiresakiText			'検索条件・仕入先

    Dim aparrAchievementsTarget_Gyotai  '実績取得対象（業態）
    Dim aparrAchievementsTarget_Tenpo   '実績取得対象（店舗）
    Dim aparrAchievementsResult_Gyotai  '実績取得結果（業態）（使用中のもののみセット）
    Dim aparrAchievementsResult_Tenpo   '実績取得結果（店舗）（使用中のもののみセット）
    Dim aplngAchievementsCount_Gyotai   '実績取得件数（業態）
    Dim aplngAchievementsCount_Tenpo    '実績取得件数（店舗）
    Dim aparrEndDateShokuzaiResult_Gyotai  '終了日設定食材取得結果（業態）
    Dim aparrEndDateShokuzaiResult_Tenpo   '終了日設定食材取得結果（店舗）
    Dim aplngEndDateShokuzaiCount_Gyotai   '終了日設定食材取得件数（業態）
    Dim aplngEndDateShokuzaiCount_Tenpo    '終了日設定食材取得件数（店舗）

    Dim apdateMaxEndDate_Hacchu             '最大発注仕入終了日
    Dim apdateMinEndDate_Zaiko              '最小在庫棚卸終了日
    Dim apblnExistsEmptyEndDate_Hacchu      '発注仕入終了日未設定行存在フラグ
    Dim apblnExistsSettingEndDate_Zaiko     '在庫棚卸終了日設定済行存在フラグ
    Dim apstrSettingAllShoriMode            '全終了/クリア系ボタン押下時の処理モード
    Dim apdateMeisaiDate                    '終了日設定の日付
    Dim apblnDisplayShokuzaiEndDateSetting  '食材の取扱終了日設定ボタン表示フラグ

%>
