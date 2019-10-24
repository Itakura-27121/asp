<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
Dim apstrGatsudoFrom            '月度開始日
Dim apstrGatsudoTo              '月度終了日
Dim aplngFcOwnerKigyoCd         'FCｵｰﾅｰ企業CD
Dim aplngFcTenpoConfig          'FC店舗設定
Dim aplngKigyoSelectKbn         '企業セレクト区分 0:"全て"を非表示, 1:"全て"を表示
Dim apblnKigyoSelectDispFlg     '企業セレクト表示フラグ
Dim apblnKintaiLinkageFlg       '企業セレクト変更時の勤怠基本連動フラグ
Dim aplngGatsudoFlg_Shain       '社員月度ﾌﾗｸﾞ
Dim aplngShimebi_Shain          '社員締日
Dim apstrGatsudo_Shain          '社員月度
Dim aplngGatsudoFlg_PA          'PA月度ﾌﾗｸﾞ
Dim aplngShimebi_PA             'PA締日
Dim apstrGatsudo_PA             'PA月度
Dim apblnSelectFlg_OtherPage    '表示ページ以外の明細選択フラグ
Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Dim apstrTenpoIndex             'ﾛｸﾞｲﾝ店舗Index
Dim aplngSelKigyoCd             '選択企業CD
Dim apstrSelTenpoCdCsv          '選択店舗CDCsv
Dim apstrSelBushoCdCsv          '選択部署CDCsv
Dim aplngSelTenpoCdList         '選択店舗CDリスト
Dim aplngSelBushoCdList         '選択部署CDリスト

Dim aplngStaffKbn               '従業員区分
Dim aplngStaffCd                '従業員CD
Dim apstrStaffName              '従業員名
Dim aplngSalaryKbn              '給与区分

'【検索画面用】

Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrSystemDate             '更新日付
Dim aplngDataCount              'データ件数
Dim aplngSortKbn                '表示順
Dim apstrKigyoName              '企業名称
Dim apstrTenpoName              '店舗名称
Dim apstrBushoName              '部署名称
Dim apstrGatsudoSelectFrom      '選択可能月度From
Dim apstrGatsudoSelectTo        '選択可能月度To
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove
Dim aplngHyojiJun

'レイヤ用
Dim aplngMeisaiIdx

'勤怠基本設定
Dim apblnKintaiKihonUpdateFlg   '勤怠基本変更履歴確認ボタン表示フラグ

'交通費上限
Dim apblnKoutsuhiDispFlg        '交通費上限項目表示フラグ
Dim apblnKoutsuhiUpdateFlg      '交通費上限変更履歴確認ボタン表示フラグ

'カウント単価
Dim apblnCountTankaDispFlg      'カウント単価項目表示フラグ
Dim apblnCountTankaUpdateFlg    'カウント単価変更履歴確認ボタン表示フラグ
    
'FC店舗設定
Dim apblnFcTenpoConfigDispFlg   'FC店舗設定表示フラグ

'単価時間設定
Dim apblnTankaJikanDispFlg      '単価時間設定表示フラグ
Dim apblnTankaJikanUpdateFlg    '単価時間設定変更履歴確認ボタン表示フラグ


Dim apstrSetteiTani_Old '設定単位
Dim apstrSetteiTani_New '設定単位

Dim aplngKigyoCd        '所属企業CD
Dim aplngOwnerKigyoCd   '所属FCｵｰﾅｰ企業CD

Dim aplngKigyoCd_New
Dim aplngKigyoCd_Old

Dim aplngFcTenpoConfig_New
Dim aplngFcTenpoConfig_Old

Dim aplngTenpoCd    '所属店舗CD
Dim apstrTenpoCdCsv '店舗CDCSV

Dim aplngGyotaiCd   '所属店舗の業態CD

Dim aplngTenpoCd_New
Dim aplngTenpoCd_Old

Dim aplngGyotaiCd_New
Dim aplngGyotaiCd_Old

Dim apstrUpdateDate_New 
Dim apstrUpdateDate_Old 

Dim aplngShimebi_Shain_New     
Dim aplngGatsudoFlg_Shain_New  
Dim aplngShimebi_PA_New        
Dim aplngGatsudoFlg_PA_New     
Dim aplngJinkenhiKbn_New       
Dim aplngJinkenhiMarumeKbn_New
Dim aplngKingakuHasuu_New      
Dim aplngGekkyuuKeijo_New      
Dim aplngKoutsuhiKeijo_New     
Dim apstrCountName1_New        
Dim apstrCountName2_New        
Dim apstrCountName3_New        

Dim aplngShimebi_Shain_Old     
Dim aplngGatsudoFlg_Shain_Old  
Dim aplngShimebi_PA_Old        
Dim aplngGatsudoFlg_PA_Old     
Dim aplngJinkenhiKbn_Old       
Dim aplngJinkenhiMarumeKbn_Old
Dim aplngKingakuHasuu_Old      
Dim aplngGekkyuuKeijo_Old      
Dim aplngKoutsuhiKeijo_Old     
Dim apstrCountName1_Old        
Dim apstrCountName2_Old        
Dim apstrCountName3_Old     
       
Dim aplngKoutsuhi_New
Dim aplngKoutsuhi_Old


Dim aplngCount1Tanka_New   
Dim aplngCount2Tanka_New   
Dim aplngCount3Tanka_New   
Dim aplngCount1KeijoKbn_New
Dim aplngCount2KeijoKbn_New
Dim aplngCount3KeijoKbn_New

Dim aplngCount1Tanka_Old   
Dim aplngCount2Tanka_Old   
Dim aplngCount3Tanka_Old   
Dim aplngCount1KeijoKbn_Old
Dim aplngCount2KeijoKbn_Old
Dim aplngCount3KeijoKbn_Old

Dim aparrTankaJikanTbl_New()
Dim aparrTankaJikanCnt_New
Dim aparrTankaJikanTbl_Old()
Dim aparrTankaJikanCnt_Old

Dim apblnStaffKihonUpdateFlg        '基本設定変更履歴確認ボタン表示フラグ


Dim apblnOuenKoutsuhiDispFlg        '応援交通費表示フラグ
Dim apblnOuenKoutsuhiUpdateFlg      '応援交通費変更履歴確認ボタン表示フラグ
           
Dim aplngBushoCd_New            
Dim apstrNewTenpoDateFrom_New   
Dim aplngNewTenpoCd_New         
Dim aplngNewBushoCd_New         
Dim aplngSalaryKbn_New          
Dim aplngKihonTanka_New         
Dim aplngTanka1_New             
Dim aplngTanka2_New             
Dim aplngTanka3_New             
Dim aplngTanka4_New             
Dim aplngTankaUpTekiyo_New      
Dim aplngNikkyu_New             
Dim aplngGekkyu_New             
Dim apstrNewTankaDateFrom_New   
Dim aplngNewKihonTanka_New      
Dim aplngNewTanka1_New          
Dim aplngNewTanka2_New          
Dim aplngNewTanka3_New          
Dim aplngNewTanka4_New          
Dim aplngNewTankaUpTekiyo_New   
Dim aplngNewNikkyu_New          
Dim aplngNewGekkyu_New          
Dim aplngKoutsuhiKbn_New        
Dim aplngKoutsuhiMax_New        
Dim apstrNewKoutsuhiDateFrom_New
Dim aplngNewKoutsuhi_New        
Dim apstrTenpoName_New
Dim apstrBushoName_New
Dim apstrNewTenpoName_New
Dim apstrNewBushoName_New
Dim apstrStaffKbn_New
       
Dim aplngBushoCd_Old            
Dim apstrNewTenpoDateFrom_Old   
Dim aplngNewTenpoCd_Old      
Dim aplngNewBushoCd_Old      
Dim aplngSalaryKbn_Old      
Dim aplngKihonTanka_Old
Dim aplngTanka1_Old
Dim aplngTanka2_Old
Dim aplngTanka3_Old
Dim aplngTanka4_Old
Dim aplngTankaUpTekiyo_Old      
Dim aplngNikkyu_Old             
Dim aplngGekkyu_Old            
Dim apstrNewTankaDateFrom_Old 
Dim aplngNewKihonTanka_Old     
Dim aplngNewTanka1_Old         
Dim aplngNewTanka2_Old        
Dim aplngNewTanka3_Old         
Dim aplngNewTanka4_Old         
Dim aplngNewTankaUpTekiyo_Old 
Dim aplngNewNikkyu_Old     
Dim aplngNewGekkyu_Old         
Dim aplngKoutsuhiKbn_Old      
Dim aplngKoutsuhiMax_Old       
Dim apstrNewKoutsuhiDateFrom_Old
Dim aplngNewKoutsuhi_Old      
Dim apstrTenpoName_Old
Dim apstrBushoName_Old
Dim apstrNewTenpoName_Old
Dim apstrNewBushoName_Old
Dim apstrStaffKbn_Old

Dim apMeisaiTbl()
Dim apMeisaiCnt

Dim apReCalcMeisaiTbl()
Dim apReCalcMeisaiCnt

Dim apMeisaiKoutsuhiTbl()
Dim apMeisaiKoutsuhiCnt

Dim apRirekiDateTbl()
Dim apRirekiDateCnt

%>
