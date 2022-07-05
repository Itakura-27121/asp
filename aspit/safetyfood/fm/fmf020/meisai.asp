<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="htmlcommon.asp"-->
<!--#INCLUDE FILE="crwcommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: FDB商品情報登録画面
'*  更新履歴　　  : 2008/12/18  新規作成  by 土井
'*          　　  : 2009/04/09  Rev 9.4.9 メーカー対応　by 土井
'*				  : 2009/11/04  Rev 9.11.4 企業による商品情報登録など　by 橋本
'*                : 2010/01/06  入力チェックDLL可対応 by 池松
'*		  		  : 2010/06/15  Rev 10.6.15 WK保持時間の取得バグ修正 by M.Iiduka
'*		  		  : 2010/06/17  Rev 10.6.17 ﾛｸﾞの追加(出力の制御はxDebugLog内に記載) by 西野
'*				  : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*				  : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*				  : 2014/06/18 Rev 14.4.24 食の安心１次不具合対応 by 鶴田
'*                : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*                : Rev 21.7.16  【保守対応】 No.269 商品情報が登録できない(help-6895) by 鈴木
'*                : Rev 22.6.3   No.278 食の安心情報サービス　アレルゲン項目追加対応（s-1128） by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<!--#INCLUDE FILE="javascript.asp"-->
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	Dim agstrHyojiFlg		'表示ﾌﾗｸﾞ
	Dim agstrGyosyaCD		'業者ｺｰﾄﾞ
	Dim agstrMakerCD		'ﾒｰｶｰｺｰﾄﾞ
	Dim agstrMakerPrvCD		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agstrCmGoodsCD		'共通商品ｺｰﾄﾞ
	Dim agstrMakerCDkbn		'ﾒｰｶｰｺｰﾄﾞ区分
	Dim agstrMakerNM			'ﾒｰｶｰ名称
	Dim agstrMakerNMKana		'ﾒｰｶｰｶﾅ名称
	Dim agstrMakerNMRyaku		'ﾒｰｶｰ略称
	Dim agstrMakerNMRyakuKana	'ﾒｰｶｰ略称ｶﾅ名称
	Dim agAspitMakerCD			'ASPITﾒｰｶｰCD
	Dim agPbNbCD            'PB/NB分類コード
	
	Dim agintMeisaiFlg		'0:新規画面表示  1:ﾜｰｸﾃﾞｰﾀ画面表示
	Dim agintMeisaiFlg2		'0:新規画面表示  1:ﾜｰｸﾃﾞｰﾀ画面表示
	Dim agstrWorkData()		'未完了ﾃﾞｰﾀ
	Dim agstrTmpData()		'一時保存ﾃﾞｰﾀ
	Dim agstrHissData()		'必須項目
	Dim agHissDataCnt		'必須項目配列数
	Dim agstrTitle()		'ｶﾃｺﾞﾘｰﾃﾞｰﾀ
	Dim agstrCtgryData()	'ｶﾃｺﾞﾘ別ﾃﾞｰﾀ
	Dim agstrCtgryID		'ｶﾃｺﾞﾘｰ区分
	Dim agstrWkTime			'作成日時
	Dim agstrPhase			'処理ﾌｪｰｽﾞ
	Dim agstrWkTble			'登録ﾃｰﾌﾞﾙ名
	Dim agstrInputData()	'登録中ﾃﾞｰﾀ
	Dim agstrMessage		'ﾒｯｾｰｼﾞ
	Dim agTableName(16)
	Dim agMsgFlg			'更新完了後のﾒｯｾｰｼﾞﾎﾞｯｸｽ表示ﾌﾗｸﾞ
	Dim agstrErrMstKbn(100)	'ｴﾗｰﾏｽﾀ区分
	Dim agstrErrKomoku(100)	'ｴﾗｰ項目名
	Dim agstrErrNaiyo(100)		'ｴﾗｰ内容
	Dim agstrErrPopup
	Dim agstrCategoryName
	Dim agstrCtgry0Cnt
	Dim agJishaKubun		'自社登録商品区分
	Dim agHissuKoumoku()	'必須設定項目
	Dim agRirekiTableName(16)	'履歴ﾃｰﾌﾞﾙ名
	Dim agMastCtgryId		'ﾏｽﾀ識別CD
	Dim agKosin
	Dim agSinkiFlg
	Dim agKanrenUserID		'仕入先ﾛｸﾞｲﾝ時の関連ﾕｰｻﾞID
	Dim agstrITF()			'企業で登録時のITFコード
	Dim agstrSelectITF		'企業で登録時に選択したITFコード
	Dim agblTblFlg			'ﾃｰﾌﾞﾙ判定ﾌﾗｸﾞ　0：既存ﾏｽﾀ　1：_企業ﾏｽﾀ
	Dim agintRirekiMax		'履歴保持件数
	Dim agHozonData(6)      '一時保存ﾃﾞｰﾀｷｰ
	Dim apHyoujyunzeiritsu  '消費税率
	Dim apKeigenzeiritsu    '軽減税率
	
	Dim agstrTransferMakerName 'ﾏｽﾀ遷移用HIDDENﾒｰｶｰ名
	Dim agstrTransferItemName  'ﾏｽﾀ遷移用HIDDEN商品名・長
	Dim agstrTransferMakerItemKana 'ﾏｽﾀ遷移用HIDDENﾒｰｶｰ正式商品名(ｶﾅ)

	Const CON_FLG_RESIST = 1 '商品情報登録用フラグ
	Dim agstrWarnPopup
	Dim agintErrFlg          '入力チェック異常終了判定用
	agintErrFlg = 0
	agstrWarnPopup = 0
	
    apHyoujyunzeiritsu    = Request("hidHyoujyunzeiritsu")
    apKeigenzeiritsu  = Request("hidKeigenzeiritsu")    

	agKosin = Request("Kosin")
	agSinkiFlg = Request("SinkiFlg")

	agTableName(0) = "M_FDB商品情報_商品基本他"
	agTableName(1) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agTableName(2) = "M_FDB商品情報_価格他"
	agTableName(3) = "M_FDB商品情報_計算用栄養成分"
	agTableName(4) = "M_FDB商品情報_表示1"
	agTableName(5) = "M_FDB商品情報_表示2"
	agTableName(6) = "M_FDB商品情報_表示用栄養成分"
	agTableName(7) = "M_FDB商品情報_品質一般"
	agTableName(8) = "M_FDB商品情報_品質詳細"
	agTableName(9) = "M_FDB商品情報_品質詳細2"
	agTableName(10) = "M_FDBITF情報"
	agTableName(11) = "M_FDB内訳情報"
	agTableName(12) = "M_FDB画像情報"
	agTableName(13) = "M_FDBASPIT使用期間"
	agTableName(14) = "M_FDBﾒｰｶｰ登録商品_IN"
	agTableName(15) = "M_FDB公開商品設定"
	agTableName(16) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"

	agRirekiTableName(0) = "M_履歴_FDB商品情報_商品基本他"
	agRirekiTableName(1) = "M_履歴_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agRirekiTableName(2) = "M_履歴_FDB商品情報_価格他"
	agRirekiTableName(3) = "M_履歴_FDB商品情報_計算用栄養成分"
	agRirekiTableName(4) = "M_履歴_FDB商品情報_表示1"
	agRirekiTableName(5) = "M_履歴_FDB商品情報_表示2"
	agRirekiTableName(6) = "M_履歴_FDB商品情報_表示用栄養成分"
	agRirekiTableName(7) = "M_履歴_FDB商品情報_品質一般"
	agRirekiTableName(8) = "M_履歴_FDB商品情報_品質詳細"
	agRirekiTableName(9) = "M_履歴_FDB商品情報_品質詳細2"
	agRirekiTableName(10) = "M_履歴_FDBITF情報"
	agRirekiTableName(11) = "M_履歴_FDB内訳情報"
	agRirekiTableName(12) = "M_履歴_FDB画像情報"
	agRirekiTableName(13) = "M_履歴_FDBASPIT使用期間"
	agRirekiTableName(14) = "M_履歴_FDBﾒｰｶｰ登録商品"
	agRirekiTableName(15) = "M_履歴_FDB公開商品設定"
	agRirekiTableName(16) = "M_履歴_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"

	Redim agHissuKoumoku(-1)
	
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
		agstrGyosyaCD = 0
		agAspitMakerCD = SESSION("wk_ComCd")
	else
		agstrGyosyaCD = SESSION("wk_ComCd")
		agAspitMakerCD = 0
	end if
	
	'ｷｰ項目の引継ぎ
	if Request("hyojiFlg")="0" or isnull(Request("hyojiFlg")) or agSinkiFlg="1" then
		agstrHyojiFlg = 0		'表示ﾌﾗｸﾞ
		agstrMakerCDKbn = Request("wkMakerCdKbn")		'ﾒｰｶｰｺｰﾄﾞ区分		
		agstrMakerCD = Request("wkMakerCd")				'ﾒｰｶｰｺｰﾄﾞ
		agstrMakerPrvCD	=Request("wkMakerPrvCd")		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		agstrCmGoodsCD = Request("wkCmGoodsCd")			'共通商品ｺｰﾄﾞ
	else
		agstrHyojiFlg = Request("hyojiFlg")		'表示ﾌﾗｸﾞ
		agstrGyosyaCD = Request("gyosyaCd")		'業者ｺｰﾄﾞ
		agstrMakerCD = Request("makerCd")		'ﾒｰｶｰｺｰﾄﾞ
		agstrMakerPrvCD	=Request("makerPrvCd")	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		agstrCmGoodsCD = Request("cmGoodsCd")	'共通商品ｺｰﾄﾞ
	end if
	
	if agstrMakerCD="" or agstrMakerPrvCD="" or agstrCmGoodsCD="" then
		agstrHyojiFlg = 0	
	end if
	
	'ﾏｽﾀ識別CD
	if Request("hidMastCtgryId")<>"" then
		agMastCtgryId = Request("hidMastCtgryId")
	else
		agMastCtgryId = Request("SelectID")
	end if
		
	'選択ｶﾃｺﾞﾘｰCD
	if Request("hidCtgryId")="" then
		agstrCtgryID = 0
	else
		agstrCtgryID = cint(Request("hidCtgryId"))
	end if
	
	'作成日時
	if Request("hidWkTime")="" or Request("hidHyojiFlg") = "copy" then
		agstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		agstrWkTime=Request("hidWkTime")
	end if
	
	'処理ﾌｪｰｽﾞ
	if Request("hidPhase")="" then
		agstrPhase = 0
	else
		agstrPhase = Request("hidPhase")
	end if
	
	'登録先ﾃｰﾌﾞﾙ名
	if Request("hidWkTbl")="" then
		agstrWkTble = "M_FDB商品情報_商品基本他"
	else
		agstrWkTble = Request("hidWkTbl")
	end if
	
	select case Request("fileKbn")
	case "9","10"
		agstrWkTble = "M_FDB商品情報_品質詳細"
		agstrPhase = 1
	case "99"
		agstrWkTble = "M_FDBASPIT使用期間"
		agstrPhase = 1
	end select

	if Request("hyojiFlg") <> "2" then
		agstrWkTble = "W" & agstrWkTble
	end if
	
	'メッセージの初期化
	agstrMessage = ""
	
	agMsgFlg = 0
	agstrErrPopup = 0
	agstrCategoryName=""
		
	call Main()

	'データベース切断
	call cfCloseDatabase
	

'【遷移ﾊﾟﾀｰﾝ】Request    hidHyojiFlg  hidPhase  hyojiFlg
'--------------------------------------------------------
'■新規・初期                 -          -         0
'■新規・画面遷移             -          1         0
'■新規・登録実行          execute       0         0 
'  ⇒touroku.asp  
'■[新規登録]押下            new         2         0
'  (コマンド、明細)   
'■読込（未完了）           read         2        0,1  
'■読込（一時保存）       readHozon      2        0,1  
'■更新・初期                 -          -         1
'■更新・画面遷移             -          1         1
'■更新実行                execute       0         1
'  ⇒touroku.asp
'■更新続行                  upd         2         1
'  (未完了画面からの)
'■画像登録⇒設定             -          2        0,1
'■削除                      del         0         1
'■ITF選択/公開設定から    execute2      0        0,1
'  ⇒touroku.asp
'■ITF選択/公開設定から       -          3        0,1
'  商品登録に戻る
'■[複写登録]押下           copy         2         0 
'■一時保存                 hozon        1        0,1
'■一時保存後の戻る       hozonAfter     1        0,1

'■■■Main■■■■■■■■■■■■■■■■■■■■■■■
sub Main()

Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		call asDisplayMsg(99)
		exit sub
	end if
	
	agintMeisaiFlg = 0   '未完了データなし
	agintMeisaiFlg2 = 0  '一時保存データなし
	
	'【メーカーログイン】メーカー情報取得
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
		if Not(asGetMakerCode()) then exit sub
	end if
	
	'【仕入先ログイン】関連ﾕｰｻﾞIDの存在ﾁｪｯｸ
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
	
		'閲覧モード時、関連付けを行わない
		'if Request("hyojiFlg")<>"2" then
			if Not(asGetKanrenUserId()) then exit sub
		'end if
		
	end if
	
	'【メーカーログイン】関連ユーザ有り
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		agstrGyosyaCD = 0
	end if
	
	'必須項目の取得（各企業で設定したもの）
	if Not(asSetHissuKoumoku()) then exit sub
	
	'自社登録商品の判定
	'hyojiFlg:2⇒閲覧 
	'"FMF025"⇒[照会からの遷移]企業登録かつ本部ログイン時 or [企業食材からの遷移]登録or更新ﾓｰﾄﾞ
	if Request("hyojiFlg")<>"2" and SESSION("PROCID") = "FMF025" then
		agJishaKubun = 1
		agblTblFlg = 1
		agstrGyosyaCD = SESSION("Wk_ComCD")
	elseif Request("hyojiFlg")="2" and SESSION("PROCID") = "FMF025" and SESSION("wk_ComCd")=agstrGyosyaCD then
		agJishaKubun = 1
		agblTblFlg= 1
		agstrGyosyaCD = SESSION("Wk_ComCD")
	elseif Request("JisyaSyohin")="1" then
		agJishaKubun = 1
		agblTblFlg= 1
		agstrGyosyaCD = SESSION("Wk_ComCD")
	else 
		agJishaKubun = 0
		If IsEmpty(agstrGyosyaCD) then
			agblTblFlg = 0
		else
			call asGetKigyoMaster() '[M_FDB商品情報_商品基本他_企業]の取得
		end if
	end if 
	
	'企業での商品登録時のIFTｺｰﾄﾞ選択値
	if Request("hidITFSelect")<>"" then
		agstrSelectITF = Request("hidITFSelect")
	end if
	
	'ファイルダウンロード
	if Request("hidBtnClick") = "download" then
		call afFileDL
		exit sub
	end if
	
	'更新ﾓｰﾄﾞの場合、ﾒｰｶｰｺｰﾄﾞ区分を取得
	if Request("hyojiFlg") = "1" then
		call afGetMakerCdKbn()
	end if
	
	'明細ヘッダ項目数を取得
	if Request("hidMastCtgryId")="" then	
		if Not(afGetHeadColumnCount(Request("selectID"))) then
			exit sub
		end if
	else	
		if Not(afGetHeadColumnCount(Request("hidMastCtgryId"))) then
			exit sub
		end if
	end if
	
	'表示ﾌﾗｸﾞ
	'初期表示時は""。↓どこにも当てはまらない
	select case Request("hidHyojiFlg")
	case "new"	    '◆新規登録
		agSinkiFlg=1
		if cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="" then
			agstrHyojiFlg = 0
			agstrMakerCD = ""
			agstrMakerPrvCD = ""
			agstrCmGoodsCD = ""
			agstrMakerNM = ""			
			agstrMakerNMKana = ""
			agstrMakerNMRyaku = ""
			agstrMakerNMRyakuKana = ""
		else
			agstrMakerPrvCD = ""
			agstrCmGoodsCD = ""
		end if
		
		'更新ﾓｰﾄﾞから新規登録ボタンを押下した場合
		if Request("hidOldWkTime")<>"" then
			'いったんﾜｰｸにおとしたﾃﾞｰﾀを削除する
			if Not(afDeleteWorkT()) then
				exit sub
			end if
		end if
		
	case "upd"	    '◆更新続行(読込表示されていたが読込せず)
		if Not(afInsertMasterTtoWorkT()) then
			exit sub
		end if
		agstrHyojiFlg = 1
		
	case "copy"	    '◆複写登録
		objConn.BeginTrans 'トランザクション開始
		if Not(afInsertWorkTtoWorkT(0)) then
			objConn.RollbackTrans 'ロールバック
			exit sub
		end if
		objConn.CommitTrans 'コミット
		agstrHyojiFlg = 0
		
	case "read"     '◆未完了ﾃﾞｰﾀ読込み
		if Not(afReadDataUpdate(Request("hidWKReadIndex"))) then
			exit sub
		end if
		call afRepeatChk2()
		agstrHyojiFlg = 1

	case "readHozon","hozonAfter" '◆一時保存ﾃﾞｰﾀ読込み '◆一時保存からの戻り
		'TMP⇒WK
		if Not(afReadHozonDataInsert(Request("hidWKReadIndex"))) then
			exit sub
		end if
		call afRepeatChk2()
		agstrHyojiFlg = 1
			
	case "hozon"    '◆一時保存
		If Request("hidNoDataFlg") = "0" then
			'WK⇒WK
			if Not(afUpdate(agstrCtgryID)) then
				exit sub
			end if
			'WK⇒TMP
			objConn.BeginTrans 'トランザクション開始
			if Not(afInsertWorkTtoWorkT(1)) then
				objConn.RollbackTrans 'ロールバック
				exit sub
			end if
			objConn.CommitTrans 'コミット
		End If

		
		select case CStr(Request("hidMenuMoveFlg"))
		case "1"
			%>
			<script language="JavaScript">
			<!--
				parent.fraCommand.frmMenu.submit(); //ﾒﾆｭｰに戻る
			//-->
			</script>
			<%
		case "2"
			%>
			<script language="JavaScript">
			<!--
				parent.window.close(); //画面を閉じる
			//-->
			</script>
			<%
		case else
			'一時保存成功時、遷移選択画面
'2014/05/08 Upd Start
			'call asHozonEditHTML
			If Request("hidNoDataFlg") = "0" then
				call asHozonEditHTML(False)
			Else
				call asHozonEditHTML(True)
			End If
'2014/05/08 Upd End
		end select
		
		exit sub
		
	case "del"      '◆ﾏｽﾀﾃﾞｰﾀ削除
		if Not(afDeleteMasterT()) then
			call asDisplayMsg(14)
			exit sub
		else
			if CStr(Request("hidTmpReadFlg")) = "0" then
				call asDisplayMsg(13)
			else
				call asDisplayMsg(15)
			end if
			exit sub		
		end if
		
	end select
    
    '処理ﾌｪｰｽﾞ別に処理
    select case agstrPhase
	case 0	'初期表示
		'新規･更新ﾓｰﾄﾞの場合
		if Request("hyojiFlg")<>"2" then
			'ﾜｰｸﾃｰﾌﾞﾙより未完了のﾃﾞｰﾀを取得
			if Not(afGetWorkData()) then
				exit sub
			end if
			'TMPﾃｰﾌﾞﾙより一時保存のﾃﾞｰﾀを取得
			if Not(afGetTmpData()) then
				exit sub
			end if	
		end if
		'未完了ﾃﾞｰﾀ表示
		if agintMeisaiFlg = 1 or agintMeisaiFlg2 = 1 then
			call asEditHTMLWork
			exit sub
		end if
	
	case 1	'初期表示後の画面遷移時（新規/更新モード）
		if Request("fileKbn")="9" or Request("fileKbn")="10" or Request("fileKbn")="99" then
			if Not(afUpdate(agstrCtgryID)) then
				exit sub
			end if
		else
			'ｷｰ項目の重複ﾁｪｯｸ
			select case afRepeatChk()
			case 0	'重複ﾃﾞｰﾀ無し
				'ﾜｰｸﾃｰﾌﾞﾙへの更新処理
				if Request("hyojiFlg")<>"2" then '閲覧モードでない場合
					if Not(afUpdate(agstrCtgryID)) then
						exit sub
					end if
				end if
				'新規登録後、更新ﾓｰﾄﾞに変更
				agstrHyojiFlg = 1
			case 1	'重複ﾃﾞｰﾀ有り（新規モードで重複）
				agstrCtgryID = 0
				agMastCtgryId = 0
				if Not(afUpdate(agstrCtgryID)) then
					exit sub
				end if
				if Not(afGetHeadColumnCount(agMastCtgryId)) then
					exit sub
				end if
				'ﾜｰｸからﾃﾞｰﾀ取得
				if Not(afGetWKDataNow()) then
					exit sub
				end if	
				'call asEditHTML
				%>
				<script language="JavaScript">
				<!--
					parent.fraList.document.frmList.selectID.value=0
					parent.fraList.document.frmList.hidSelectID.value=0
					parent.fraList.document.frmList.hidBeforeSelectID.value=0
					parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
					parent.fraList.document.frmList.submit();
				//-->
				</script>
				<%
				'exit sub
			case 99	'ｴﾗｰ
				exit sub
			end select

			'ITFコード・内訳コードが重複した場合の対応
			select case agITFDupFlg
				case 1:
					'List.aspのITF情報登録画面の遷移しようとして重複エラーがあった場合、ITF情報登録画面に戻す
					agMastCtgryId = 1
					if Not(afGetHeadColumnCount(agMastCtgryId)) then
						exit sub
					end if
					'JAVAスクリプトでList.aspの表示をITF情報登録画面ものに戻す
				%>
				<script language="JavaScript">
				<!--
					parent.fraList.document.frmList.selectID.value=1
					parent.fraList.document.frmList.hidSelectID.value=1
					parent.fraList.document.frmList.hidBeforeSelectID.value=1
//					parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
					parent.fraList.document.frmList.submit();
				//-->
				</script>
				<%
				case 2:
					'List.aspの内訳情報登録画面の遷移しようとして重複エラーがあった場合、内訳情報登録画に戻す
					agMastCtgryId = 2
					if Not(afGetHeadColumnCount(agMastCtgryId)) then
						exit sub
					end if
					'JAVAスクリプトでList.aspの表示を内訳情報登録画面ものに戻す
				%>
				<script language="JavaScript">
				<!--
					parent.fraList.document.frmList.selectID.value=2
					parent.fraList.document.frmList.hidSelectID.value=2
					parent.fraList.document.frmList.hidBeforeSelectID.value=2
//					parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
					parent.fraList.document.frmList.submit();
				//-->
				</script>
				<%
			end select

		end if

	case 2  
	case 3	'商品情報の修正で戻った場合
		'ﾒｰｶｰ登録商品情報をﾜｰｸﾃｰﾌﾞﾙへ更新
		if Not(afUpdateMaker()) then
			exit sub
		end if
	end select


	'画像データ削除
	if Request("hidBtnClick") = "delete" then
		'ﾜｰｸからﾃﾞｰﾀ削除
		if Not(afGetWKDataDelete()) then exit sub
	end if
	
	select case Request("hyojiFlg")
	case "1"	'更新
		if agintMeisaiFlg = 0 and agKosin="" then
			if Not(afInsertMasterTtoWorkT()) then
				exit sub
			end if
			agKosin = agintMeisaiFlg
		end if
		'ﾜｰｸからﾃﾞｰﾀ取得
		if Not(afGetWKDataNow()) then
			exit sub
		end if
	case "2"	'閲覧
		if Not(afGetMstDataNow()) then
			exit sub
		end if
	case else
		'ﾜｰｸからﾃﾞｰﾀ取得
		if Not(afGetWKDataNow()) then
			exit sub
		end if
	end select

	'項目表示
	if agMastCtgryId<>3 then	'画像以外
		call asEditHTML
	else	'画像の場合
		select case Request("hidBtnClick")
		case "edit"	'登録･編集
			call asGazoMeisaiHTML		
		case "confirm"
			call asGazoMeisaiHTML
		case else
			call asGazoEditHTML
		end select
	end if
	
end Sub
%>

<% 
function afReadDataUpdate(ByVal pIndex)
'************************************************************************
'*  関数名　　: afReadDataUpdate() 
'*  版数　　　: 001
'*  機能概要　: 読込みﾜｰｸﾃﾞｰﾀを更新
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xSessionID	'読込みｾｯｼｮﾝID
Dim xSessionID2	'読込みｾｯｼｮﾝID
Dim xDateTime	'読込み操作日時
Dim xDateTime2	'読込み操作日時
Dim xGyosyaCD	'読込み業者ｺｰﾄﾞ
Dim xGyosyaCD2	'読込み業者ｺｰﾄﾞ
Dim xMakerCDKbn	'読込みﾒｰｶｰｺｰﾄﾞ区分
Dim xMakerCDKbn2'読込みﾒｰｶｰｺｰﾄﾞ区分
Dim xMakerCD	'読込みﾒｰｶｰｺｰﾄﾞ
Dim xMakerCD2	'読込みﾒｰｶｰｺｰﾄﾞ
Dim xMakerPvCD	'読込みﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim xMakerPvCD2	'読込みﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim xShohinCD	'読込み共通商品ｺｰﾄﾞ
Dim xShohinCD2	'読込み共通商品ｺｰﾄﾞ
Dim xIdx

	afReadDataUpdate = false

	on error resume next

	xSessionID = Split(Request("hidWKSessionID"),",")
	xSessionID2 = Trim(xSessionID(pIndex))
	xDateTime = Split(Request("hidWKDateTime"),",")
	xDateTime2 = Trim(xDateTime(pIndex))
	xGyosyaCD = Split(Request("hidWKGyosyaCD"),",")
	xGyosyaCD2 = Trim(xGyosyaCD(pIndex))
	xMakerCDKbn = Split(Request("hidWKMakerCDKbn"),",")
	xMakerCDKbn2 = Trim(xMakerCDKbn(pIndex))
	xMakerCD = Split(Request("hidWKMakerCD"),",")
	xMakerCD2 = Trim(xMakerCD(pIndex))
	xMakerPvCD = Split(Request("hidWKMakerPvCD"),",")
	xMakerPvCD2 = Trim(xMakerPvCD(pIndex))
	xShohinCD = Split(Request("hidWKShohinCD"),",")
	xShohinCD2 = Trim(xShohinCD(pIndex))
	
	objConn.BeginTrans
	Call xDebugLog("meisai.asp","afReadDataUpdate",0,"","","","") '★★★デバッグログ
	
	for xIdx = 0 to 13
		xSql = "UPDATE W" & agTableName(xIdx) & " SET "
		xSql = xSql & "SESSIONID='" & Session.SessionID & "', "
		xSql = xSql & "作成日時='" & agstrWkTime & "' "
		xSql = xSql & "WHERE SESSIONID='" & xSessionID2 & "' "
		xSql = xSql & "AND 作成日時='" & xDateTime2 & "' "
		xSql = xSql & "AND 業者CD=" & xGyosyaCD2 & " "
		xSql = xSql & "AND メーカーコード='" & xMakerCD2 & "' "
		xSql = xSql & "AND メーカープライベートコード='" & xMakerPvCD2 & "' "
		xSql = xSql & "AND 共通商品コード='" & xShohinCD2 & "' "
		Call xDebugLog("meisai.asp","afReadDataUpdate",3,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afReadDataUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			Call xDebugLog("meisai.asp","afReadDataUpdate",2,xMakerCD,xMakerPvCD,xShohinCD,xSql) '★★★デバッグログ
			exit function
		end if
	next
	'2014/06/18 Add Start
		xSql = "UPDATE W" & agTableName(14) & " SET "
		xSql = xSql & "SESSIONID='" & Session.SessionID & "', "
		xSql = xSql & "作成日時='" & agstrWkTime & "' "
		xSql = xSql & "WHERE SESSIONID='" & xSessionID2 & "' "
		xSql = xSql & "AND 作成日時='" & xDateTime2 & "' "
'		xSql = xSql & "AND 業者CD=" & xGyosyaCD2 & " "
		xSql = xSql & "AND メーカーコード='" & xMakerCD2 & "' "
		xSql = xSql & "AND メーカープライベートコード='" & xMakerPvCD2 & "' "
		xSql = xSql & "AND 共通商品コード='" & xShohinCD2 & "' "
		Call xDebugLog("meisai.asp","afReadDataUpdate",3,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afReadDataUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			Call xDebugLog("meisai.asp","afReadDataUpdate",2,xMakerCD,xMakerPvCD,xShohinCD,xSql) '★★★デバッグログ
			exit function
		end if
	'2014/06/18 Add End	
	objConn.CommitTrans
	Call xDebugLog("meisai.asp","afReadDataUpdate",1,"","","","") '★★★デバッグログ

	agstrGyosyaCD = xGyosyaCD2
	agstrMakerCDKbn = xMakerCDKbn2
	agstrMakerCD = xMakerCD2
	agstrMakerPrvCD = xMakerPvCD2
	agstrCmGoodsCD = xShohinCD2
	
	afReadDataUpdate = true

end function
%>

<% 
function afReadHozonDataInsert(ByVal pIndex)
'************************************************************************
'*  関数名　　: afReadHozonDataInsert() 
'*  版数　　　: 001
'*  機能概要　: 読込みTMPﾃﾞｰﾀをWKへ
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/07/04 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp

Dim xDateTime	'読込み操作日時
Dim xDateTime2	'読込み操作日時
Dim xGyosyaCD	'読込み業者ｺｰﾄﾞ
Dim xGyosyaCD2	'読込み業者ｺｰﾄﾞ
Dim xKigyoCD	'読込み企業ｺｰﾄﾞ
Dim xKigyoCD2	'読込み企業ｺｰﾄﾞ
Dim xMakerCD	'読込みﾒｰｶｰｺｰﾄﾞ
Dim xMakerCD2	'読込みﾒｰｶｰｺｰﾄﾞ
Dim xMakerPvCD	'読込みﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim xMakerPvCD2	'読込みﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim xShohinCD	'読込み共通商品ｺｰﾄﾞ
Dim xShohinCD2	'読込み共通商品ｺｰﾄﾞ
Dim xIdx

	afReadHozonDataInsert = false

	on error resume next

	xDateTime = Split(Request("hidTmpDateTime"),",")
	xDateTime2 = Trim(xDateTime(pIndex))
	xGyosyaCD = Split(Request("hidTmpGyosyaCD"),",")
	xGyosyaCD2 = Trim(xGyosyaCD(pIndex))
	xKigyoCD = Split(Request("hidTmpKigyoCD"),",")
	xKigyoCD2 = Trim(xKigyoCD(pIndex))
	xMakerCD = Split(Request("hidTmpMakerCD"),",")
	xMakerCD2 = Trim(xMakerCD(pIndex))
	xMakerPvCD = Split(Request("hidTmpMakerPvCD"),",")
	xMakerPvCD2 = Trim(xMakerPvCD(pIndex))
	xShohinCD = Split(Request("hidTmpShohinCD"),",")
	xShohinCD2 = Trim(xShohinCD(pIndex))
	
	objConn.BeginTrans
	Call xDebugLog("meisai.asp","afReadHozonDataInsert",0,"","","","") '★★★デバッグログ
	
	'一時保持情報登録
	'一旦削除してから（一時保存から登録に戻る場合もあるので）
	xSql = ""
	xSql = xSql & "DELETE FROM WM_FDB一時保存情報 "
	xSql = xSql & " WHERE SESSIONID ='" & session.SessionID & "'"
	xSql = xSql & " AND 作成日時 ='" & agstrWkTime & "'"
	
	Call xDebugLog("meisai.asp","afReadHozonDataInsert",3,"","","",xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afReadHozonDataInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		Call xDebugLog("meisai.asp","afReadHozonDataInsert",2,"","","",xSql) '★★★デバッグログ
		exit function
	end if
	
	xSql = ""
	xSql = xSql & "INSERT INTO WM_FDB一時保存情報 VALUES("
	xSql = xSql & "'" & session.SessionID & "','" & agstrWkTime & "',"
	xSql = xSql & xGyosyaCD2 & "," & xKigyoCD2 & ",'"
	xSql = xSql & xMakerCD2 & "','" & xMakerPvCD2 & "','"
	xSql = xSql & xShohinCD2 & "','" & xDateTime2 & "')"
	
	Call xDebugLog("meisai.asp","afReadHozonDataInsert",3,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afReadHozonDataInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		Call xDebugLog("meisai.asp","afReadHozonDataInsert",2,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
		exit function
	end if
	
	'各FDBマスタに登録 TMP⇒WK
	for xIdx = 0 to 15
		
		If (xIdx <> 14) And (xIdx <> 15) Then
			xSql = "INSERT INTO W" & agTableName(xIdx) & " "
			
			if xIdx = 0 then '商品基本他
				if agblTblFlg=1 then
					xSql = xSql & " SELECT '" & session.SessionID & "','" & agstrWkTime & "'," & Request("hyojiFlg") & ",企業CD,"
				else
					xSql = xSql & " SELECT '" & session.SessionID & "','" & agstrWkTime & "'," & Request("hyojiFlg") & ",業者CD,"
				end if
			else
				if agblTblFlg=1 then
					xSql = xSql & " SELECT '" & session.SessionID & "','" & agstrWkTime & "',企業CD,"
				else
					xSql = xSql & " SELECT '" & session.SessionID & "','" & agstrWkTime & "',業者CD,"
				end if
			end if
			
			xSql = xSql & afSqlColumn(xIdx) 'SQL項目部作成
			'ﾕｰｻﾞID、更新日時
			if agKanrenUserID<>"" then
				xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "' "
			else
				xSql = xSql & "'" & Session("LogonID") & "', '" & agstrWkTime & "' "
			end if
			If xIdx = "1" Then
				'アレルゲンの場合のみ末尾に特定ユーザ項目
				xSql = xSql & ",[アレルギー物質：アーモンド] "
			End If
			xSql = xSql & "FROM " & Replace(agTableName(xIdx),"M_","TMP_") & " "
			xSql = xSql & "WHERE 作成日時='" & xDateTime2 & "' "
			xSql = xSql & "AND 業者CD=" & xGyosyaCD2 & " "
			xSql = xSql & "AND 企業CD=" & xKigyoCD2 & " "
			xSql = xSql & "AND メーカーコード='" & xMakerCD2 & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPvCD2 & "' "
			xSql = xSql & "AND 共通商品コード='" & xShohinCD2 & "' "
			
		Else
			
			xSql = "INSERT INTO W" & agTableName(xIdx) & " "
			xSql = xSql & " SELECT '" & session.SessionID & "','" & agstrWkTime & "',"
			
			xSql = xSql & afSqlColumn(xIdx) 'SQL項目部作成
			'ﾕｰｻﾞID、更新日時
			if agKanrenUserID<>"" then
				xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "' "
			else
				xSql = xSql & "'" & Session("LogonID") & "', '" & agstrWkTime & "' "
			end if
			xSql = xSql & "FROM " & Replace(agTableName(xIdx),"M_","TMP_") & " "
			xSql = xSql & "WHERE 作成日時='" & xDateTime2 & "' "
			xSql = xSql & "AND メーカーコード='" & xMakerCD2 & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPvCD2 & "' "
			xSql = xSql & "AND 共通商品コード='" & xShohinCD2 & "' "
			if xIdx<>14 then
				xSql = xSql & " AND 業者CD = " & xGyosyaCD2 & " AND 企業CD =" & xKigyoCD2
			else
				xSql = xSql & " AND ASPITﾒｰｶｰCD=" & agAspitMakerCD
			end if
			
		End If
		
		Call xDebugLog("meisai.asp","afReadHozonDataInsert",3,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afReadHozonDataInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			Call xDebugLog("meisai.asp","afReadHozonDataInsert",2,xMakerCD2,xMakerPvCD2,xShohinCD2,xSql) '★★★デバッグログ
			exit function
		end if
		
	next
	
	objConn.CommitTrans
	Call xDebugLog("meisai.asp","afReadHozonDataInsert",1,"","","","") '★★★デバッグログ

	agstrGyosyaCD = xGyosyaCD2
	agstrMakerCD = xMakerCD2
	agstrMakerPrvCD = xMakerPvCD2
	agstrCmGoodsCD = xShohinCD2
	
	afReadHozonDataInsert = true

end function
%>

<% 
function afGetWorkData()
'************************************************************************
'*  関数名　　: afGetWorkData() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙより未完了のﾃﾞｰﾀを取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/15 Rev 10.6.15 WK保持時間の取得バグ修正 by M.Iiduka
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xSavePeriod '保存期間

	afGetWorkData = false		'戻値初期化
		
	'保存期間取得
	xSql = "SELECT M_ﾃｰﾌﾞﾙ管理.保存期間 FROM M_ﾃｰﾌﾞﾙ管理 WHERE M_ﾃｰﾌﾞﾙ管理.ﾃｰﾌﾞﾙ名 = 'WM_FDB商品情報_商品基本他'"
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_DATA_NONE, SQL_NG
		xSavePeriod = DateAdd("n",-60, Now)
	case SQL_SUCCESS
		If xTemp = "" or IsNull(xTemp) Then
			xSavePeriod = DateAdd("n",-60, Now)
		else
			xSavePeriod = DateAdd("n",-cint(xTemp), Now)
		end if
	end select
	xSavePeriod = Format(xSavePeriod, "yyyy/mm/dd")  & " " & Format(xSavePeriod, "hh:nn:ss")
	
	'未完了ﾃﾞｰﾀ取得
	xSql = "SELECT WM_FDB商品情報_商品基本他.作成日時, "
	xSql = xSql & "WM_FDB商品情報_商品基本他.メーカーコード, "
	xSql = xSql & "WM_FDB商品情報_商品基本他.メーカープライベートコード, "
	xSql = xSql & "WM_FDB商品情報_商品基本他.共通商品コード, "
	xSql = xSql & "WM_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）], "
	xSql = xSql & "(case when COUNT(WM_FDBITF情報.ITFコード)<>0 then '有' else '－' end), "
	xSql = xSql & "(case when COUNT(WM_FDB内訳情報.内訳商品のメーカープライベートコード)<>0 then '有' else '－' end), " 
	xSql = xSql & "(case when COUNT(WM_FDB画像情報.画像区分)<>0 then '有' else '－' end), "
	xSql = xSql & "WM_FDB商品情報_商品基本他.SESSIONID, WM_FDB商品情報_商品基本他.業者CD "
	xSql = xSql & ",WM_FDB商品情報_商品基本他.メーカーコード区分 "
	xSql = xSql & "FROM WM_FDB商品情報_商品基本他 LEFT JOIN WM_FDBITF情報 ON "
	xSql = xSql & "(WM_FDB商品情報_商品基本他.SESSIONID = WM_FDBITF情報.SESSIONID "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = WM_FDBITF情報.作成日時 "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.業者CD = WM_FDBITF情報.業者CD "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = WM_FDBITF情報.メーカーコード "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDBITF情報.メーカープライベートコード " 
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = WM_FDBITF情報.共通商品コード) LEFT JOIN WM_FDB内訳情報 ON " 
	xSql = xSql & "(WM_FDB商品情報_商品基本他.SESSIONID = WM_FDB内訳情報.SESSIONID "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = WM_FDB内訳情報.作成日時 "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.業者CD = WM_FDB内訳情報.業者CD "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = WM_FDB内訳情報.メーカーコード " 
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDB内訳情報.メーカープライベートコード "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = WM_FDB内訳情報.共通商品コード) LEFT JOIN WM_FDB画像情報 ON " 
	xSql = xSql & "(WM_FDB商品情報_商品基本他.SESSIONID = WM_FDB画像情報.SESSIONID "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = WM_FDB画像情報.作成日時 "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.業者CD = WM_FDB画像情報.業者CD "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = WM_FDB画像情報.メーカーコード "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = WM_FDB画像情報.共通商品コード) "
	if agKanrenUserID<>"" then
		xSql = xSql & "WHERE WM_FDB商品情報_商品基本他.ﾕｰｻﾞID = '" & agKanrenUserID & "' "
	else
		xSql = xSql & "WHERE WM_FDB商品情報_商品基本他.ﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
	end if
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 >= '" & xSavePeriod & "'"

	if Request("hyojiFlg") = "1" then	'更新ﾓｰﾄﾞの場合条件追加
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
	else
		if cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="" then
			xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = " & SESSION("Wk_ComCd")	
		else
			xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = 0 AND WM_FDB商品情報_商品基本他.メーカーコード=" & agstrMakerCD			
		end if
	end if
	
	xSql = xSql & "AND WM_FDB商品情報_商品基本他.更新ﾓｰﾄﾞﾌﾗｸﾞ = " & Request("hyojiFlg")
	
	xSql = xSql & " GROUP BY WM_FDB商品情報_商品基本他.作成日時, WM_FDB商品情報_商品基本他.メーカーコード,"
	xSql = xSql & " WM_FDB商品情報_商品基本他.メーカープライベートコード, WM_FDB商品情報_商品基本他.共通商品コード,"
	xSql = xSql & " WM_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）], WM_FDB商品情報_商品基本他.SESSIONID, WM_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & ",WM_FDB商品情報_商品基本他.メーカーコード区分 "
	xSql = xSql & " ORDER BY WM_FDB商品情報_商品基本他.作成日時 DESC"
    
	xResult = cfMkArraySearchData(xSql,xTemp,agstrWorkData,false)	
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		agintMeisaiFlg = 0
	case SQL_SUCCESS
		'新規登録でかつ同ｷｰﾃﾞｰﾀが既にﾏｽﾀに存在するﾁｪｯｸ
		if Request("hyojiFlg")="0" then
			Dim xCnt
			Dim xIdx
			for xIdx=0 to ubound(agstrWorkData,2)
				if agblTblFlg=1 then
					xSql = "SELECT 業者CD FROM M_FDB商品情報_商品基本他_企業 WHERE "
					xSql = xSql & "企業CD=" & SESSION("Wk_ComCD")
				else
					xSql = "SELECT 業者CD FROM M_FDB商品情報_商品基本他 WHERE "
					xSql = xSql & "業者CD=" & agstrGyosyaCd				
					xSql = xSql & " AND メーカーコード='" & agstrWorkData(1,xIdx) & "'"
					xSql = xSql & " AND メーカープライベートコード='" & agstrWorkData(2,xIdx) & "'"
					xSql = xSql & " AND 共通商品コード='" & agstrWorkData(3,xIdx) & "'"
				end if
				select case cfGetSearchData(xSql,xTemp,false)
				case SQL_SUCCESS
					xCnt = xCnt + 1
				end select
			next
		end if	
		if xCnt = ubound(agstrWorkData,2)+1 then
			agintMeisaiFlg = 0		
		else
			agintMeisaiFlg = 1
		end if
	end select
	
	afGetWorkData = True		'戻値設定
	
end function
%>

<% 
function afGetTmpData()
'************************************************************************
'*  関数名　　: afGetTmpData() 
'*  版数　　　: 001
'*  機能概要　: TMPﾃｰﾌﾞﾙより一時保存のﾃﾞｰﾀを取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/07/04 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xSavePeriod '保存期間

	afGetTmpData = false		'戻値初期化
			
	'未完了ﾃﾞｰﾀ取得
	xSql = "SELECT TMP_FDB商品情報_商品基本他.作成日時, "
	xSql = xSql & "TMP_FDB商品情報_商品基本他.メーカーコード, "
	xSql = xSql & "TMP_FDB商品情報_商品基本他.メーカープライベートコード, "
	xSql = xSql & "TMP_FDB商品情報_商品基本他.共通商品コード, "
	xSql = xSql & "TMP_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）], "
	xSql = xSql & "(case when COUNT(TMP_FDBITF情報.ITFコード)<>0 then '有' else '－' end), "
	xSql = xSql & "(case when COUNT(TMP_FDB内訳情報.内訳商品のメーカープライベートコード)<>0 then '有' else '－' end), " 
	xSql = xSql & "(case when COUNT(TMP_FDB画像情報.画像区分)<>0 then '有' else '－' end), "
	xSql = xSql & "TMP_FDB商品情報_商品基本他.業者CD, TMP_FDB商品情報_商品基本他.企業CD "
	xSql = xSql & "FROM TMP_FDB商品情報_商品基本他 LEFT JOIN TMP_FDBITF情報 ON "
	xSql = xSql & "(TMP_FDB商品情報_商品基本他.作成日時 = TMP_FDBITF情報.作成日時 "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.業者CD = TMP_FDBITF情報.業者CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.企業CD = TMP_FDBITF情報.企業CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカーコード = TMP_FDBITF情報.メーカーコード "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカープライベートコード = TMP_FDBITF情報.メーカープライベートコード " 
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.共通商品コード = TMP_FDBITF情報.共通商品コード) LEFT JOIN TMP_FDB内訳情報 ON " 
	xSql = xSql & "(TMP_FDB商品情報_商品基本他.作成日時 = TMP_FDB内訳情報.作成日時 "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.業者CD = TMP_FDB内訳情報.業者CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.企業CD = TMP_FDB内訳情報.企業CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカーコード = TMP_FDB内訳情報.メーカーコード " 
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカープライベートコード = TMP_FDB内訳情報.メーカープライベートコード "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.共通商品コード = TMP_FDB内訳情報.共通商品コード) LEFT JOIN TMP_FDB画像情報 ON " 
	xSql = xSql & "(TMP_FDB商品情報_商品基本他.作成日時 = TMP_FDB画像情報.作成日時 "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.業者CD = TMP_FDB画像情報.業者CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.企業CD = TMP_FDB画像情報.企業CD "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカーコード = TMP_FDB画像情報.メーカーコード "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.メーカープライベートコード = TMP_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "AND TMP_FDB商品情報_商品基本他.共通商品コード = TMP_FDB画像情報.共通商品コード) "

	xSql = xSql & "WHERE TMP_FDB商品情報_商品基本他.更新ﾓｰﾄﾞﾌﾗｸﾞ = " & Request("hyojiFlg")
	
	if Request("hyojiFlg") = "1" then	'更新ﾓｰﾄﾞ
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
	else                                '登録ﾓｰﾄﾞ
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = xSql & " AND TMP_FDB商品情報_商品基本他.メーカーコード=" & agstrMakerCD			
		end if
	end if
	
	select case cstr(SESSION("wk_ComType"))
	case CON_MAKERKBN 'メーカー
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.業者CD = 0 "
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.企業CD = 0 "
	case CON_SIIRE    '仕入先
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.業者CD = " & agstrGyosyaCD
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.企業CD = 0 "
	case else
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.業者CD = 0 "
		xSql = xSql & " AND TMP_FDB商品情報_商品基本他.企業CD = " & agstrGyosyaCD
	end select
	
	xSql = xSql & " GROUP BY TMP_FDB商品情報_商品基本他.作成日時, TMP_FDB商品情報_商品基本他.メーカーコード,"
	xSql = xSql & " TMP_FDB商品情報_商品基本他.メーカープライベートコード, TMP_FDB商品情報_商品基本他.共通商品コード,"
	xSql = xSql & " TMP_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）], TMP_FDB商品情報_商品基本他.業者CD, TMP_FDB商品情報_商品基本他.企業CD"
	xSql = xSql & " ORDER BY TMP_FDB商品情報_商品基本他.作成日時 DESC"
    
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTmpData,false)	
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTmpData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		agintMeisaiFlg2 = 0
	case SQL_SUCCESS
		agintMeisaiFlg2 = 1
	end select
	
	afGetTmpData = True		'戻値設定
	
end function
%>

<% 
function afGetMstDataNow()
'************************************************************************
'*  関数名　　: afGetMstDataNow() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀﾃｰﾌﾞﾙより現在の登録ﾃﾞｰﾀを取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*  　　　　  : 2009/05/25 抽出条件にITFコードを追加   by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xData()
Dim xIdx
Dim xValue
Dim xKubun
Dim xTableName

	afGetMstDataNow = false		'戻値初期化
	
	'項目取得
	if Not(afGetKomokuName()) then 
		call asDisplayMsg(0)
		exit function
	end if
	
	'ﾜｰｸからﾃﾞｰﾀ取得
	if agblTblFlg = 1 then
		if agMastCtgryId = 0 AND agstrWkTble <> "M_FDB商品情報_商品基本他" then
		'商品情報で基本以外のﾃｰﾌﾞﾙは表示項目と実ﾃｰﾌﾞﾙの項目が異なるため処理を分ける
			for xIdx = 0 to ubound(agstrCtgryData,2)
				select case xIdx
				case 0
					xSql = "SELECT M_FDB商品情報_商品基本他_企業.[" & agstrCtgryData(1,xIdx) & "]"
				case 1,2,3
					xSql = xSql & ", M_FDB商品情報_商品基本他_企業.[" & agstrCtgryData(1,xIdx)	& "]"				
				case else
					xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
				end select	
			next			
		else
			for xIdx = 0 to ubound(agstrCtgryData,2)
				if xIdx = 0 then
					xSql = "SELECT [" & agstrCtgryData(1,xIdx) & "]"	
				else
					xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
				end if	
			next
		end if	
	else 
		if agMastCtgryId = 0 AND agstrWkTble <> "M_FDB商品情報_商品基本他" then
		'商品情報で基本以外のﾃｰﾌﾞﾙは表示項目と実ﾃｰﾌﾞﾙの項目が異なるため処理を分ける
			for xIdx = 0 to ubound(agstrCtgryData,2)
				select case xIdx
				case 0
					xSql = "SELECT M_FDB商品情報_商品基本他.[" & agstrCtgryData(1,xIdx) & "]"
				case 1,2,3
					xSql = xSql & ", M_FDB商品情報_商品基本他.[" & agstrCtgryData(1,xIdx)	& "]"				
				case else
					xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
				end select	
			next			
		else
			for xIdx = 0 to ubound(agstrCtgryData,2)
				if xIdx = 0 then
					xSql = "SELECT [" & agstrCtgryData(1,xIdx) & "]"	
				else
					xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
				end if	
			next
		end if
	end if
	
	'画像などはあとで
	if agMastCtgryId = 0 then
		'[PB/NB分類コード]も取得・・・非表示項目判定のため
		xSql = xSql & ", isnull([PB/NB分類コード],'')"
	end if
	
	if agstrWkTble = "M_FDB商品情報_商品基本他" then
		xSql = xSql & ", [メーカー名（正式メーカー名）]"
		xSql = xSql & ", [商品名・長]"
		xSql = xSql & ", [メーカー正式商品名（カナ）]"
	end if
	
	if agblTblFlg = 1 then
		if agstrWkTble = "M_FDB商品情報_商品基本他" then
			xSql = xSql & " FROM " & agstrWkTble & "_企業"
			xSql = xSql & " WHERE 企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agstrWkTble = "M_FDB商品情報_表示1"	then
			'WM_FDB商品情報_表示1の場合、表示2と混合
			xSql = xSql & " FROM M_FDB商品情報_商品基本他_企業 LEFT JOIN " & agstrWkTble & "_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = " & agstrWkTble & "_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = " & agstrWkTble & "_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = " & agstrWkTble & "_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = " & agstrWkTble & "_企業.企業CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_表示2_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = M_FDB商品情報_表示2_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = M_FDB商品情報_表示2_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = M_FDB商品情報_表示2_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = M_FDB商品情報_表示2_企業.企業CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他_企業.企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agstrWkTble = "M_FDB商品情報_品質詳細"	then
			'WM_FDB商品情報_品質詳細の場合、品質詳細2と混合
			xSql = xSql & " FROM M_FDB商品情報_商品基本他_企業 LEFT JOIN " & agstrWkTble & "_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = " & agstrWkTble & "_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = " & agstrWkTble & "_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = " & agstrWkTble & "_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = " & agstrWkTble & "_企業.企業CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_品質詳細2_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = M_FDB商品情報_品質詳細2_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = M_FDB商品情報_品質詳細2_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = M_FDB商品情報_品質詳細2_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = M_FDB商品情報_品質詳細2_企業.企業CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他_企業.企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
		ElseIf agstrWkTble = "M_FDB商品情報_アレルゲン他" Then
			xSql = xSql & " FROM M_FDB商品情報_商品基本他_企業 LEFT JOIN " & agstrWkTble & "_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = " & agstrWkTble & "_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = " & agstrWkTble & "_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = " & agstrWkTble & "_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = " & agstrWkTble & "_企業.企業CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.企業CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他_企業.企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agMastCtgryId = 0 then
			xSql = xSql & " FROM M_FDB商品情報_商品基本他_企業 LEFT JOIN " & agstrWkTble & "_企業"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他_企業.メーカーコード = " & agstrWkTble & "_企業.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = " & agstrWkTble & "_企業.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = " & agstrWkTble & "_企業.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.企業CD = " & agstrWkTble & "_企業.企業CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他_企業.企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
		else
			xSql = xSql & " FROM " & agstrWkTble & "_企業"
			xSql = xSql & " WHERE 企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード = '" & Request("cmGoodsCd") & "'"
		end if
	else
		if agstrWkTble = "M_FDB商品情報_商品基本他" then
			xSql = xSql & " FROM " & agstrWkTble
			xSql = xSql & " WHERE 業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agstrWkTble = "M_FDB商品情報_表示1"	then
			'WM_FDB商品情報_表示1の場合、表示2と混合
			xSql = xSql & " FROM M_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_表示2"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_表示2.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_表示2.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_表示2.業者CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agstrWkTble = "M_FDB商品情報_品質詳細"	then
			'WM_FDB商品情報_品質詳細の場合、品質詳細2と混合
			xSql = xSql & " FROM M_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_品質詳細2"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_品質詳細2.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細2.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_品質詳細2.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_品質詳細2.業者CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
		ElseIf agstrWkTble = "M_FDB商品情報_アレルゲン他" Then
			xSql = xSql & " FROM M_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD)"
			xSql = xSql & " LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
		elseif agMastCtgryId = 0 then
			xSql = xSql & " FROM M_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
			xSql = xSql & " ON (M_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD)"
			xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
		else
			xSql = xSql & " FROM " & agstrWkTble
			xSql = xSql & " WHERE 業者CD = " & Request("gyosyaCd")
			xSql = xSql & " AND メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード = '" & Request("cmGoodsCd") & "'"
		end if
	end if
	if agMastCtgryId = 1 then		'関連付いているITFコード情報を加味
		if Trim(Request("ITFCode"))<>"" and Request("ITFCode")<>"0" then
			dim xITFData
			dim xITF
			dim xCnt
			xITF = ""
			xITFData = Split(Request("ITFCode"), ",")
			for xCnt = 0 to ubound(xITFData)
				if xCnt <> 0 then
					xITF = xITF & ","
				end if
				xITF = xITF & "'" & xITFData(xCnt) & "'"
			next
			xSql = xSql & " AND ITFコード IN (" & xITF & ")"
		end if
		xSql = xSql & " ORDER BY ITFコード"
    elseif agMastCtgryId = 2 then
		xSql = xSql & " ORDER BY 内訳商品のメーカープライベートコード"
     elseif agMastCtgryId = 3 then
		xKubun = Request("hidKubun")
		if len(xKubun)=1 then
			xKubun = "0" & xKubun
		end if
		xSql = xSql & " AND 画像区分='G" & xKubun & "'"
		xSql = xSql & " ORDER BY 画像区分"
    end if

	agstrTransferMakerName = Request("hidTransferMakerName")
	agstrTransferItemName = Request("hidTransferItemName")
	agstrTransferMakerItemKana = Request("hidTransferMakerItemKana")
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrInputData,false)
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMstDataNow(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		Erase agstrInputData
		Redim preserve agstrInputData(ubound(agstrCtgryData,2) + 1,0)
		for xIdx = 0 to ubound(agstrCtgryData,2)
			agstrInputData(xIdx, 0) = ""
		next
		agstrInputData(xIdx, 0) = "" '[PB/NB分類コード]
		
		select case agstrWkTble
		case "M_FDBITF情報"
			agstrInputData(2, 0) = agstrMakerCD
			agstrInputData(3, 0) = agstrMakerPrvCD
			agstrInputData(4, 0) = agstrCmGoodsCd
		case "M_FDB内訳情報"
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd	
		case "M_FDB画像情報"
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd		
		case "M_FDB商品情報_商品基本他"
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd	
		case else
		
		end select
	case SQL_SUCCESS
		if agstrWkTble = "M_FDB商品情報_商品基本他" then
			agstrTransferMakerName = agstrInputData(ubound(agstrInputData,1)-2,0)
			agstrTransferItemName = agstrInputData(ubound(agstrInputData,1)-1,0)
			agstrTransferMakerItemKana = agstrInputData(ubound(agstrInputData,1),0)
		end if
	end select
	
	'[PB/NB分類コード]を保持・・・非表示項目判定のため
	agPbNbCD = 0
	if cstr(SESSION("wk_ComType")) = cstr(CON_TENPO) then
		if agblTblFlg = 1 then
			xSql = " SELECT M_企業食材.商品区分 FROM M_FDB商品関連_企業"
			xSql = xSql & " INNER JOIN M_業者企業食材"
			xSql = xSql & " ON M_FDB商品関連_企業.業者CD=M_業者企業食材.業者CD"
			xSql = xSql & " AND M_FDB商品関連_企業.企業CD=M_業者企業食材.企業CD"
			xSql = xSql & " AND M_FDB商品関連_企業.業者食材CD=M_業者企業食材.業者食材CD"
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON M_企業食材.企業CD=M_業者企業食材.企業CD"
			xSql = xSql & " AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD"
			xSql = xSql & " WHERE M_FDB商品関連_企業.企業CD = " & SESSION("wk_ComCD")
			xSql = xSql & " AND M_FDB商品関連_企業.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品関連_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品関連_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
		else
			xSql = " SELECT M_企業食材.商品区分 FROM "
			xSql = xSql & " (SELECT TOP 1 " & Request("GCd") & " 業者CD"
			xSql = xSql & " ," & SESSION("wk_ComCD") & " 企業CD,業者食材CD FROM M_FDB商品関連 "
			xSql = xSql & " WHERE M_FDB商品関連.企業CD IN (" & SESSION("wk_ComCD") & ",0)"
			xSql = xSql & " AND M_FDB商品関連.メーカーコード = '" & Request("makerCd") & "'"
			xSql = xSql & " AND M_FDB商品関連.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品関連.共通商品コード = '" & Request("cmGoodsCd") & "'"
			xSql = xSql & " ORDER BY M_FDB商品関連.企業CD DESC) W_FDB商品関連 "
			xSql = xSql & " INNER JOIN M_業者企業食材"
			xSql = xSql & " ON W_FDB商品関連.業者CD=M_業者企業食材.業者CD"
			xSql = xSql & " AND W_FDB商品関連.企業CD=M_業者企業食材.企業CD"
			xSql = xSql & " AND W_FDB商品関連.業者食材CD=M_業者企業食材.業者食材CD"
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON M_企業食材.企業CD=M_業者企業食材.企業CD"
			xSql = xSql & " AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD"
		end if
		
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult 
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetMstDataNow(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			agPbNbCD = xData(0,0)
		end select
	end if

	afGetMstDataNow = True		'戻値設定
	
end function
%>

<%
function afFileDL()
'************************************************************************
'*  関数名　　: afFileDL 
'*  版数　　　: 001
'*  機能概要　: ファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim baspobj
Dim xFileName
Dim byData
Dim xTblName
Dim xSession
Dim xTblName1

on error resume next

	afFileDL=false
	
	'DL対象のﾌｧｲﾙ情報取得

	if Request("hyojiFlg")<>"2" then
		xTblName = "WM_FDB商品情報_品質詳細"
		xSession = "SESSIONID='" & Session.SessionID & "' AND 業者CD=" & agstrGyosyaCd & " "
		xSession = xSession & " AND 作成日時 = '" & agstrWkTime & "' "
		xTblName1 = "WM_FDBASPIT使用期間"
	else
		xTblName = "M_FDB商品情報_品質詳細"
		xTblName1 = "M_FDBASPIT使用期間"
		if agblTblFlg=1 then
			xTblName = xTblName & "_企業"
			xTblName1 = xTblName1 & "_企業"
			xSession = "企業CD=" & agstrGyosyaCd & " "
		else
			xSession = "業者CD=" & agstrGyosyaCd & " "
		end if	
	end if
	if Request("hidKubun")=9 then
		xSql = "SELECT 製造工程図, [製造工程図_拡張子] FROM " & xTblName & " WHERE " & xSession
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	elseif Request("hidKubun")=10 then
		xSql = "SELECT 品質規格と管理基準, [品質規格と管理基準_拡張子] FROM " & xTblName & " WHERE " & xSession
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	else
		xSql = "SELECT 添付ファイル, [添付ファイル_拡張子] FROM " & xTblName1 & " WHERE " & xSession
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	end if
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		call csOutputLogTxt(err.number, "afFileDL(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
	
	case SQL_DATA_NONE
	
	case SQL_SUCCESS
		xFileName = Request("wkMakerCd") & Request("wkMakerPrvCd") & Request("wkCmGoodsCd") & "G" & right("00" & Request("hidKubun"),2) & "." & xData(1,0)
		Response.ContentType = "application/octet-stream;name=" & xFileName
		Response.Clear
		Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
		set baspobj = Server.CreateObject("BASP21")
		Response.AddHeader "Content-Length", ubound(xData(0,0))+1
		Response.Flush
		Response.BinaryWrite(xData(0,0))
		set baspobj=nothing
		Response.End

	end select
			
	afFileDL = true
	
end function
%>

<%
Function afRepeatChk2()
'************************************************************************
'*  関数名　　: afRepeatChk2() 
'*  版数　　　: 001
'*  機能概要　: データ重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	afRepeatChk2 = 99
	
	'新規登録の場合、ﾃﾞｰﾀ重複ﾁｪｯｸを行う
	if agstrHyojiFlg = 0 then
		xSql = "SELECT COUNT(業者CD) FROM M_FDB商品情報_商品基本他 "
		xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' "
		xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCD & "'"
		xResult = cfGetSearchData(xSql,xTemp,false)
		select case xResult
		case SQL_NG		  '異常終了
			call csOutputLogTxt(err.number, "afRepeatChk2(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function	
		case SQL_SUCCESS  'データ有り
			if xTemp <> 0 then
				afRepeatChk2 = 1
				agstrMessage = "&nbsp;&nbsp;&nbsp;入力されたキー項目は既に存在するため登録ができません。登録を行う場合はキー項目を変更してください。"
				exit function
			end if
		end select
	end if
	
	afRepeatChk2 = 0

End Function
%>

<%
function afGetWKDataDelete()
'************************************************************************
'*  関数名　　: afGetWKDataDelete() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙより画像ﾃﾞｰﾀを削除
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx

	afGetWKDataDelete = false
	
	on error resume next
	
	if len(Request("hidKubun")) = 1 then
		xIdx = "0" & Request("hidKubun")
	else
		xIdx = Request("hidKubun")
	end if
	
	select case Request("hidKubun")
	case 9		'DLﾌｧｲﾙ
		xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 製造工程図=Null, [製造工程図_拡張子]='' "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & "AND メーカーコード='" & agstrMakerCd & "' "
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCd & "' "
		xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCd & "'"
	case 10		'DLﾌｧｲﾙ
		xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 品質規格と管理基準=Null, [品質規格と管理基準_拡張子]='' "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & "AND メーカーコード='" & agstrMakerCd & "' "
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCd & "' "
		xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCd & "'"	 
	case 99		'DLﾌｧｲﾙ
		xSql = "UPDATE WM_FDBASPIT使用期間 SET 添付ファイル=Null, [添付ファイル_拡張子]='' "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & "AND メーカーコード='" & agstrMakerCd & "' "
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCd & "' "
		xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCd & "'"	 
	case else	'画像ﾌｧｲﾙ
		xSql = "DELETE FROM WM_FDB画像情報 WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & "AND メーカーコード='" & agstrMakerCd & "' "
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCd & "' "
		xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCd & "' "
		xSql = xSql & "AND 画像区分='G" & xIdx & "'"
	end select
	
	Call xDebugLog("meisai.asp","afGetWKDataDelete",3,agstrMakerCd,agstrMakerCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afGetWKDataDelete(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		Call xDebugLog("meisai.asp","afGetWKDataDelete",2,agstrMakerCd,agstrMakerCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		exit function
	end if
	
	afGetWKDataDelete = true

end function
%>

<%
Function afInsertMasterTtoWorkT()
'************************************************************************
'*  関数名　　: afInsertMasterTtoWorkT() 
'*  版数　　　: 001
'*  機能概要　: 更新対象のﾃﾞｰﾀをﾜｰｸﾃｰﾌﾞﾙにInsert
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*		    　: 2010/01/18 Rev 10.1.18 外食全企業登録対応 by 池松
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim xIdx

	afInsertMasterTtoWorkT = false

	on error resume next
	
	'**同ｷｰのﾚｺｰﾄﾞ削除
	objConn.BeginTrans
	call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",0,"","","","") '★★★デバッグログ
	
	xSql = "SELECT SESSIONID,作成日時 FROM WM_FDB商品情報_商品基本他"
	xSql = xSql & " WHERE 業者CD=" & Request("gyosyaCD")
	xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"
	xSql = xSql & " AND 更新ﾓｰﾄﾞﾌﾗｸﾞ = " & Request("hyojiFlg")
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_SUCCESS
		for xIdx = 0 to 15
			if xIdx = 14 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
				exit for
			elseif xIdx = 15 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
				exit for
			end if 

			xSql = "DELETE FROM W" & agTableName(xIdx)
			xSql = xSql & " WHERE SESSIONID='" & xData(0,0) & "'"
			xSql = xSql & " AND 作成日時='" & xData(1,0) & "'"
			
			call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
				exit function
			end if
		next
	end select		
	
	'**ﾏｽﾀﾃﾞｰﾀをﾜｰｸﾃｰﾌﾞﾙに登録
	for xIdx = 0 to 15
		if xIdx = 14 and ((cstr(SESSION("wk_ComType")) <> CON_MAKERKBN) and agKanrenUserID="") then
			exit for
		elseif xIdx = 15 and ((cstr(SESSION("wk_ComType")) <> CON_MAKERKBN) and agKanrenUserID="") then
			exit for
		end if

		select case xIdx
		case 0,1,2,3,4,5,6,7,9,10,11,13,14,15 '[FDB商品情報_品質詳細]、[FDB画像情報]は別で
			if agblTblFlg=1 and xIdx<>14 and xIdx<>15 then
				xSql = "SELECT * FROM " & agTableName(xIdx) & "_企業"
			else
				xSql = "SELECT * FROM " & agTableName(xIdx)
			end if
			if xIdx<>14 then
				if xIdx <> 15 then			
					if agblTblFlg=1 then
						xSql = xSql & " WHERE 企業CD=" & SESSION("wk_ComCD")
					else
						xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
					end if
				else
					'M_FDB公開商品設定
					if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
						xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ取得
					else
						xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部取得
					end if
				end if
			else
				xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"		
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				exit function	
			case SQL_DATA_NONE	'データ無し
				if Trim(agTableName(xIdx)) = "M_FDB商品情報_商品基本他" or Trim(agTableName(xIdx)) = "M_FDB商品情報_商品基本他_企業" then
					'商品基本他にデータがない場合は、ｴﾗｰ
					objConn.RollbackTrans
					call asDisplayMsg(12)
					exit function
				else
					'商品情報基本以外の基本情報ﾃｰﾌﾞﾙがない場合、ｷｰ項目のみを入れたﾃｰﾌﾞﾙを作成する
					select case xIdx
					case 1,2,3,4,5,6,7,8,9,13
						xSql = "INSERT INTO W" & agTableName(xIdx) & " ("
						xSql = xSql & "SESSIONID, 作成日時, 業者CD"
						xSql = xSql & ",メーカーコード, メーカープライベートコード,共通商品コード"
						xSql = xSql & ", ﾕｰｻﾞID, 更新日付) VALUES("
						xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "', " 
						
						if agblTblFlg=1 then
							xSql = xSql & SESSION("wk_ComCD") & ", "
						else
							xSql = xSql & agstrGyosyaCd & ", "
						end if
						
						xSql = xSql & "'" & agstrMakerCd& "'," & "'" & agstrMakerPrvCd & "'," & "'" & agstrCmGoodsCd & "'"		
						
						'ﾕｰｻﾞID、更新日時
						if agKanrenUserID<>"" then
							xSql = xSql & ", '" & agKanrenUserID & "', '" & agstrWkTime & "')"
						else
							xSql = xSql & ", '" & Session("LogonID") & "', '" & agstrWkTime & "')"
						end if
						call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
						'SQL実行
						objConn.execute xSql
						if err<>0 then
							objConn.RollbackTrans
							call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
							call asDisplayMsg(99)
							call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
							exit function
						end if
					end select
				end if
			case SQL_SUCCESS	'データ有り
					xSql = "INSERT INTO W" & agTableName(xIdx) & " "
					xSql = xSql & "SELECT '" & Session.SessionID & "','" & agstrWkTime & "'"
					if agTableName(xIdx) = agTableName(0) then 'M_FDB商品情報_商品基本他
						xSql = xSql & "," & agstrHyojiFlg
					end if
					xSql = xSql & ", *"
					If xIdx = 1 Then
						'特定ユーザ項目を付加
						xSql = xSql & ", (SELECT [アレルギー物質：アーモンド]"
						if agblTblFlg=1 then
							xSql = xSql & "     FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業 AS M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"
							xSql = xSql & "    WHERE M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.企業CD = " & agTableName(xIdx) & ".企業CD"
						else
							xSql = xSql & "     FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"
							xSql = xSql & "    WHERE M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD = " & agTableName(xIdx) & ".業者CD"
						End If
						xSql = xSql & "      AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード = " & agTableName(xIdx) & ".メーカーコード"
						xSql = xSql & "      AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード = " & agTableName(xIdx) & ".メーカープライベートコード"
						xSql = xSql & "      AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード = " & agTableName(xIdx) & ".共通商品コード"
						xSql = xSql & "  )"
					End If
					if agblTblFlg=1 then
						xSql = xSql & "  FROM " & agTableName(xIdx) & "_企業 AS " & agTableName(xIdx)
					else
						xSql = xSql & "  FROM " & agTableName(xIdx)
					end if
					if xIdx<>14 then
						if xIdx <> 15 then
							if agblTblFlg=1 then
								xSql = xSql & " WHERE 企業CD=" & SESSION("wk_ComCD")
							else
								xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
							end if
						else
							'M_FDB公開商品設定
							if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
								xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ取得
							else
								xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部取得
							end if
						end if
					else
						xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
					end if
					xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
					xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
					xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"
					call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
					objConn.execute xSql
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
						call asDisplayMsg(99)
						call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
						exit function
					end if
			end select
		end select
	next
	
	'品質詳細Tのﾜｰｸ作成
	if agblTblFlg=1 then
		xSql = "SELECT * FROM M_FDB商品情報_品質詳細_企業"
		xSql = xSql & " WHERE 企業CD=" & SESSION("wk_ComCD")
	else
		xSql = "SELECT * FROM M_FDB商品情報_品質詳細"
		xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
	end if
	
	xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"		
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE	'マスタにデータ無し
		xSql = "INSERT INTO WM_FDB商品情報_品質詳細 ("
		xSql = xSql & "SESSIONID, 作成日時, 業者CD"
		xSql = xSql & ",メーカーコード, メーカープライベートコード,共通商品コード"
		xSql = xSql & ", ﾕｰｻﾞID, 更新日付) VALUES("
		xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "', " 
						
		if agblTblFlg=1 then
			xSql = xSql & SESSION("wk_ComCD") & ", "
		else
			xSql = xSql & agstrGyosyaCd & ", "
		end if
						
		xSql = xSql & "'" & agstrMakerCd& "'," & "'" & agstrMakerPrvCd & "'," & "'" & agstrCmGoodsCd & "'"		

		'ﾕｰｻﾞID、更新日時
		if agKanrenUserID<>"" then
			xSql = xSql & ", '" & agKanrenUserID & "', '" & agstrWkTime & "')"
		else
			xSql = xSql & ", '" & Session("LogonID") & "', '" & agstrWkTime & "')"
		end if
		call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		'SQL実行
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
			exit function
		end if

	case SQL_SUCCESS
		'データ有の場合
	
		'画像だけは別処理で
		xSql = "INSERT INTO WM_FDB商品情報_品質詳細 "
		xSql = xSql & "SELECT '" & Session.SessionID & "','" & agstrWkTime & "',"
		if agblTblFlg=1 then
			xSql = xSql & "企業CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		else
			xSql = xSql & "業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		end if
		xSql = xSql & "[製造者のＰＬ保険加入内容],[製造工場のアレルゲンコンタミ注意喚起],[販売者のＰＬ保険加入内容],"
		xSql = xSql & "[品質系・栄養情報の更新日],[原材料（個別）],[原材料（個別）の配合比率],[製造工程図],[製造工程図_拡張子],"
		xSql = xSql & "[自社検査室の有無],[品質規格と管理基準],[品質規格と管理基準_拡張子],ﾕｰｻﾞID,更新日付 "
		if agblTblFlg=1 then
			 xSql = xSql & "FROM M_FDB商品情報_品質詳細_企業"
			 xSql = xSql & " WHERE 企業CD=" & SESSION("wk_ComCD")
		else
			xSql = xSql & "FROM M_FDB商品情報_品質詳細"
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"
		call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
			exit function
		end if
		
	end select
	
	xSql = "INSERT INTO WM_FDB画像情報 "
	xSql = xSql & "SELECT '" & Session.SessionID & "','" & agstrWkTime & "',"
	if agblTblFlg=1 then
		xSql = xSql & "企業CD,メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,画像区分,"
	else
		xSql = xSql & "業者CD,メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,画像区分,"
	end if
	xSql = xSql & "[棚割サイズ＜幅＞],[棚割サイズ＜高さ＞],[棚割サイズ＜奥行＞],[フック穴位置X],[フック穴位置Y],[フック穴サイズ],"
	xSql = xSql & "[フック穴サイズ単位],[圧縮率＜幅＞],[圧縮率＜高さ＞],[圧縮率＜奥行＞],[上商品重なりサイズ],[下商品重なりサイズ],"
	xSql = xSql & "[重なり形式],[重なり＜幅＞],[重なり＜高さ＞],[重なり＜奥行＞],[重なり単位],[商品説明],[商品画像取込URL],"
	xSql = xSql & "[高精細画像情報],[画像使用上の注意],[画像登録更新日],[画像ファイル],[拡張子],[登録・更新・削除区分],ﾕｰｻﾞID,更新日付 "
	if agblTblFlg=1 then
		xSql = xSql & "FROM M_FDB画像情報_企業"
		xSql = xSql & " WHERE 企業CD=" & SESSION("wk_ComCD")
	else
		xSql = xSql & "FROM M_FDB画像情報"
		xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
	end if
	xSql = xSql & " AND メーカーコード='" & agstrMakerCd & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCd & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCd & "'"
	call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertMasterTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		exit function
	end if
	
	objConn.CommitTrans
	call xDebugLog("meisai.asp","afInsertMasterTtoWorkT",1,"","","","") '★★★デバッグログ
	
	afInsertMasterTtoWorkT = true

End Function
%>

<%
Function afInsertWorkTtoWorkT(xFlg)
'************************************************************************
'*  関数名　　: afInsertWorkTtoWorkT() 
'*  機能概要　: 複写元ﾜｰｸ⇒複写先ﾜｰｸにInsert（複写時処理）
'*          　: 現ﾜｰｸ⇒一時保存ﾜｰｸにInsert（一時保存処理）
'*  引数　　　: xFlg 0:複写時 1:一時保存時
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/07/03 Rev 10.6.29 新規作成  by M.Iiduka
'*            : Rev 21.7.16  トランザクションを関数呼び出し側に移植 by 鈴木
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim xIdx
Dim xTableFrom
Dim xTableTo
Dim xTmpDelete()
Dim xTmpDeleteCount
Dim xNewCreateDate

	afInsertWorkTtoWorkT = false

	on error resume next
	
	xNewCreateDate = cfSetDatetime
	
	'**複写元ﾜｰｸﾃﾞｰﾀを複写先ﾜｰｸﾃｰﾌﾞﾙに登録
	for xIdx = 0 to 15
		if xIdx = 14 and ((cstr(SESSION("wk_ComType")) <> CON_MAKERKBN) and agKanrenUserID="") then
			exit for
		elseif xIdx = 15 and ((cstr(SESSION("wk_ComType")) <> CON_MAKERKBN) and agKanrenUserID="") then
			exit for
		end if

		xTableFrom = "W" & agTableName(xIdx) & " "
		xTableTo = "W" & agTableName(xIdx) & " "
		
		if CStr(xFlg) = "1" then '一時保存の場合、登録先WK⇒TMP
			xTableTo = Replace(xTableTo,"WM","TMP")
		end if
		
		'TMP削除
		if CStr(xFlg) = "1" then '一時保存の場合
		
			'■■■削除対象のTMPのキーを取得
			'読込添付があれば削除
			xSql = "SELECT 業者CD,企業CD,メーカーコード,メーカープライベートコード,共通商品コード,TMP作成日時 "
			xSql = xSql & "FROM WM_FDB一時保存情報 "
			xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xResult = cfMkArraySearchData(xSql,xTmpDeleteCount,xTmpDelete,false)
			select case xResult
			case SQL_NG			'異常終了
				call csOutputLogTxt(err.number, "afInsertWorkTtoWorkT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			case SQL_SUCCESS
				xSql = "DELETE FROM " & xTableTo
				xSql = xSql & " WHERE 作成日時 = '" & xTmpDelete(5,0) & "'"
				xSql = xSql & " AND メーカーコード = '" & xTmpDelete(2,0)  & "'"
				xSql = xSql & " AND メーカープライベートコード = '" & xTmpDelete(3,0)  & "'"
				xSql = xSql & " AND 共通商品コード = '" & xTmpDelete(4,0) & "'"
				if xIdx<>14 then
					xSql = xSql & " AND 業者CD = " & xTmpDelete(0,0) & " AND 企業CD =" & xTmpDelete(1,0)
				else
					xSql = xSql & " AND ASPITﾒｰｶｰCD=" & agAspitMakerCD
				end if
				call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
				objConn.execute xSql
				if err<>0 then
					call csOutputLogTxt(err.number, "afInsertWorkTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call asDisplayMsg(99)
					call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
					exit function
				end if
			end select
		
		end if
	
		xSql = "INSERT INTO " & xTableTo
		if CStr(xFlg) = "1" then '一時保存の場合
			if xIdx<>14 and xIdx <> 15 then	
				select case cstr(SESSION("wk_ComType"))
				case CON_MAKERKBN
					xSql = xSql & " SELECT '" & xNewCreateDate & "',0,0,"       '作成日時,業者CD,企業CD
				case CON_SIIRE
					xSql = xSql & " SELECT '" & xNewCreateDate & "',業者CD,0,"  '作成日時,業者CD,企業CD
				case else
					xSql = xSql & " SELECT '" & xNewCreateDate & "',0,業者CD,"  '作成日時,業者CD,企業CD
				end select
			else
				xSql = xSql & " SELECT '" & xNewCreateDate & "',"  '作成日時
			end if
			
			if xIdx = 0 then 'WM_FDB商品情報_商品基本他
				xSql = xSql & Request("hyojiFlg") & "," '更新モードフラグ
			end if
		else		
			select case xIdx
			case 0 'WM_FDB商品情報_商品基本他
				xSql = xSql & " SELECT '" & Session.SessionID & "','" & agstrWkTime & "',0,業者CD,"
			case 14,15 'WM_FDBﾒｰｶｰ登録商品_IN, WM_FDB公開商品設定
				xSql = xSql & " SELECT '" & Session.SessionID & "','" & agstrWkTime & "',"
			case else
				xSql = xSql & " SELECT '" & Session.SessionID & "','" & agstrWkTime & "',業者CD,"
			end select
		end if
	
		'↓↓↓一時保存/複写 共通部↓↓↓
		xSql = xSql & afSqlColumn(xIdx) 'SQL項目部作成
	
		'ﾕｰｻﾞID、更新日時
		if agKanrenUserID<>"" then
			xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "'"
		else
			xSql = xSql & "'" & Session("LogonID") & "', '" & agstrWkTime & "'"
		end if
		If xIdx = 1 Then
			'アレルゲンのみ末尾に特定ﾕｰｻﾞ項目
			xSql = xSql & ",[アレルギー物質：アーモンド]"
		End If
		xSql = xSql & " FROM " & xTableFrom
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時 = '" & Request("hidOldWkTime") & "'"
		if xIdx = 10 then
			xSql = xSql & "AND ITFコード <> '' "
		end if

		if xIdx = 11 then
			xSql = xSql & "AND 内訳商品のメーカープライベートコード <> '' "
		end if

		call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "afInsertWorkTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
			exit function
		end if
			
		'読み込んだWKは削除（未完了データとして残ってしまうため）
		xSql = "DELETE FROM " & xTableFrom
		if CStr(xFlg) = "1" then 
			xSql = xSql & " WHERE 作成日時 = '" & agstrWkTime & "'"               '一時保存の場合
		else
			xSql = xSql & " WHERE 作成日時 = '" & Request("hidOldWkTime") & "'"   '複写の場合
		end if
		xSql = xSql & " AND SESSIONID = '" & Session.SessionID & "'"
		call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",3,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "afInsertWorkTtoWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afInsertWorkTtoWorkT",2,agstrMakerCd,agstrMakerPrvCd,agstrCmGoodsCd,xSql) '★★★デバッグログ
			exit function
		end if
		
	next
	
	if CStr(xFlg) = "1" then '一時保存の場合
		'登録した一時保存ｷｰ保持
		xSql = "SELECT 作成日時,業者CD,企業CD,メーカーコード,メーカープライベートコード,共通商品コード,メーカーコード区分 "
		xSql = xSql & "FROM TMP_FDB商品情報_商品基本他 "
		xSql = xSql & "WHERE 作成日時 = '" & xNewCreateDate & "'"
		xSql = xSql & " AND メーカーコード = '" & agstrMakerCd  & "'"
		xSql = xSql & " AND メーカープライベートコード = '" & agstrMakerPrvCd  & "'"
		xSql = xSql & " AND 共通商品コード = '" & agstrCmGoodsCd & "'"
		xSql = xSql & " AND 更新モードフラグ = " & Request("hyojiFlg")
		xResult = cfMkArraySearchData(xSql,xTmpDeleteCount,xTmpDelete,false)
		select case xResult
		case SQL_NG			'異常終了
			call csOutputLogTxt(err.number, "afInsertWorkTtoWorkT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function
		end select
			
		redim agHozonData(6)
		agHozonData(0) = xTmpDelete(0,0)
		agHozonData(1) = xTmpDelete(1,0)
		agHozonData(2) = xTmpDelete(2,0)
		agHozonData(3) = xTmpDelete(3,0)
		agHozonData(4) = xTmpDelete(4,0)
		agHozonData(5) = xTmpDelete(5,0)
		agHozonData(6) = xTmpDelete(6,0)
	end if
	
	afInsertWorkTtoWorkT = true

End Function
%>

<%
Function afSqlColumn(xFlg)
'************************************************************************
'*  関数名　　: afSqlColumn() 
'*  版数　　　: 001
'*  機能概要　: SQL項目
'*  引数　　　: xFlg:項目判定フラグ
'*  戻り値　　: SQL項目
'*  備考　　　:
'*  更新履歴　: 2010/07/04/11/20 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afSqlColumn = ""

	select case xFlg
	case 0 'WM_FDB商品情報_商品基本他
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,メーカーコード区分,"
		xSql = xSql & "情報提供者ＧＬＮ, 情報受領者ＧＬＮ, "         
		xSql = xSql & "[メーカーコード（代表メーカーコード）], ＧＴＩＮ, 次下位層ＧＴＩＮ, 次下位層アイテム数, 最下位層ＧＴＩＮ, " 
		xSql = xSql & "以前のＧＴＩＮ, [ＪＩＣＦＳコード（標準分類）], [GPC（グローバル商品分類コード）], 同一JAN存在数, "         
		xSql = xSql & "商品コード種別, ソースマーキングの有無, [標準・短縮識別区分], [単品（個装）・集合包装識別区分], "           
		xSql = xSql & "内訳レコードの有無区分, 内訳レコード登録完了フラグ, 商品種別識別区分, [単品（個装）入数], "                 
		xSql = xSql & "内容量, 内容量単位コード, [容器形態コード（内容物容器形態）], [容器形態コード（外装容器形態）], "           
		xSql = xSql & "保存時温度帯区分, [保存時最高温度（℃）（メーカー）], [保存時最低温度（℃）（メーカー）], "                 
		xSql = xSql & "[賞味・消費区分], 品質保証期間値, 品質保証期間単位コード, [商品サイズ＜幅＞], [商品サイズ＜高さ＞], "       
		xSql = xSql & "[商品サイズ＜奥行＞], [商品サイズ単位], 総重量, 総重量単位コード, 固形量, 固形量単位コード, "               
		xSql = xSql & "容積, [商品特徴（フル）], [商品特徴（概要）], [商品特徴（短）], 輸入国産区分, 登録内容区分, "               
		xSql = xSql & "関連商品区分, 関連商品共通商品コード, 関連商品プライベートコード, [PB/NB分類コード], 販売エリア, "          
		xSql = xSql & "販売チャンネル, 内訳商品数, [内包商品コード（プライベートコード）], [内包商品コード（共通商品コード）], "   
		xSql = xSql & "[メーカー出荷単位（商品情報）], [店頭販売単位フラグ], [物流単位フラグ], [決済単位フラグ], "                 
		xSql = xSql & "販売対象国コード, 販売対象地域コード, [定貫/不定貫フラグ], [ＣＦ投入量], [取り扱い注意（危険物等）区分], "  
		xSql = xSql & "基本情報の更新日, メーカー発売日, メーカー終売日, 新規登録日付, 最新変更日付, 削除日付, 情報公開可能年月日, "
		xSql = xSql & "[メーカー名（正式メーカー名）], [メーカー名（正式メーカーカナ名）], [商品名－短縮メーカー名], "             
		xSql = xSql & "[商品カナ名－短縮メーカー名], [メーカー正式商品名], [メーカー正式商品名（カナ）], [商品名（漢字）], "       
		xSql = xSql & "[商品名・長], [商品名・短], [商品カナ名・長], [商品カナ名・短], レシート名, [ブランド名（漢字）], "         
		xSql = xSql & "[ブランド名（カナ）], [サブブランド名（漢字）], 商品グループ, 変更内容, [IF/DB登録許可区分], "
		xSql = xSql & "[ﾚｺｰﾄﾞ連番],[登録・更新・削除区分],"
		xSql = xSql & "荷姿規格,"
	case 1 'WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[アレルギー物質：小麦], [アレルギー物質：そば], [アレルギー物質：卵], [アレルギー物質：乳], "                
		xSql = xSql & "[アレルギー物質：落花生], 推奨以下のアレルギー物質確認実施, [アレルギー物質：あわび], "                      
		xSql = xSql & "[アレルギー物質：いか], [アレルギー物質：いくら], [アレルギー物質：えび], [アレルギー物質：オレンジ], "      
		xSql = xSql & "[アレルギー物質：かに], [アレルギー物質：キウイフルーツ], [アレルギー物質：牛肉], [アレルギー物質：くるみ], "
		xSql = xSql & "[アレルギー物質：さけ], [アレルギー物質：さば], [アレルギー物質：大豆], [アレルギー物質：鶏肉], "            
		xSql = xSql & "[アレルギー物質：豚肉], [アレルギー物質：まつたけ], [アレルギー物質：もも], [アレルギー物質：やまいも], "    
		xSql = xSql & "[アレルギー物質：りんご], [アレルギー物質：ゼラチン], [アレルギー物質：バナナ], [アレルギー物質：魚介類], "  
		xSql = xSql & "主原料の遺伝子組み換え区分, 主原料の遺伝子組み換え表示の有無, 主原料の遺伝子組み換え義務表示, "              
		xSql = xSql & "[アレルギー物質：カシューナッツ],[アレルギー物質：ごま]," 
	case 2 'WM_FDB商品情報_価格他
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "ユニット容量, ユニット単位コード, 消費税区分, 消費税率, [tax agency code], メーカー希望小売価格区分, "    
		xSql = xSql & "メーカー希望小売価格本体総額区分, メーカー希望小売価格, 新価格, 希望小売価格切替日付, 新価格適用日, "     
		xSql = xSql & "空容器保証金単価, 空容器保証金単価切替日, 仕切価格, 二次卸価格, 三次卸価格, 倉入れ条件, 二次直送条件, "   
		xSql = xSql & "三次直送条件, 小売直送条件, 条件単位, [納価・条件情報の更新日], 酒類識別区分, 酒類分類, 単品容量, "       
		xSql = xSql & "アルコール分, ワインカラー, ワイン原産地, ワイン分類, エキス分, 製法品質表示コード, 製法品質内訳コード, " 
		xSql = xSql & "日本酒度, 酸度, 都道府県コード, 酒類味分類, 清酒麹米名, 清酒麹米歩合, 清酒掛米名, 清酒掛米歩合, "         
		xSql = xSql & "清酒濃淡度区分, 洋酒分類, 調理方法有無区分, 揚げる, 電子レンジ, フライパン, コンベクションオーブン, "     
		xSql = xSql & "湯煎, 蒸す, 煮る, オーブントースター, 自然解凍, 流水解凍, 冷蔵庫解凍, 希釈, "                             
	case 3 'WM_FDB商品情報_計算用栄養成分
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[計算用栄養成分：分析・計算単位], [計算用栄養成分：分析・計算区分（栄養表示基準５項目）], " 
		xSql = xSql & "[計算用栄養成分：エネルギー（ｋｃａｌ）], [計算用栄養成分：たんぱく質（ｇ）], [計算用栄養成分：脂質（ｇ）], " 
		xSql = xSql & "[計算用栄養成分：炭水化物（ｇ）], [計算用栄養成分：ナトリウム（ｍｇ）], [計算用栄養成分：分析・計算区分（栄養表示基準５項目以外）], "
		xSql = xSql & "[計算用栄養成分：灰分（ｇ）], [計算用栄養成分：カリウム（ｍｇ）], [計算用栄養成分：カルシウム（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：マグネシウム（ｍｇ）], [計算用栄養成分：リン（ｍｇ）], [計算用栄養成分：鉄（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：亜鉛（ｍｇ）], [計算用栄養成分：銅（ｍｇ）], [計算用栄養成分：マンガン（ｍｇ）], " 
		xSql = xSql & "[計算用栄養成分：ビタミンＡ（μｇ）], [計算用栄養成分：レチノール（μｇ）], [計算用栄養成分：α－カロテン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：β－カロテン（μｇ）], [計算用栄養成分：クリプトキサンチン（μｇ）], [計算用栄養成分：β－カロテン当量（μｇ）], "
		xSql = xSql & "[計算用栄養成分：レチノール当量（μｇ）], [計算用栄養成分：ビタミンＤ（μｇ）], [計算用栄養成分：ビタミンＥ（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：α－トコフェロール（ｍｇ）], [計算用栄養成分：β－トコフェロール（ｍｇ）], [計算用栄養成分：γ－トコフェロール（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：δ－トコフェロール（ｍｇ）], [計算用栄養成分：ビタミンＫ（μｇ）], [計算用栄養成分：ビタミンＢ１（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ２（ｍｇ）], [計算用栄養成分：ナイアシン（ｍｇ）], [計算用栄養成分：ビタミンＢ６（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ１２（μｇ）], [計算用栄養成分：葉酸（μｇ）], [計算用栄養成分：パントテン酸（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＣ（ｍｇ）], [計算用栄養成分：飽和脂肪酸（ｇ）], [計算用栄養成分：一価不飽和脂肪酸（ｇ）], "
		xSql = xSql & "[計算用栄養成分：多価不飽和脂肪酸（ｇ）], [計算用栄養成分：コレステロール（ｍｇ）], [計算用栄養成分：水溶性食物繊維（ｇ）], "
		xSql = xSql & "[計算用栄養成分：不水溶性食物繊維（ｇ）], [計算用栄養成分：食物繊維総量（ｇ）], [計算用栄養成分：糖質（ｇ）], "
		xSql = xSql & "[計算用栄養成分：食塩相当量（ｇ）], [計算用栄養成分：ショ糖（ｇ）], [計算用栄養成分：クロム（μｇ）], "
		xSql = xSql & "[計算用栄養成分：セレン（μｇ）], [計算用栄養成分：ヨウ素（μｇ）], [計算用栄養成分：ビオチン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：糖類（ｇ）], " 
	case 4 'WM_FDB商品情報_表示1
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[容器材質表示の有無], [使用資材], [使用資材（部位名）], [製造年月日の表示有無], "              
		xSql = xSql & "[賞味期限・消費期限の表示有無], 原産国コード, 原産国, 一括表示の有無, [一括表示：名称区分], "  
		xSql = xSql & "[一括表示：名称], [一括表示：原材料名], [一括表示：内容量], [内容量表示（カナ）], "            
		xSql = xSql & "[一括表示：固形量], [一括表示：内容総量], [一括表示：保存方法], [一括表示：原料原産地名], "   
	case 5 'WM_FDB商品情報_表示2
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[一括表示：使用上の注意], [一括表示：使用方法], [一括表示：殺菌方法], [一括表示：凍結前加熱の有無], " 
		xSql = xSql & "[一括表示：加熱調理の必要性], [一括表示：でん粉含有量], [一括表示：無脂乳固形分], "                   
		xSql = xSql & "[一括表示：乳脂肪分], [一括表示：期限], [一括表示：その他表示], 産地表示対象原材料の有無, "           
		xSql = xSql & "産地表示対象原材料の名称, 産地表示対象原材料の産地, 対象原材料に占める表示産地原材料の割合, "         
	case 6 'WM_FDB商品情報_表示用栄養成分
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[栄養成分表示の有無], 栄養成分強調表示, [表示栄養成分：分析・計算単位], [表示栄養成分：分析・計算区分], " 
		xSql = xSql & "[表示栄養成分：エネルギー], [表示栄養成分：たんぱく質], [表示栄養成分：脂質], [表示栄養成分：炭水化物], " 
		xSql = xSql & "[表示栄養成分：ナトリウム], [表示栄養成分：灰分], [表示栄養成分：カリウム], [表示栄養成分：カルシウム], " 
		xSql = xSql & "[表示栄養成分：マグネシウム], [表示栄養成分：リン], [表示栄養成分：鉄], [表示栄養成分：亜鉛], "           
		xSql = xSql & "[表示栄養成分：銅], [表示栄養成分：マンガン], [表示栄養成分：ビタミンＡ], [表示栄養成分：レチノール], "   
		xSql = xSql & "[表示栄養成分：α－カロテン], [表示栄養成分：β－カロテン], [表示栄養成分：クリプトキサンチン], "         
		xSql = xSql & "[表示栄養成分：β－カロテン当量], [表示栄養成分：レチノール当量], [表示栄養成分：ビタミンＤ], "           
		xSql = xSql & "[表示栄養成分：ビタミンＥ], [表示栄養成分：α－トコフェロール], [表示栄養成分：β－トコフェロール], "     
		xSql = xSql & "[表示栄養成分：γ－トコフェロール], [表示栄養成分：δ－トコフェロール], [表示栄養成分：ビタミンＫ], "     
		xSql = xSql & "[表示栄養成分：ビタミンＢ１], [表示栄養成分：ビタミンＢ２], [表示栄養成分：ナイアシン], "                 
		xSql = xSql & "[表示栄養成分：ビタミンＢ６], [表示栄養成分：ビタミンＢ１２], [表示栄養成分：葉酸], "                     
		xSql = xSql & "[表示栄養成分：パントテン酸], [表示栄養成分：ビタミンＣ], [表示栄養成分：飽和脂肪酸], "                   
		xSql = xSql & "[表示栄養成分：一価不飽和脂肪酸], [表示栄養成分：多価不飽和脂肪酸], [表示栄養成分：コレステロール], "     
		xSql = xSql & "[表示栄養成分：水溶性食物繊維], [表示栄養成分：不溶性食物繊維], [表示栄養成分：食物繊維総量], "           
		xSql = xSql & "[表示栄養成分：糖質], [表示栄養成分：食塩相当量], [表示栄養成分：ショ糖], [表示栄養成分：クロム], "       
		xSql = xSql & "[表示栄養成分：セレン], [表示栄養成分：ヨウ素], [表示栄養成分：ビオチン], [表示栄養成分：糖類], "         
	case 7 'WM_FDB商品情報_品質一般
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "業界カテゴリ分類, 原型バラ単位の重量規定, 原型バラ重量, [原型バラサイズ＜幅＞], [原型バラサイズ＜高さ＞], "
		xSql = xSql & "[原型バラサイズ＜奥行＞], 原型バラの単品当たり入数目安, [召し上がり方・利用方法], 製造者名, 製造者住所, "  
		xSql = xSql & "製造者電話番号, 販売者名, 販売者住所, 販売者電話番号, 輸入者名, 輸入者住所, 輸入者電話番号, 加工者名, "    
		xSql = xSql & "加工者住所, 消費者問い合わせ先, 品質情報作成承認日, 品質保持剤の有無, [有機・特定栽培表示], "              
		xSql = xSql & "[警告・ＰＬ対応表示], 病者用食品, [妊産婦、授乳婦用調製粉乳], 乳幼児用調製粉乳, "                          
		xSql = xSql & "[えん下困難者用食品（高齢者用食品）], 特定保健用食品, 栄養機能食品, 特別用途食品等の商品コメント, "        
		xSql = xSql & "米トレーサビリティ対象区分,"
	case 8 'WM_FDB商品情報_品質詳細
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "製造者のＰＬ保険加入内容, 製造工場のアレルゲンコンタミ注意喚起, 販売者のＰＬ保険加入内容, "                
		xSql = xSql & "[品質系・栄養情報の更新日], [原材料（個別）], [原材料（個別）の配合比率], 製造工程図, 製造工程図_拡張子, " 
		xSql = xSql & "自社検査室の有無, 品質規格と管理基準, [品質規格と管理基準_拡張子], "                                       
	case 9 'WM_FDB商品情報_品質詳細2
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "期限表示例,販売者PL保険加入の有無, 製造者PL保険加入の有無, 工場名, 工場住所, 金属探知器の有無, [金属探知器（ＦＥ）], " 
		xSql = xSql & "[金属探知器（ＳＵＳ）], その他異物除去方法, ウエイトチェッカーの有無, アレルギー物質コンタミ可能性の有無," 
		xSql = xSql & "[品質規格（検査項目）], [品質規格（管理基準）], [品質規格（検査頻度）], [製造工程図（文字）], ＡＳＰ規格書システム連携フラグ,"
	case 10 'WM_FDBITF情報
		xSql = xSql & "ITFコード, メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード,ＳＤＰコード, "
		xSql = xSql & "[ＪＡＮ＋荷姿], ＩＴＦコード識別区分, ソースマーキングの有無, 酒類識別区分, [メーカー正式商品名（カナ）], [商品名・長]," 
		xSql = xSql & "[商品カナ名・長], [商品名・短], メーカー希望小売価格, 新価格, 希望小売価格切替日付, 新価格適用日, 空容器保証金単価, "
		xSql = xSql & "空瓶保証金単価, 空容器保証金単価切替日, 請求書表示入数, [パック（中装）ＧＴＩＮ], [パック（中装）次下位層ＧＴＩＮ], "
		xSql = xSql & "[パック（中装）単品入数], [パック（中装）サイズ（縦）], [パック（中装）サイズ（横）], [パック（中装）サイズ（高さ）],"
		xSql = xSql & "[パック（中装）包装区分], [パック（中装）重量], [パック（中装）容積], [パック（中装）プライベートコード]," 
		xSql = xSql & "[パック（中装）共通商品コード], [パック（中装）旧ＧＴＩＮ], [パック（中装）旧共通商品コード], "
		xSql = xSql & "[パック（中装）メーカー出荷単位], [パック（中装）印字フラグ], [ケース（外装）ＧＴＩＮ], [ケース（外装）次下位層ＧＴＩＮ]," 
		xSql = xSql & "[ケース（外装）単品入数], [ケース（外装）サイズ（縦）], [ケース（外装）サイズ（横）], [ケース（外装）サイズ（高さ）]," 
		xSql = xSql & "[ケース（外装）重量], [ケース（外装）容積], [ケース（外装）プライベートコード], [ケース（外装）共通商品コード], "
		xSql = xSql & "[ケース（外装）旧ＧＴＩＮ], [ケース（外装）旧共通商品コード], [ケース（外装）メーカー出荷単位], [ケース（外装）印字フラグ]," 
		xSql = xSql & "[梱（バンド掛・半裁品）ＧＴＩＮ], [梱（バンド掛・半裁品）次下位層ＧＴＩＮ], [梱（バンド掛・半裁品）単品入数], "
		xSql = xSql & "[梱（バンド掛・半裁品）サイズ（縦）], [梱（バンド掛・半裁品）サイズ（横）], [梱（バンド掛・半裁品）サイズ（高さ）]," 
		xSql = xSql & "[梱（バンド掛・半裁品）重量], [梱（バンド掛・半裁品）容積], [梱（バンド掛・半裁品）プライベートコード], "
		xSql = xSql & "[梱（バンド掛・半裁品）共通商品コード], [梱（バンド掛・半裁品）旧ＧＴＩＮ], [梱（バンド掛・半裁品）旧共通商品コード], "
		xSql = xSql & "[梱（バンド掛・半裁品）メーカー出荷単位], [梱（バンド掛・半裁品）印字フラグ], [バンド掛・半裁品区分], パレットＧＴＩＮ," 
		xSql = xSql & "パレット次下位層ＧＴＩＮ, パレット単品入数, [パレットサイズ（縦）], [パレットサイズ（横）], [パレットサイズ（高さ）]," 
		xSql = xSql & "パレット重量, パレット容積, パレットプライベートコード, パレット旧ＧＴＩＮ, [使用パレットサイズ－縦], "
		xSql = xSql & "[使用パレットサイズ－横], 使用パレット種類, パレット段数, ハイ組み, メーカーパレット才数, パレット当たり積載数量," 
		xSql = xSql & "パレットメーカー出荷単位, パレット印字フラグ, 新規登録日付, 最新変更日付, 削除日付, 情報公開可能年月日, "
		xSql = xSql & "[単品（個装）プライベートコード], [単品（個装）共通商品コード], レコード連番, [登録・更新・削除区分], "
	case 11 'WM_FDB内訳情報
		xSql = xSql & "メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "内訳商品のメーカープライベートコード, 内訳商品の共通商品コード, 個入数, [登録・更新・削除区分],"
	case 12 'WM_FDB画像情報
		xSql = xSql & "メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード,画像区分, "
		xSql = xSql & "[棚割サイズ＜幅＞],[棚割サイズ＜高さ＞],[棚割サイズ＜奥行＞],[フック穴位置X],[フック穴位置Y],[フック穴サイズ],"
		xSql = xSql & "[フック穴サイズ単位],[圧縮率＜幅＞],[圧縮率＜高さ＞],[圧縮率＜奥行＞],[上商品重なりサイズ],[下商品重なりサイズ],"
		xSql = xSql & "[重なり形式],[重なり＜幅＞],[重なり＜高さ＞],[重なり＜奥行＞],[重なり単位],[商品説明],[商品画像取込URL],"
		xSql = xSql & "[高精細画像情報],[画像使用上の注意],[画像登録更新日],[画像ファイル],[拡張子],[登録・更新・削除区分],"
	case 13 'WM_FDBASPIT使用期間
		xSql = xSql & "メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "case when ASPIT使用開始日<>'' then ASPIT使用開始日 else '0000/00/00' end, "
		xSql = xSql & "case when ASPIT使用終了日<>'' then ASPIT使用終了日 else '9999/99/99' end, "
		xSql = xSql & "添付ファイル備考, 添付ファイル, 添付ファイル_拡張子,"
	case 14 'WM_FDBﾒｰｶｰ登録商品_IN
		xSql = xSql & "ASPITﾒｰｶｰCD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "指定業者CD, 非公開ﾌﾗｸﾞ,ﾌｧｲﾈｯﾄﾌﾗｸﾞ,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,"
	case 15 'WM_FDB公開商品設定
		xSql = xSql & "仕入先CD, 企業CD, 業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,"
	end select
		
	afSqlColumn = xSql

End Function
%>

<%
Function afDeleteMasterT()
'************************************************************************
'*  関数名　　: afDeleteMasterT() 
'*  版数　　　: 001
'*  機能概要　: 削除対象のﾃﾞｰﾀをﾏｽﾀﾃｰﾌﾞﾙからDelete
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*          　: 2010/01/18 Rev 10.1.18 全外食企業登録対応  by 池松
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xData()
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim cntest
Dim xCnt
Dim xTmpDeleteCount
Dim xTmpDelete()
Dim xSousaDate

	afDeleteMasterT = false

	on error resume next

	if CStr(Request("hidTmpReadFlg")) = "0" then
	'【マスタ削除】
	else
	'【一時保存データ削除】
		'■■■削除対象のTMPのキーを取得
		'読込添付があれば削除
		xSql = "SELECT 業者CD,企業CD,メーカーコード,メーカープライベートコード,共通商品コード,TMP作成日時 "
		xSql = xSql & "FROM WM_FDB一時保存情報 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTmpDeleteCount,xTmpDelete,false)
		select case xResult
		case SQL_NG			'異常終了
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function
		case SQL_DATA_NONE
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):TMP削除対象なし？？？【SQL】" & xSql, "Error","fmf020")
			exit function
		end select		
	end if

	'操作監視履歴(削除開始)
	xSousaDate = cfSetDatetime
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, xSousaDate)
	End If
	
	objConn.BeginTrans
	call xDebugLog("meisai.asp","afDeleteMasterT",0,"","","","") '★★★デバッグログ
	
	for xIdx = 0 to 14
		if CStr(Request("hidTmpReadFlg")) = "0" then
			'**ﾏｽﾀﾃｰﾌﾞﾙ削除
			if agblTblFlg = 1 then
				xSql = "DELETE FROM " & agTableName(xIdx) & "_企業"
				xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd & " "
			else
				xSql = "DELETE FROM " & agTableName(xIdx)
				xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd & " "
			end if		
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		else
			'**TMP削除
			xSql = "DELETE FROM " & Replace(agTableName(xIdx),"M_","TMP_")
			xSql = xSql & " WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "   AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "   AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "   AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "   AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "   AND 作成日時='" & xTmpDelete(5,0) & "'"
		end if

		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
	next
	for xIdx = 0 to 14
		'**ﾜｰｸﾃｰﾌﾞﾙ削除
		xSql = "DELETE FROM W" & agTableName(xIdx)
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		call xDebugLog("meisai.asp","afDeleteMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
	next
	
	'特定ﾕｰｻﾞ
	if CStr(Request("hidTmpReadFlg")) = "0" then
		if agblTblFlg = 1 then
			xSql = "DELETE FROM " & agTableName(16) & "_企業"
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd & " "
		else
			xSql = "DELETE FROM " & agTableName(16)
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd & " "
		end if		
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
	end if
	
	'FDBﾒｰｶｰ商品情報
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
	
		if CStr(Request("hidTmpReadFlg")) = "0" then
			'**ﾏｽﾀﾃｰﾌﾞﾙ削除
			xSql = "DELETE FROM M_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD & " "
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		else
			'**TMP削除
			xSql = "DELETE FROM TMP_FDBﾒｰｶｰ登録商品_IN"
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD & " "
			xSql = xSql & "   AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "   AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "   AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "   AND 作成日時='" & xTmpDelete(5,0) & "'"
		end if

		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		
		xSql = "DELETE FROM WM_FDBﾒｰｶｰ登録商品_IN "
		xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD & " "
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & " AND SESSIONID='" & session.SessionID & "'"
		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		
		'M_FDB公開商品情報/WM_FDB公開商品情報
		if CStr(Request("hidTmpReadFlg")) = "0" then
			'**ﾏｽﾀﾃｰﾌﾞﾙ削除
			xSql = "DELETE FROM M_FDB公開商品設定 "
			if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
				xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
			else
				xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		else
			'**TMP削除
			xSql = "DELETE FROM TMP_FDB公開商品設定"
			xSql = xSql & " WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "   AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "   AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "   AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "   AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "   AND 作成日時='" & xTmpDelete(5,0) & "'"
		end if
		
		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		
		xSql = "DELETE FROM WM_FDB公開商品設定 "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
			xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
		else
			xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & " AND SESSIONID='" & session.SessionID & "'"
		call xDebugLog("meisai.asp","afDeleteMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if

	end if
	
	'FDB商品情報関連_企業
	if SESSION("PROCID")="FMF025" then
		xSql = "SELECT * FROM M_FDB商品関連_企業"
		xSql = xSql & " WHERE 企業CD = " & SESSION("wk_ComCd")
		xSql = xSql & " AND 業者CD = " & Request("GCd")
		xSql = xSql & " AND 業者食材CD = '" & Request("GSyokuzaiCd") & "'"
		select case cfMkArraySearchData(xSql,xTemp,xData,false)
		case SQL_SUCCESS
			xSql = "DELETE FROM M_FDB商品関連_企業"
			xSql = xSql & " WHERE 企業CD = " & SESSION("wk_ComCd")
			xSql = xSql & " AND 業者CD = " & Request("GCd")
			xSql = xSql & " AND 業者食材CD = '" & Request("GSyokuzaiCd") & "'"
			call xDebugLog("meisai.asp","afDeleteMasterT",3,"","","",xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afDeleteMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("meisai.asp","afDeleteMasterT",2,"","","",xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select
	end if
	
	objConn.CommitTrans
	call xDebugLog("meisai.asp","afDeleteMasterT",1,"","","","") '★★★デバッグログ
	
	'操作監視履歴(削除終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xSousaDate)
	End If
		
	afDeleteMasterT = true

End Function
%>

<%
Function afDeleteWorkT()
'************************************************************************
'*  関数名　　: afDeleteWorkT() 
'*  版数　　　: 001
'*  機能概要　: 削除対象のﾃﾞｰﾀをﾜｰｸﾃｰﾌﾞﾙからDelete
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xData()
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim cntest
Dim xCnt

	afDeleteWorkT = false

	on error resume next

	objConn.BeginTrans
	call xDebugLog("meisai.asp","afDeleteWorkT",0,"","","","") '★★★デバッグログ

	for xIdx = 0 to 13
		'**ﾏｽﾀﾃｰﾌﾞﾙ削除
		xSql = "DELETE FROM W" & agTableName(xIdx)
		xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd & " "
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & " AND SESSIONID='" & session.SessionID & "'"
		call xDebugLog("meisai.asp","afDeleteWorkT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteWorkT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
	next

	'FDBﾒｰｶｰ商品情報
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "DELETE FROM WM_FDBﾒｰｶｰ登録商品_IN "
		xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD & " "
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & " AND SESSIONID='" & session.SessionID & "'"
		call xDebugLog("meisai.asp","afDeleteWorkT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteWorkT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		
		'FDB公開商品
		xSql = "DELETE FROM WM_FDB公開商品設定 "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
			xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
		else
			xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & " AND SESSIONID='" & session.SessionID & "'"
		call xDebugLog("meisai.asp","afDeleteWorkT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afDeleteWorkT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("meisai.asp","afDeleteWorkT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		
	end if
	
	objConn.CommitTrans
	call xDebugLog("meisai.asp","afDeleteWorkT",1,"","","","") '★★★デバッグログ
		
	afDeleteWorkT = true

End Function
%>

