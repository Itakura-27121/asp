<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*  更新履歴　　　: 2005/05/23 Ver 003 半製品の途中経過表示対応  by 山村
'*  更新履歴　　　: 2005/06/08 Ver 004 計算結果クリア機能追加  by toho大森
'*  更新履歴　　　: 2005/06/21 Ver 005 計算結果クリア機能バグ修正  by toho大森
'*  更新履歴　　　: 2005/06/22 Ver 006 計算結果削除機能追加  by toho大森
'*  更新履歴　　　: 2005/07/05 Ver 007 配送部門対応  by toho大森
'*  更新履歴　　　: 2005/07/06 Ver 008 ヘッダ固定化対応  by toho大森
'*  　　　　　　　: 2008/11/05 Rev 8.11.5 初期表示時、検索結果(なし)が別ｳｨﾝﾄﾞｳで表示されるバグ対応 by M.Iiduka
'*              　: 2009/04/01 Rev 9.4.1 join条件、ﾒﾆｭｰCD⇒ﾒﾆｭｰCDX by M.Iiduka
'*          　    : 2010/05/25 Rev 10.5.25 当日納品がある場合の不具合対応 by M.Iiduka
'*				  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'*                : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim aglngKigyoCd			'企業CD
Dim aglngTenpoCd			'店舗CD
Dim aglngBumonCd			'部門CD → 追加
Dim aglngKamokuCd			'科目CD → 追加
Dim aglngChikuCd			'地区CD → 追加

Dim agstrTenpoMenuFlg			'--- 店舗ﾒﾆｭｰﾌﾗｸﾞ（0:業態ﾒﾆｭｰ、1:店舗ﾒﾆｭｰ）
Dim aglngGyoutaiCd				'--- 業態ｺｰﾄﾞ
Dim apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類発注区分
Dim apstrSelMenuBunrui1Cd		'--- 引継ﾒﾆｭｰ分類1CD
Dim apstrSelMenuBunrui2Cd		'--- 引継ﾒﾆｭｰ分類2CD
Dim apintMenuBunruiIndex		'--- ﾒﾆｭｰ分類1かﾒﾆｭｰ分類2かの判断ｲﾝﾃﾞｯｸｽ


Dim aglngUserCd				'ユーザID
Dim agstrWkTime				'ワークファイル登録用作成日時
Dim agintError				'エラーCD
Dim agstrPhase				'フェイズ
Dim agstrHacchuDay			'発注日
Dim agstrUriageDay			'売上日
Dim agstrUriageDay_Tbl(6)	'表示用売上日配列
Dim agstrHyojiTbl()			'表示用配列
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim agintPageHoukou			'ページの方向
Dim aglngRecCnt				'検索結果データ総数
Dim agstrKoushinTime		'データ更新時間
Dim agstrSeigyoDate			'次画面制御日付
dim spintRecCont
Dim agstrWkID				'WKファイルKey
Dim apstrHyojiTbl()			'表示用配列(仕入先)
Dim apstrHyojiTbl2()		'表示用配列(配送部門)
Dim apstrKirikaeTime		'発注日切替時間
Dim apstrNow				'現在日(発注日切り替え時間考慮済み)
Dim apstrTime				'現在時刻(発注日切り替え時間考慮済み)

Dim agstrMinDay				'最低納品日(当日)

Dim apstrKanshiTime			'--- 操作監視履歴時間
Dim apintKeisanFlg			'--- 計算対象のデータがあるかのﾌﾗｸﾞ（0:なし、1:あり）

	'メイン
	call asMain

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrKanshiTime)
	end if

	call cfCloseDatabase	'DB接続解除

%>

<%	
Sub asMain()
Dim xStr
Dim xTemp

	'on error resume next

	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		agintError = 10
		call asErrorHTML
		exit sub
	end if

	'操作監視履歴(検索開始)
	apstrKanshiTime = cfSetDatetime()
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrKanshiTime)
	end if

	aglngKigyoCd = Session("wk_ComCD")					'企業CD
	aglngTenpoCd = Request("hidTenpoCd")				'店舗CD
	aglngBumonCd = Request("hidBumonCd")				'部門CD → 追加
	aglngKamokuCd = Request("hidKamoku")				'科目CD → 追加

	'--- 店舗ﾒﾆｭｰﾌﾗｸﾞ
	agstrTenpoMenuFlg = Trim(CStr(Request("hidTenpoMenuFlg")))
	If agstrTenpoMenuFlg = "" Then
		agstrTenpoMenuFlg = "0"
	End If

	'--- ﾒﾆｭｰ分類発注区分
	apintMenuBunruiHacchuKbn = Trim(CStr(Request("hidMenuBunruiHacchuKbn")))
	If apintMenuBunruiHacchuKbn = "" Then
		apintMenuBunruiHacchuKbn = "0"
	End If
	
	'--- ﾒﾆｭｰ分類1
	apstrSelMenuBunrui1Cd = Trim(CStr(Request("hidMenuBunrui1")))
	If apstrSelMenuBunrui1Cd = "" Or apstrSelMenuBunrui1Cd = "NOSELECT" Then
		apstrSelMenuBunrui1Cd = "0"
	End If
	
	'--- ﾒﾆｭｰ分類2
	apstrSelMenuBunrui2Cd = Trim(CStr(Request("hidMenuBunrui2")))
	If apstrSelMenuBunrui2Cd = "" Or apstrSelMenuBunrui2Cd = "NOSELECT" Then
		apstrSelMenuBunrui2Cd = "0"
	End If
	
	'M_店舗から業態CDを抽出
	xStr = "SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngGyoutaiCd,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		exit sub
	end select

	'M_店舗から地区CDを抽出
	xStr = "SELECT 地区CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngChikuCd,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		exit sub
	end select

	aglngUserCd = Session("LogonID")					'ユーザID
	agintError = 0										'エラーコード(初期化)
	agstrPhase = Request("hidPhase")					'フェイズ
	agintHyojiKensu = Request("selKensu")							'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー
	agintPageHoukou = Request("hidPageHoukou")			'ページの方向
	agstrHacchuDay = Request("hidHacchuDay")			'発注日
	agstrUriageDay = Request("hidUriageDay")			'売上日
	agstrWkTime = Request("hidWkTime")					'ワークファイル登録用作成日時
	if agstrWkTime = "" then
		agstrWkTime = apstrKanshiTime
	end if
	agstrWkID = SESSION.SessionID 

	'発注日設定
	agstrMinDay = agstrHacchuDay

	'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,apstrKirikaeTime,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	end select
	
	'現在日設定
	apstrNow = cfSetDatetime()
	if cstr(apstrKirikaeTime) >= cstr(mid(apstrNow,12,5)) then
	'システム日付－1 & 時刻に２４を加える
		xTemp = 24 + int(left(mid(apstrNow,12,5),2)) 
		apstrTime = xTemp & right(mid(apstrNow,12,5),3)
		apstrNow = left(dateadd("d",-1,apstrNow),10)
	else
	'システム日付
		apstrTime = mid(apstrNow,12,5)
		apstrNow = left(apstrNow,10)
	end if
	
	select case agstrPhase
	case "1"
	'改ページ時
		'ワークテーブル更新
		if afWkKoushin = false then
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
	case "2"
	'計算開始時
		'ワークテーブル更新
		if afWkKoushin = false then
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		

		'トランザクション開始
		objConn.BeginTrans		
		
		'ﾒﾆｭｰ予測Fデータ登録
		if afMenuYosokuKoushin = false then
			objConn.RollbackTrans
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		
		'--- 計算対象のデータがない場合、処理終了
		if apintKeisanFlg = 0 then 
			objConn.RollbackTrans
			'--- 結果画面へ
			call asKekkaHTML(4)
			exit sub
		end if
					
		'仕入先締め時間取得
		if afGetShiire = false then
			objConn.RollbackTrans
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		
		'配送部門締め時間取得
		if afGetHaisou = false then
			objConn.RollbackTrans
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		
		'ﾒﾆｭｰ予測計算Fデータ登録
		if afMenuYosokuKeisanKoushin = false then
			objConn.RollbackTrans
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		'ﾒﾆｭｰ予測訂正Fデータ登録
		if afMenuYosokuTeiseiKoushin = false then
			objConn.RollbackTrans
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if
		'WH_ﾒﾆｭｰ別発注入力更新2の削除
'		xStr = "DELETE FROM WH_ﾒﾆｭｰ別発注入力更新2 "
'		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
'		objConn.execute(xStr)

		objConn.CommitTrans
	
		'ﾒﾆｭｰ別食材訂正入力画面を開く
		aglngRecNum = aglngRecNum-agintHyojiKensu		'ページのレコードナンバー
		agintPageHoukou = 1								'ページの方向
	case else
	'初回時
		aglngRecNum = 0									'ページのレコードナンバー
		agintPageHoukou = 0								'ページの方向
		agstrUriageDay = dateadd("d",1,agstrHacchuDay)	'売上日
	
		'表示データ取得
		if afGetData <> True then
			if afGetData = false then
				'エラー画面へ
				call asErrorHTML
				exit sub
			else
				exit sub
			end if
		end if
		'ワークテーブルに保存
		if afSaveToWk = false then
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if

		'クリア押下時 → 追加
		if agstrPhase = "3" then
			'ワークテーブルをクリア
			if afClearToWk = false then
				'エラー画面へ
				call asErrorHTML
				exit sub
			end if
		end if
	end select
	
	'計算結果削除押下時 → 追加
	if agstrPhase = "4" then
		'当該計算結果データを削除
		if afDeleteData = false then
			'エラー画面へ
			call asErrorHTML
			exit sub
		end if

		'HTML出力
		call asKekkaHTML(2)
	else
		'ワークテーブルからデータ取得
		if afGetHyojiDataTbl = false then
			call asErrorHTML
			exit sub
		end if

		'HTML出力
		call asMakeHTML	
	end if

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*  更新履歴　: 2009/04/01 Rev 9.4.1 join条件、ﾒﾆｭｰCD⇒ﾒﾆｭｰCDX by M.Iiduka
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'*            : 2012/05/17 Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apstrMenuTbl()		'ﾒﾆｭｰ配列
Dim apstrUriageTbl()	'売上数量配列
Dim apstrTempTbl()
Dim xIdx
Dim xRow
Dim xIdx2
Dim xCount

Dim xTenpoMenuFlg
Dim xTenpoCd

	afGetData = false
	
	'■店舗ﾒﾆｭｰの存在確認
	xStr = ""
	xStr = xStr	& "SELECT 店舗CD"
	xStr = xStr	&  " FROM M_店舗ﾒﾆｭｰ"
	xStr = xStr	& " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr	&	" AND 店舗CD = " & aglngTenpoCd

	xTenpoMenuFlg = cfGetSearchData(xStr,xTenpoCd,False)
	select case xTenpoMenuFlg
		Case SQL_NG
			'--- ｴﾗｰ
			agintError = 99
			Exit Function
	end select

	'■明細表示データの取得
	If xTenpoMenuFlg = SQL_SUCCESS Then
		'--- 店舗ﾒﾆｭｰのデータ取得
		agstrTenpoMenuFlg = "1"
		
		xStr = ""
		xStr = xStr & " SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xStr = xStr & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
		xStr = xStr & ",M_店舗ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ"
		xStr = xStr & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xStr = xStr & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
		'xStr = xStr & ",WK_ﾚｼﾋﾟ.新旧区分"
		xStr = xStr & ",Max(WK_ﾚｼﾋﾟ.新旧区分) AS 新旧区分"
		
		xStr = xStr & " FROM M_店舗ﾒﾆｭｰ"
		xStr = xStr & " LEFT JOIN M_店舗ﾒﾆｭｰ部門 ON M_店舗ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ部門.企業CD"
		xStr = xStr &                  " AND M_店舗ﾒﾆｭｰ.店舗CD=M_店舗ﾒﾆｭｰ部門.店舗CD"
		xStr = xStr &                  " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分 FROM M_店舗ﾚｼﾋﾟ WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分) WK_ﾚｼﾋﾟ"
		xStr = xStr &                   " ON M_店舗ﾒﾆｭｰ.企業CD=WK_ﾚｼﾋﾟ.企業CD"
		xStr = xStr &                  " AND M_店舗ﾒﾆｭｰ.店舗CD=WK_ﾚｼﾋﾟ.店舗CD"
		xStr = xStr &                  " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'--- ﾒﾆｭｰ分類選択条件(ﾒﾆｭｰ分類1)
		If apstrSelMenuBunrui1Cd <> "0" Then
			xStr = xStr & " INNER JOIN (SELECT 企業CD, Key区分, KeyCD, ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xStr = xStr &			 " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (2,1)"
			xStr = xStr &			 " ) ﾒﾆｭｰ分類選択1"
			xStr = xStr &               " ON M_店舗ﾒﾆｭｰ.企業CD=ﾒﾆｭｰ分類選択1.企業CD"
			xStr = xStr &			   " AND ﾒﾆｭｰ分類選択1.Key区分 IN (2,1)"
			xStr = xStr &			   " AND CASE WHEN ﾒﾆｭｰ分類選択1.Key区分 IN (2) THEN M_店舗ﾒﾆｭｰ.業態CD"
			xStr = xStr &						" WHEN ﾒﾆｭｰ分類選択1.Key区分 IN (1) THEN M_店舗ﾒﾆｭｰ.店舗CD END"
			xStr = xStr &				 " = CASE WHEN ﾒﾆｭｰ分類選択1.Key区分 IN (2) THEN ﾒﾆｭｰ分類選択1.KeyCD"
			xStr = xStr &						" WHEN ﾒﾆｭｰ分類選択1.Key区分 IN (1) THEN ﾒﾆｭｰ分類選択1.KeyCD END"
			xStr = xStr &			   " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=ﾒﾆｭｰ分類選択1.ﾒﾆｭｰCD"
		End If
		'--- ﾒﾆｭｰ分類選択条件(ﾒﾆｭｰ分類2)
		If apstrSelMenuBunrui2Cd <> "0" Then
			xStr = xStr & " INNER JOIN (SELECT 企業CD, Key区分, KeyCD, ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xStr = xStr &			 " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (2,1)"
			xStr = xStr &			 " ) ﾒﾆｭｰ分類選択2"
			xStr = xStr &               " ON M_店舗ﾒﾆｭｰ.企業CD=ﾒﾆｭｰ分類選択2.企業CD"
			xStr = xStr &			   " AND CASE WHEN ﾒﾆｭｰ分類選択2.Key区分 IN (2) THEN M_店舗ﾒﾆｭｰ.業態CD"
			xStr = xStr &						" WHEN ﾒﾆｭｰ分類選択2.Key区分 IN (1) THEN M_店舗ﾒﾆｭｰ.店舗CD END"
			xStr = xStr &				 " = CASE WHEN ﾒﾆｭｰ分類選択2.Key区分 IN (2) THEN ﾒﾆｭｰ分類選択2.KeyCD"
			xStr = xStr &						" WHEN ﾒﾆｭｰ分類選択2.Key区分 IN (1) THEN ﾒﾆｭｰ分類選択2.KeyCD END"
			xStr = xStr &			   " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=ﾒﾆｭｰ分類選択2.ﾒﾆｭｰCD"
		End If

		xStr = xStr & " WHERE M_店舗ﾒﾆｭｰ.企業CD=" & aglngKigyoCd
		xStr = xStr &   " AND M_店舗ﾒﾆｭｰ.店舗CD=" & aglngTenpoCd
		xStr = xStr &   " AND IsNull(WK_ﾚｼﾋﾟ.企業CD,0)<>0"

		'xStr = xStr & " GROUP BY M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD, M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称, M_店舗ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,WK_ﾚｼﾋﾟ.新旧区分"
		xStr = xStr & " GROUP BY M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD, M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称, M_店舗ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xStr = xStr & " ORDER BY M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD" 
	
	Else
		'メニューデータの取得
		agstrTenpoMenuFlg = "0"

		xStr = " SELECT M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xStr = xStr & ",M_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
		xStr = xStr & ",M_ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ"
		xStr = xStr & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xStr = xStr & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
		'xStr = xStr & ",WK_ﾚｼﾋﾟ.新旧区分"
		xStr = xStr & ",MAX(WK_ﾚｼﾋﾟ.新旧区分) AS 新旧区分"
		xStr = xStr & " FROM (SELECT 企業CD,業態CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") WK_店舗"
		xStr = xStr & " LEFT JOIN M_ﾒﾆｭｰ ON WK_店舗.企業CD=M_ﾒﾆｭｰ.企業CD"
		xStr = xStr & "                 AND WK_店舗.業態CD=M_ﾒﾆｭｰ.業態CD"
		xStr = xStr & " LEFT JOIN M_ﾒﾆｭｰ部門 ON M_ﾒﾆｭｰ.企業CD=M_ﾒﾆｭｰ部門.企業CD"
		xStr = xStr & "                 AND M_ﾒﾆｭｰ.業態CD=M_ﾒﾆｭｰ部門.業態CD"
		xStr = xStr & "                 AND M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,業態CD,ﾒﾆｭｰCD,新旧区分 FROM M_ﾚｼﾋﾟ WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,新旧区分) WK_ﾚｼﾋﾟ"
		xStr = xStr & "                  ON M_ﾒﾆｭｰ.企業CD=WK_ﾚｼﾋﾟ.企業CD"
		xStr = xStr & "                 AND M_ﾒﾆｭｰ.業態CD=WK_ﾚｼﾋﾟ.業態CD"
		xStr = xStr & "                 AND M_ﾒﾆｭｰ.ﾒﾆｭｰCDX=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"

		'--- ﾒﾆｭｰ分類選択条件(ﾒﾆｭｰ分類1)
		If apstrSelMenuBunrui1Cd <> "0" Then
			xStr = xStr & " INNER JOIN (SELECT 企業CD, Key区分, KeyCD, ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xStr = xStr &			 " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (2,0)"
			xStr = xStr &			 " ) ﾒﾆｭｰ分類選択1"
			xStr = xStr &               " ON M_ﾒﾆｭｰ.企業CD=ﾒﾆｭｰ分類選択1.企業CD"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ.業態CD = ﾒﾆｭｰ分類選択1.KeyCD"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=ﾒﾆｭｰ分類選択1.ﾒﾆｭｰCD"
		End If
		'--- ﾒﾆｭｰ分類選択条件(ﾒﾆｭｰ分類2)
		If apstrSelMenuBunrui2Cd <> "0" Then
			xStr = xStr & " INNER JOIN (SELECT 企業CD, Key区分, KeyCD, ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xStr = xStr &			 " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
			xStr = xStr &			   " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (2,0)"
			xStr = xStr &			 " ) ﾒﾆｭｰ分類選択2"
			xStr = xStr &               " ON M_ﾒﾆｭｰ.企業CD=ﾒﾆｭｰ分類選択2.企業CD"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ.業態CD = ﾒﾆｭｰ分類選択2.KeyCD"
			xStr = xStr &			   " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=ﾒﾆｭｰ分類選択2.ﾒﾆｭｰCD"
		End If

		xStr = xStr & " WHERE IsNull(WK_ﾚｼﾋﾟ.企業CD,0)<>0"
		'xStr = xStr & " GROUP BY M_ﾒﾆｭｰ.ﾒﾆｭｰCD,M_ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,WK_ﾚｼﾋﾟ.新旧区分" 
		xStr = xStr & " GROUP BY M_ﾒﾆｭｰ.ﾒﾆｭｰCD,M_ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD" 
		xStr = xStr & " ORDER BY M_ﾒﾆｭｰ.ﾒﾆｭｰCD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD" 
		
	'	xStr = "SELECT M_ﾒﾆｭｰ.ﾒﾆｭｰCD, M_ﾒﾆｭｰ.ﾒﾆｭｰ名称, M_ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
	'	xStr = xStr & "FROM M_ﾒﾆｭｰ部門 INNER JOIN (M_ﾒﾆｭｰ INNER JOIN M_店舗 ON M_ﾒﾆｭｰ.企業CD = M_店舗.企業CD) ON "
	'	xStr = xStr & "(M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) AND (M_ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ部門.企業CD) AND "
	'	xStr = xStr & "(M_ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ部門.業態CD) AND (M_店舗.業態CD = M_ﾒﾆｭｰ部門.業態CD) AND "
	'	xStr = xStr & "(M_ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD) "
	'	xStr = xStr & "WHERE M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & aglngTenpoCd & " "
	'	xStr = xStr & "ORDER BY M_ﾒﾆｭｰ.ﾒﾆｭｰCD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD" 
	End If
	
	select case cfMkArraySearchData(xStr,xTemp,apstrMenuTbl,false)
	case SQL_DATA_NONE
	'表示データ存在なし
		afGetData = "None"
		call asKekkaHTML(0)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	'M_レシピにないメニューは対象外にする
'	xStr = "SELECT DISTINCT M_ﾚｼﾋﾟ.ﾒﾆｭｰCD FROM M_ﾚｼﾋﾟ "
'	xStr = xStr & "INNER JOIN M_店舗 ON (M_店舗.業態CD = M_ﾚｼﾋﾟ.業態CD) AND (M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD) "
'	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & aglngTenpoCd & " "
'	xStr = xStr & "ORDER BY M_ﾚｼﾋﾟ.ﾒﾆｭｰCD" 
'	select case cfMkArraySearchData(xStr,xTemp,apstrUriageTbl,True)
'	case SQL_DATA_NONE
'	'表示データ存在なし
'		call asKekkaHTML(0)
'		exit function
'	case SQL_NG
	'エラー
'		agintError = 99
'		exit function
'	end select
'	k = 0
'	for i=0 to ubound(apstrTempTbl,2)
'		for j=0 to ubound(apstrUriageTbl,2)
'			if cstr(apstrTempTbl(0,i)) = cstr(apstrUriageTbl(0,j)) then
'				redim preserve apstrMenuTbl(4,k)
'				apstrMenuTbl(0,k) = apstrTempTbl(0,i)
'				apstrMenuTbl(1,k) = apstrTempTbl(1,i)
'				apstrMenuTbl(2,k) = apstrTempTbl(2,i)
'				apstrMenuTbl(3,k) = apstrTempTbl(3,i)
'				apstrMenuTbl(4,k) = apstrTempTbl(4,i)
'				k = k + 1
'				exit for
'			end if
'		next
'	next
'	if cint(k) = 0 then
'	'表示データ存在なし
'		call asKekkaHTML(0)
'		exit function
'	end if
	erase apstrUriageTbl
	for xIdx=0 to 6
		'売上日の取得
		agstrUriageDay_Tbl(xIdx) = Dateadd("d",xIdx,agstrUriageDay)
		
		xStr = ""
''	'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
''	for xCount = 0 to 1

		'売上数量の取得
		xStr = xStr & " SELECT H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD,H_ﾒﾆｭｰ予測F.売上数量 FROM H_ﾒﾆｭｰ予測F "

		'■ﾒﾆｭｰ分類別発注を行わないまたはﾒﾆｭｰ分類2が選択された場合
		If apintMenuBunruiHacchuKbn = "0" Or apstrSelMenuBunrui2Cd <> "0" Then
			'■ﾒﾆｭｰ分類選択条件
			'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
			For apintMenuBunruiIndex = 1 To 2
				If (apintMenuBunruiIndex = 1 And apstrSelMenuBunrui1Cd <> "0") Or _
				   (apintMenuBunruiIndex = 2 And apstrSelMenuBunrui2Cd <> "0") Then
					xStr = xStr & " INNER JOIN"
					xStr = xStr &		" (SELECT H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD"
					xStr = xStr &		" , CASE WHEN H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
					xStr = xStr &		" , M_店舗ﾒﾆｭｰ.業態CD"
					xStr = xStr &		 " FROM H_ﾒﾆｭｰ予測F"
					xStr = xStr &		 " LEFT JOIN"
					xStr = xStr &			  " M_店舗ﾒﾆｭｰ"
					xStr = xStr &		   " ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
					xStr = xStr &		  " AND H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
					xStr = xStr &	 " GROUP BY H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
					xStr = xStr &		" ) 業店" & apintMenuBunruiIndex
					xStr = xStr &	 " ON H_ﾒﾆｭｰ予測F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
					xStr = xStr &	" AND H_ﾒﾆｭｰ予測F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
					xStr = xStr &	" and H_ﾒﾆｭｰ予測F.店舗CD = " & aglngTenpoCd
					xStr = xStr & " INNER JOIN"
					xStr = xStr &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
					xStr = xStr &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分,M_ﾒﾆｭｰ分類選択.KeyCD"
					xStr = xStr &		  " FROM  M_ﾒﾆｭｰ分類選択"
					xStr = xStr &		  " INNER JOIN"
					xStr = xStr &				" M_ﾒﾆｭｰ分類"
					xStr = xStr &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
					xStr = xStr &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
					If apintMenuBunruiIndex = 1 Then
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
					Else
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
					End If
					xStr = xStr &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
					xStr = xStr &	   " ON H_ﾒﾆｭｰ予測F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
					xStr = xStr &	  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
					xStr = xStr &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"

''				if xcount = 0 then
				if agstrTenpoMenuFlg = 1 then

					xStr = xStr &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
					xStr = xStr &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
				else
					xStr = xStr &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
				end if
				
				End If
			Next
		End If
		
		xStr = xStr & " WHERE H_ﾒﾆｭｰ予測F.企業CD = " & aglngKigyoCd & " AND H_ﾒﾆｭｰ予測F.店舗CD = " & aglngTenpoCd 
		'部門／科目追加
		xStr = xStr & " AND H_ﾒﾆｭｰ予測F.部門CD = " & aglngBumonCd & " AND H_ﾒﾆｭｰ予測F.科目CD = " & aglngKamokuCd 

		'■ﾒﾆｭｰ分類別発注を行う場合
		If apintMenuBunruiHacchuKbn = "1" Then
			If apstrSelMenuBunrui1Cd <> "0" Then
				xStr = xStr & " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			End If
		End If

		xStr = xStr & " AND H_ﾒﾆｭｰ予測F.売上日 = '" & agstrUriageDay_Tbl(xIdx) & "'"		
	
''		if xcount = 0 then 
''			xstr = xstr & " union"
''		else
			xStr = xStr & " ORDER BY H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD"
''		end if	
''	next	
		
		select case cfMkArraySearchData(xStr,xTemp,apstrUriageTbl,false)
		case SQL_SUCCESS,SQL_DATA_NONE
			'表示配列に移送
			redim preserve agstrHyojiTbl(6,6,ubound(apstrMenuTbl,2))
			for xRow=0 to ubound(apstrMenuTbl,2)
				agstrHyojiTbl(xIdx,0,xRow) = apstrMenuTbl(0,xRow)				'ﾒﾆｭｰCD
				agstrHyojiTbl(xIdx,1,xRow) = apstrMenuTbl(1,xRow)				'ﾒﾆｭｰ名称
				agstrHyojiTbl(xIdx,2,xRow) = 0									'売上数量
				if xTemp <> 0 then
				'売上数量が存在する場合
					for xIdx2=0 to ubound(apstrUriageTbl,2)
						if cstr(apstrMenuTbl(0,xRow)) = cstr(apstrUriageTbl(0,xIdx2)) then
							agstrHyojiTbl(xIdx,2,xRow) = apstrUriageTbl(1,xIdx2)		'売上数量
							exit for
						end if
					next
				end if
				'リードタイムから入力チェックを取得
				if apstrMenuTbl(2,xRow) = "" or Isnull(apstrMenuTbl(2,xRow)) then
					if cstr(agstrHacchuDay) > cstr(agstrUriageDay_Tbl(xIdx)) then
						agstrHyojiTbl(xIdx,3,xRow) = 0						'入力チェック(NO)
					else
						agstrHyojiTbl(xIdx,3,xRow) = 1						'入力チェック(OK)
					end if
				else
					if cstr(dateadd("d",cint(apstrMenuTbl(2,xRow))+1,agstrHacchuDay)) > cstr(agstrUriageDay_Tbl(xIdx)) then
						agstrHyojiTbl(xIdx,3,xRow) = 0						'入力チェック(NO)
					else
						agstrHyojiTbl(xIdx,3,xRow) = 1						'入力チェック(OK)
					end if
				end if
				agstrHyojiTbl(xIdx,4,xRow) = apstrMenuTbl(3,xRow)				'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
				agstrHyojiTbl(xIdx,5,xRow) = apstrMenuTbl(4,xRow)				'ﾒﾆｭｰ部門CD

				agstrHyojiTbl(xIdx,6,xRow) = apstrMenuTbl(5,xRow)				'--- 新旧区分
			next
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	next
	
	afGetData = true
	
End function
%>

<%
function afSaveToWk()
'************************************************************************
'*  関数名　　: function afSaveToWk() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにデータ保存
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 志藤
'*            : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xRow
	
On Error Resume Next
	
	afSaveToWk = False
	
	'ワークテーブルのデータ削除
	xStr = "DELETE FROM WH_ﾒﾆｭｰ別発注入力更新 "
	xStr = xStr & " WHERE SESSIONID = '" & agstrWkID & "'"
	xStr = xStr & "   AND 作成日時 = '" & agstrWkTime & "'"
	objConn.execute xStr
	
	'ワークテーブルにデータ登録
	For xRow = 0 To UBound(agstrHyojiTbl, 3)
		'データ登録
		xStr = "INSERT INTO WH_ﾒﾆｭｰ別発注入力更新(SESSIONID,作成日時,発注日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名,"
		xStr = xStr & "売上日1,売上数量1,入力ﾁｪｯｸ1,売上日2,売上数量2,入力ﾁｪｯｸ2,売上日3,売上数量3,入力ﾁｪｯｸ3,"
		xStr = xStr & "売上日4,売上数量4,入力ﾁｪｯｸ4,売上日5,売上数量5,入力ﾁｪｯｸ5,売上日6,売上数量6,入力ﾁｪｯｸ6,売上日7,売上数量7,入力ﾁｪｯｸ7,"
		xStr = xStr & "新旧区分)"
		xStr = xStr & "VALUES('"
		xStr = xStr & agstrWkID & "','" & agstrWkTime & "','" & agstrHacchuDay & "'"
		If IsNull(agstrHyojiTbl(0,4,xRow)) Then
			xStr = xStr & ",NULL"
		Else
			xStr = xStr & "," & agstrHyojiTbl(0,4,xRow)
		End If
		If IsNull(agstrHyojiTbl(0,5,xRow)) Then
			xStr = xStr & ",NULL"
		Else
			xStr = xStr & "," & agstrHyojiTbl(0,5,xRow)
		End If
		xStr = xStr & ",'" & agstrHyojiTbl(0,0,xRow) & "','" 
		xStr = xStr & agstrHyojiTbl(0,1,xRow) & "','" 
		xStr = xStr & agstrUriageDay_Tbl(0) & "'," & agstrHyojiTbl(0,2,xRow) & "," & agstrHyojiTbl(0,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(1) & "'," & agstrHyojiTbl(1,2,xRow) & "," & agstrHyojiTbl(1,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(2) & "'," & agstrHyojiTbl(2,2,xRow) & "," & agstrHyojiTbl(2,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(3) & "'," & agstrHyojiTbl(3,2,xRow) & "," & agstrHyojiTbl(3,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(4) & "'," & agstrHyojiTbl(4,2,xRow) & "," & agstrHyojiTbl(4,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(5) & "'," & agstrHyojiTbl(5,2,xRow) & "," & agstrHyojiTbl(5,3,xRow) & ",'" 
		xStr = xStr & agstrUriageDay_Tbl(6) & "'," & agstrHyojiTbl(6,2,xRow) & "," & agstrHyojiTbl(6,3,xRow) & ","
		xStr = xStr & agstrHyojiTbl(0,6,xRow) & ")"
		objConn.execute xStr
		'エラーチェック
		If err <> 0 Then
			agintError = 97
			Exit Function
		End If
	Next
	
	'正常終了
	afSaveToWk = True
End Function
%>

<%
function afClearToWk()
'************************************************************************
'*  関数名　　: function afClearToWk() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのクリア
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/06/08 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2005/06/21 Ver 002 計算結果クリア機能バグ修正  by toho大森
'************************************************************************
Dim xRow

	afClearToWk = false
	
	'ワークテーブルのデータクリア：入力可能項目のみ0クリア
	xStr = "UPDATE WH_ﾒﾆｭｰ別発注入力更新 SET "
	xStr = xStr & " 売上数量1 = CASE WHEN 入力ﾁｪｯｸ1=1 THEN 0 ELSE 売上数量1 END,"
	xStr = xStr & " 売上数量2 = CASE WHEN 入力ﾁｪｯｸ2=1 THEN 0 ELSE 売上数量2 END,"
	xStr = xStr & " 売上数量3 = CASE WHEN 入力ﾁｪｯｸ3=1 THEN 0 ELSE 売上数量3 END,"
	xStr = xStr & " 売上数量4 = CASE WHEN 入力ﾁｪｯｸ4=1 THEN 0 ELSE 売上数量4 END,"
	xStr = xStr & " 売上数量5 = CASE WHEN 入力ﾁｪｯｸ5=1 THEN 0 ELSE 売上数量5 END,"
	xStr = xStr & " 売上数量6 = CASE WHEN 入力ﾁｪｯｸ6=1 THEN 0 ELSE 売上数量6 END,"
	xStr = xStr & " 売上数量7 = CASE WHEN 入力ﾁｪｯｸ7=1 THEN 0 ELSE 売上数量7 END"
	xStr = xStr & " WHERE SESSIONID = '" & agstrWkID & "'"
	xStr = xStr & "   AND 作成日時 = '" & agstrWkTime & "'"

	objConn.execute xStr
	'エラーチェック
	if err <> 0 then
		agintError = 97
		exit function
	end if
	
	afClearToWk = true
	
End function
%>

<%
function afDeleteData()
'************************************************************************
'*  関数名　　: function afDeleteData() 
'*  版数　　　: 001
'*  機能概要　: 計算結果データの削除
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/06/23 Ver 001 版数を001とする  by toho大森
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加　by 高木
'************************************************************************
Dim xRow
Dim xTable
Dim xSyoriCount

	afDeleteData = false

	'計算結果データ削除
	for xRow =1 to 3
		xStr = " DELETE"
		select case xRow
		case 1:	xTable = " H_ﾒﾆｭｰ予測F"
		case 2:	xTable = " H_ﾒﾆｭｰ予測計算F"
		case 3:	xTable = " H_ﾒﾆｭｰ予測訂正F "
		end select
		xStr = xStr & xTable		
		
		if xRow < 3 then		
			'■ﾒﾆｭｰ分類別発注を行わないまたはﾒﾆｭｰ分類2が選択された場合
			If apintMenuBunruiHacchuKbn = "0" Or apstrSelMenuBunrui2Cd <> "0" Then
				'■ﾒﾆｭｰ分類選択条件
				
				xSyoriCount = 0
				
				'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
				For apintMenuBunruiIndex = 1 To 2
					If (apintMenuBunruiIndex = 1 And apstrSelMenuBunrui1Cd <> "0") Or _
					   (apintMenuBunruiIndex = 2 And apstrSelMenuBunrui2Cd <> "0") Then

						if xSyoriCount = 0 then
							xStr = xStr & " from" & xTable
						end if
						xStr = xStr & " INNER JOIN"
						xStr = xStr &		" (SELECT " & xTable & ".企業CD, " & xTable & ".店舗CD"
						xStr = xStr &		" , CASE WHEN " & xTable & ".店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
						xStr = xStr &		" , M_店舗ﾒﾆｭｰ.業態CD"
						xStr = xStr &		 " FROM " & xTable & ""
						xStr = xStr &		 " LEFT JOIN"
						xStr = xStr &			  " M_店舗ﾒﾆｭｰ"
						xStr = xStr &		   " ON " & xTable & ".企業CD = M_店舗ﾒﾆｭｰ.企業CD"
						xStr = xStr &		  " AND " & xTable & ".店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
						xStr = xStr &	 " GROUP BY " & xTable & ".企業CD, " & xTable & ".店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
						xStr = xStr &		" ) 業店" & apintMenuBunruiIndex
						xStr = xStr &	 " ON " & xTable & ".企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
						xStr = xStr &	" AND " & xTable & ".店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
						xStr = xStr &	" and " & xTable & ".店舗CD = " & aglngTenpoCd
						xStr = xStr & " INNER JOIN"
						xStr = xStr &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
						xStr = xStr &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分,M_ﾒﾆｭｰ分類選択.KeyCD"
						xStr = xStr &		  " FROM  M_ﾒﾆｭｰ分類選択"
						xStr = xStr &		  " INNER JOIN"
						xStr = xStr &				" M_ﾒﾆｭｰ分類"
						xStr = xStr &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
						xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
						xStr = xStr &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
						If apintMenuBunruiIndex = 1 Then
							xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
							xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
						Else
							xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
							xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
						End If
						xStr = xStr &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
						xStr = xStr &	   " ON " & xTable & ".企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
						xStr = xStr &	  " AND " & xTable & ".ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
						xStr = xStr &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
						if agstrTenpoMenuFlg = 1 then	'--- 店舗
							xStr = xStr &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
							xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
							xStr = xStr &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
							xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
						else							'--- 業態
							xStr = xStr &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
						end if
						
						xSyoriCount = xSyoriCount + 1
					End If
				Next
			End If
		end if
		
		xStr = xStr & " WHERE " & xTable & ".企業CD = " & aglngKigyoCd
		xStr = xStr & "   AND " & xTable & ".店舗CD = " & aglngTenpoCd
		xStr = xStr & "   AND " & xTable & ".部門CD = " & aglngBumonCd
		xStr = xStr & "   AND " & xTable & ".科目CD = " & aglngKamokuCd
		if xRow < 3 then
			'■ﾒﾆｭｰ分類別発注を行う場合
			If apintMenuBunruiHacchuKbn = "1" Then
				xStr = xStr & " AND " & xTable & ".ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			End If
		end if

''		select case xRow
''		case 1,3
''			xStr = xStr & "   AND 売上日 BETWEEN " & agstrUriageDay
''			xStr = xStr & "                  AND " & dateadd("d",6,agstrUriageDay)
''		case 2
''			xStr = xStr & "   AND 納品日 BETWEEN " & agstrUriageDay
''			xStr = xStr & "                  AND " & dateadd("d",6,agstrUriageDay)
''		end select

		objConn.execute xStr
		'エラーチェック
		if err <> 0 then
			agintError = 99
			exit function
		end if
	next
	
	afDeleteData = true
	
End function
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 志藤
'*            : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintKensu				'更新データ数
Dim apstrHacchuRyo			'発注量
Dim apstrUriageRyoTbl(7)	'売上数量保持配列
Dim xRow
Dim xCol

	afWkKoushin = false
	
	apintKensu = Request("hidKensu")		'更新データ数
	
'	if cfConnectDatabase = false then	'DB接続
'		agintError = 99
'		exit function
'	end if
	'on error resume next
	'トランザクション開始
	objConn.BeginTrans
	for xRow=0 to cint(apintKensu) - 1
		for xCol=1 to 7
			if Request("txt" & xCol & "UriageSuryo" & xRow) = "" then
				apstrUriageRyoTbl(xCol) = 0
			else
				apstrUriageRyoTbl(xCol) = Request("txt" & xCol & "UriageSuryo" & xRow)
			end if
		next
		xStr = "UPDATE WH_ﾒﾆｭｰ別発注入力更新 SET 売上数量1 = " & apstrUriageRyoTbl(1) & " "
		xStr = xStr & ",売上数量2 = " & apstrUriageRyoTbl(2) & " "
		xStr = xStr & ",売上数量3 = " & apstrUriageRyoTbl(3) & " "
		xStr = xStr & ",売上数量4 = " & apstrUriageRyoTbl(4) & " "
		xStr = xStr & ",売上数量5 = " & apstrUriageRyoTbl(5) & " "
		xStr = xStr & ",売上数量6 = " & apstrUriageRyoTbl(6) & " "
		xStr = xStr & ",売上数量7 = " & apstrUriageRyoTbl(7) & " "
		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
		xStr = xStr & "AND 発注日 = '" & agstrHacchuDay & "' "
		xStr = xStr & "AND ﾒﾆｭｰCD = '" & Request("hidMenuCd" & xRow) & "'"
		objConn.execute xStr
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
'			call cfCloseDatabase	'DB接続解除
			agintError = 97
			exit function
		end if
	next
	objConn.CommitTrans
'	call cfCloseDatabase		'DB接続解除
	
	afWkKoushin = true
	
End function
%>

<%
function afGetHyojiDataTbl()
'************************************************************************
'*  関数名　　: function afGetHyojiDataTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetHyojiDataTbl = false
	
	erase agstrHyojiTbl			'表示配列クリア
	'ワークテーブルからデータ取得
	xStr = "SELECT 0,0,0,発注日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名,売上日1,売上数量1,入力ﾁｪｯｸ1,"
	xStr = xStr & "売上日2,売上数量2,入力ﾁｪｯｸ2,売上日3,売上数量3,入力ﾁｪｯｸ3,売上日4,売上数量4,入力ﾁｪｯｸ4,"
	xStr = xStr & "売上日5,売上数量5,入力ﾁｪｯｸ5,売上日6,売上数量6,入力ﾁｪｯｸ6,売上日7,売上数量7,入力ﾁｪｯｸ7 "
	xStr = xStr & "FROM WH_ﾒﾆｭｰ別発注入力更新 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
	xStr = xStr & "AND 発注日 = '" & agstrHacchuDay & "' "
	xStr = xStr & "ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD"
	agstrHyojiResult = cfMkSearchTbl(xStr,agintPageHoukou,agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrHyojiTbl,false)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'表示データ無し
		call asKekkaHTML(0)
		exit function
	case SQL_NG
	'エラー
		agintError = 97
		exit function
	end select
	
	afGetHyojiDataTbl = true
	
End function
%>

<%
function afMenuYosokuKoushin()
'************************************************************************
'*  関数名　　: function afMenuYosokuKoushin() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ予測Fにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'*            : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xRow
Dim xCol
Dim xTable
Dim xMenuBunruiCd
Dim xSyoriCount

On Error Resume Next

	afMenuYosokuKoushin = false

	apintKeisanFlg = 0

	'--- 店舗ﾒﾆｭｰかﾒﾆｭｰかの判断
	If agstrTenpoMenuFlg = 1 Then
		xTable = "M_店舗ﾒﾆｭｰ"
	Else
		xTable = "M_ﾒﾆｭｰ"
	End If
		
	'ワークテーブルデータを更新データ配列に移送
	xStr = "SELECT WH_ﾒﾆｭｰ別発注入力更新.ﾒﾆｭｰCD, WH_ﾒﾆｭｰ別発注入力更新.売上日1, WH_ﾒﾆｭｰ別発注入力更新.売上数量1, "
	xStr = xStr & "WH_ﾒﾆｭｰ別発注入力更新.売上日2, WH_ﾒﾆｭｰ別発注入力更新.売上数量2, WH_ﾒﾆｭｰ別発注入力更新.売上日3, "
	xStr = xStr & "WH_ﾒﾆｭｰ別発注入力更新.売上数量3, WH_ﾒﾆｭｰ別発注入力更新.売上日4, WH_ﾒﾆｭｰ別発注入力更新.売上数量4, "
	xStr = xStr & "WH_ﾒﾆｭｰ別発注入力更新.売上日5, WH_ﾒﾆｭｰ別発注入力更新.売上数量5, WH_ﾒﾆｭｰ別発注入力更新.売上日6, "
	xStr = xStr & "WH_ﾒﾆｭｰ別発注入力更新.売上数量6, WH_ﾒﾆｭｰ別発注入力更新.売上日7, WH_ﾒﾆｭｰ別発注入力更新.売上数量7,"
	xStr = xStr & xTable & ".発注ﾘｰﾄﾞﾀｲﾑ, WH_ﾒﾆｭｰ別発注入力更新.新旧区分 "
	
	xStr = xStr & "FROM M_店舗 INNER JOIN (WH_ﾒﾆｭｰ別発注入力更新 INNER JOIN " & xTable & " ON WH_ﾒﾆｭｰ別発注入力更新.ﾒﾆｭｰCD = " & xTable & ".ﾒﾆｭｰCD) "
	xStr = xStr & "ON (M_店舗.業態CD = " & xTable & ".業態CD) AND (M_店舗.企業CD = " & xTable & ".企業CD) "
	If agstrTenpoMenuFlg = 1 Then
		xStr = xStr & "AND (M_店舗.店舗CD = " & xTable & ".店舗CD) "
	End If
	
	xStr = xStr & "WHERE WH_ﾒﾆｭｰ別発注入力更新.SESSIONID = '" & agstrWkID & "' AND WH_ﾒﾆｭｰ別発注入力更新.作成日時 = '" & agstrWkTime & "' "
	xStr = xStr & "AND M_店舗.店舗CD = " & aglngTenpoCd & " AND WH_ﾒﾆｭｰ別発注入力更新.発注日 = '" & agstrHacchuDay & "' "
	xStr = xStr & "AND M_店舗.企業CD = " & aglngKigyoCd & " "
		
	xStr = xStr & "ORDER BY WH_ﾒﾆｭｰ別発注入力更新.ﾒﾆｭｰCD"
	
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,false)
	case SQL_DATA_NONE
		agintError = 98
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	agstrKoushinTime = cfSetDatetime()
	
	'ﾒﾆｭｰ予測Fから不必要なデータを削除
	xStr = " DELETE FROM H_ﾒﾆｭｰ予測F "
	xSyoriCount = 0

	'■ﾒﾆｭｰ分類別発注を行わないまたはﾒﾆｭｰ分類2が選択された場合
	If apintMenuBunruiHacchuKbn = "0" Or apstrSelMenuBunrui2Cd <> "0" Then
		'■ﾒﾆｭｰ分類選択条件
		'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
		For apintMenuBunruiIndex = 1 To 2
			If (apintMenuBunruiIndex = 1 And apstrSelMenuBunrui1Cd <> "0") Or _
			   (apintMenuBunruiIndex = 2 And apstrSelMenuBunrui2Cd <> "0") Then
				
				if xSyoriCount = 0 then
					xStr = xStr & " from H_ﾒﾆｭｰ予測F"
				end if
				xStr = xStr & " INNER JOIN"
				xStr = xStr &		" (SELECT H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD"
				xStr = xStr &		" , CASE WHEN H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
				xStr = xStr &		" , M_店舗ﾒﾆｭｰ.業態CD"
				xStr = xStr &		 " FROM H_ﾒﾆｭｰ予測F"
				xStr = xStr &		 " LEFT JOIN"
				xStr = xStr &			  " M_店舗ﾒﾆｭｰ"
				xStr = xStr &		   " ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
				xStr = xStr &		  " AND H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
				xStr = xStr &	 " GROUP BY H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
				xStr = xStr &		" ) 業店" & apintMenuBunruiIndex
				xStr = xStr &	 " ON H_ﾒﾆｭｰ予測F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
				xStr = xStr &	" AND H_ﾒﾆｭｰ予測F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
				xStr = xStr &	" and H_ﾒﾆｭｰ予測F.店舗CD = " & aglngTenpoCd
				xStr = xStr & " INNER JOIN"
				xStr = xStr &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
				xStr = xStr &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分,M_ﾒﾆｭｰ分類選択.KeyCD"
				xStr = xStr &		  " FROM  M_ﾒﾆｭｰ分類選択"
				xStr = xStr &		  " INNER JOIN"
				xStr = xStr &				" M_ﾒﾆｭｰ分類"
				xStr = xStr &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
				xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
				xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
				xStr = xStr &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
				If apintMenuBunruiIndex = 1 Then
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
				Else
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
				End If
				xStr = xStr &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
				xStr = xStr &	   " ON H_ﾒﾆｭｰ予測F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
				xStr = xStr &	  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
				xStr = xStr &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
				if agstrTenpoMenuFlg = 1 then	'--- 店舗
					xStr = xStr &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
					xStr = xStr &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
				else							'--- 業態
					xStr = xStr &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
				end if
				
				xSyoriCount = xSyoriCount + 1
			End If
		Next
	End If

	xStr = xStr & " WHERE H_ﾒﾆｭｰ予測F.企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND H_ﾒﾆｭｰ予測F.店舗CD=" & aglngTenpoCd 
	xStr = xStr & "   AND H_ﾒﾆｭｰ予測F.売上日>='" & agstrUriageDay & "'"
	xStr = xStr & "   AND H_ﾒﾆｭｰ予測F.売上日<='" & DateAdd("d",6,agstrUriageDay) & "'"
	xStr = xStr & "   AND H_ﾒﾆｭｰ予測F.部門CD = " & aglngBumonCd 
	xStr = xStr & "   AND H_ﾒﾆｭｰ予測F.科目CD = " & aglngKamokuCd
	'■ﾒﾆｭｰ分類別発注を行う/行わない場合
	If apintMenuBunruiHacchuKbn = "1" Then
	'--- 行う
		xStr = xStr & " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
		xMenuBunruiCd = apstrSelMenuBunrui1Cd
	else
	'--- 行わない
		xMenuBunruiCd = "0"
	End If
		
	objConn.execute xStr
	
	for xRow=0 to ubound(agstrHyojiTbl,2)
		'登録
		for xCol=1 to 13 step 2
			if cstr(agstrHyojiTbl(xCol+1,xRow)) <> "0" then
				'部門／科目追加
				xStr = "INSERT INTO H_ﾒﾆｭｰ予測F(企業CD,店舗CD,部門CD,科目CD,売上日,ﾒﾆｭｰCD,納品日,売上数量,計算数量,ﾒﾆｭｰ分類CD,ﾕｰｻﾞID,更新日付) "
				xStr = xStr & "VALUES(" & aglngKigyoCd & "," & aglngTenpoCd & "," & aglngBumonCd & "," & aglngKamokuCd & ",'"
				xStr = xStr & agstrHyojiTbl(xCol,xRow) & "','" & agstrHyojiTbl(0,xRow) & "','"
				xStr = xStr & dateadd("d",-cint(agstrHyojiTbl(15,xRow)),agstrHyojiTbl(xCol,xRow)) & "'," & agstrHyojiTbl(xCol+1,xRow) & ","
				xStr = xStr & agstrHyojiTbl(xCol+1,xRow) & ", " & xMenuBunruiCd & ",'" & aglngUserCd & "','" & agstrKoushinTime & "')"
				objConn.execute xStr
				'エラーチェック
				if err <> 0 then
					agintError = 99
					exit function
				end if
				apintKeisanFlg = 1
			end if
		next
	next
	
	afMenuYosokuKoushin = true
	
End function
%>

<%
function afGetShiire
'************************************************************************
'*  関数名　　: afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 締め時間取得(仕入先)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2010/05/25 Rev 10.5.25 当日納品がある場合の不具合対応 by M.Iiduka
'************************************************************************
Dim xTemp		'Temp
Dim xChikuCd	'地区CD
Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
Dim xShime		'締時間
Dim xSpHacchuDay

Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ

Dim xAryCol

	select case cfGetShiireHaisoInfo(aglngKigyoCd,aglngTenpoCd,xTmpHaiso,"","","","")
	case SQL_SUCCESS
		erase apstrHyojiTbl
		xRow=-1
		xAryCol=DateDiff("d",agstrHacchuDay,agstrUriageDay)+6
		for xIdx=0 to ubound(xTmpHaiso,2)
			if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0	'当日納品区分
				
			xRow=cfArrayCount(apstrHyojiTbl,2)
			redim preserve apstrHyojiTbl(xAryCol+3,xRow)
				
			apstrHyojiTbl(0,xRow) = xTmpHaiso(0,xIdx)					'仕入先CD
			apstrHyojiTbl(1,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
			apstrHyojiTbl(2,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分

			for xColIdx=xAryCol+3 to 3 step -1
				'納品日に対する発注日の設定
				call afSetHachuPtn(xTmpHaiso(3,xIdx),xTmpHaiso,3,xIdx,xColIdx-3,apstrHyojiTbl(xColIdx,xRow))
			next
				
			for xColIdx=xAryCol+3 to 3 step -1
				xSpHacchuDay=cfGetShiireSpecial(aglngKigyoCd,aglngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx-3,agstrHacchuDay),"yyyy/mm/dd"),xTmpHaiso(2,xIdx),xTmpHaiso(3,xIdx))
				select case xSpHacchuDay
				case ""
				'特殊設定無し
					if apstrHyojiTbl(xColIdx,xRow)<>"" then
						apstrHyojiTbl(xColIdx,xRow) = "o"
					end if
				case false
				'異常時
					agintError = 99
					exit function
				case else
				'特殊設定有り
					if xSpHacchuDay="0000/00/00" then
						apstrHyojiTbl(xColIdx,xRow) = ""
					else
						apstrHyojiTbl(xColIdx,xRow) = "o"
					end if
				end select
				if cstr(xTmpHaiso(3,xIdx))="1" and apstrHyojiTbl(xColIdx,xRow) = "o" then
					'発注締時間取得
					if Not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xTmpHaiso(0,xIdx),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx-3,agstrHacchuDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),apstrHyojiTbl(xColIdx,xRow))) then
						agintError = 99
						exit function
					else
						if CStr(apstrHyojiTbl(xColIdx,xRow)) <> "" then
							apstrHyojiTbl(xColIdx,xRow) = "o"
						end if
					end if
				end if
			next
		next
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
			
	afGetShiire=true
	
end function
%>

<%
function afGetHaisou
'************************************************************************
'*  関数名　　: afGetHaisou() 
'*  版数　　　: 001
'*  機能概要　: 締め時間取得(配送部門)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/07/05 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2010/05/25 Rev 10.5.25 当日納品がある場合の不具合対応 by M.Iiduka
'************************************************************************
Dim xTemp		'Temp
Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
Dim xShime		'締時間
Dim xSpHacchuDay

Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ

Dim xAryCol

	select case cfGetCenterHaisoInfo(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xTmpHaiso,"","","")
	case SQL_SUCCESS
		erase apstrHyojiTbl2
		xRow=-1
		xAryCol=DateDiff("d",agstrHacchuDay,agstrUriageDay)+6
		for xIdx=0 to ubound(xTmpHaiso,2)
			if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0	'当日納品区分
				
			xRow=cfArrayCount(apstrHyojiTbl2,2)
			redim preserve apstrHyojiTbl2(xAryCol+3,xRow)
				
			apstrHyojiTbl2(0,xRow) = xTmpHaiso(0,xIdx)					'店舗(配送部門)CD
			apstrHyojiTbl2(1,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
			apstrHyojiTbl2(2,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分

			for xColIdx=xAryCol+3 to 3 step -1
				'納品日に対する発注日の設定
				call afSetHachuPtn(xTmpHaiso(3,xIdx),xTmpHaiso,3,xIdx,xColIdx-3,apstrHyojiTbl2(xColIdx,xRow))
			next
				
			for xColIdx=xAryCol+3 to 3 step -1
				xSpHacchuDay=cfGetHaisoSpecial(aglngKigyoCd,aglngTenpoCd,xTmpHaiso(0,xIdx),aglngChikuCd,Format(Dateadd("d",xColIdx-3,agstrHacchuDay),"yyyy/mm/dd"),xTmpHaiso(2,xIdx))
				select case xSpHacchuDay
				case ""
				'特殊設定無し
					if apstrHyojiTbl2(xColIdx,xRow)<>"" then
						apstrHyojiTbl2(xColIdx,xRow) = "o"
					end if
				case false
				'異常時
					agintError = 99
					exit function
				case else
				'特殊設定有り
					if xSpHacchuDay="0000/00/00" then
						apstrHyojiTbl2(xColIdx,xRow) = ""
					else
						apstrHyojiTbl2(xColIdx,xRow) = "o"
					end if
				end select
				if cstr(xTmpHaiso(3,xIdx))="1" and apstrHyojiTbl2(xColIdx,xRow) = "o" then
					'発注締時間取得
					if Not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xTmpHaiso(0,xIdx),Format(Dateadd("d",xColIdx-3,agstrHacchuDay),"yyyy/mm/dd"),xTmpHaiso(3,xIdx),xTmpHaiso(2,xIdx),apstrHyojiTbl2(xColIdx,xRow))) then
						agintError = 99
						exit function
					else
						if CStr(apstrHyojiTbl2(xColIdx,xRow)) <> "" then
							apstrHyojiTbl2(xColIdx,xRow) = "o"
						end if
					end if
				end if
			next
		next
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
			
	afGetHaisou=true
	
end function
%>

<%
Sub afSetHachuPtn(pKbn,pHaiso,pIdx,pRow,pSpanDay,pHacchuDay)
'************************************************************************
'*  関数名　　: afSetHachuPtn() 
'*  版数　　　: 001
'*  機能概要　: 納品日に対する発注日取得
'*  引数　　　: pKbn 納品区分, pHaiso 配送ﾊﾟﾀｰﾝﾏｽﾀ, pIdx 配送情報格納列
'*  引数　　　: pRow 配送情報格納行, pSpanDay 基点日からの日数
'*  戻り値　　: pHacchuDay 発注日
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xNYobi	'納品日曜日区分
Dim xSpan	'納品日-発注日間の日数

	xNYobi=WeekDay(agstrHacchuDay)+pSpanDay
	Do until xNYobi<=7
		xNYobi=xNYobi-7
	loop
	if IsNull(pHaiso(xNYobi+3,pRow)) then
	'配送ﾊﾟﾀｰﾝ未設定時(基本ﾊﾟﾀｰﾝ)
		pHaiso(xNYobi+pIdx,pRow)=xNYobi-1
		if pHaiso(xNYobi+pIdx,pRow)=0 then
			pHaiso(xNYobi+pIdx,pRow)=7
		end if
	end if
	if cint(pHaiso(xNYobi+pIdx,pRow))=0 then
	'納品日でない
		pHacchuDay=""
	else
		if cint(pKbn)=1 then
		'当日発注
			xSpan=0
		else
			if cint(pHaiso(xNYobi+pIdx,pRow))>=xNYobi then
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))+7
			else
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))
			end if
		end if
		pHacchuDay=Format(DateAdd("d",-xSpan,DateAdd("d",pSpanDay,agstrHacchuDay)),"yyyy/mm/dd")
	end if

end sub
%>

<%
function afMenuYosokuKeisanKoushin()
'************************************************************************
'*  関数名　　: function afMenuYosokuKeisanKoushin() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ予測計算Fにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'*            : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
dim apstrMenuTbl()		'レシピ展開用ﾒﾆｭｰ配列
dim apstrTempTbl()		'Temp配列
dim apstrData()			'更新データ配列
dim apintDataSu			'更新データ数
dim apstrNouhinbi

Dim xMenuBunruiCd
Dim xSyoriCount
Dim xData

On Error Resume Next

	afMenuYosokuKeisanKoushin = false
	
	apintDataSu = 0			'更新データ数
	
	'売上日別にレシピ展開
	for j=0 to ubound(agstrHyojiTbl,2)
		for i=2 to 14 step 2
			'発注数量が0のデータは処理しない
			if cstr(agstrHyojiTbl(i,j)) <> "0" then
				'レシピ展開用ﾒﾆｭｰ配列を作成
				erase apstrTempTbl
				redim apstrMenuTbl(5,0)
				apstrMenuTbl(0,0) = agstrHyojiTbl(0,j)		'ﾒﾆｭｰCD
				apstrMenuTbl(1,0) = agstrHyojiTbl(i,j)		'数量
				apstrMenuTbl(2,0) = 0						'ﾒﾆｭｰ区分(0:ﾒﾆｭｰ 1:半製品)

				apstrMenuTbl(3,0) = agstrHyojiTbl(16,j)		'--- 新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
				apstrMenuTbl(4,0) = aglngGyoutaiCd			'--- 業態ｺｰﾄﾞ
				apstrMenuTbl(5,0) = aglngTenpoCd			'--- 店舗ｺｰﾄﾞ
				
				'レシピ計算関数
''				if cfRecipe(aglngKigyoCd,aglngTenpoCd,apstrMenuTbl,apstrTempTbl)=false then
				if cfExpandMenu2(aglngKigyoCd,apstrMenuTbl,apstrTempTbl) = false then

					agintError = 95
					exit function
				end if
			
				'更新データ配列を作成
				for k=0 to ubound(apstrTempTbl,2)
					'正確な納品日を取得----2001/03/21 変更 by 志藤
					apstrNouhinbi = Format(dateadd("d",-cint(agstrHyojiTbl(15,j)),agstrHyojiTbl(i-1,j)),"yyyy/mm/dd")
					if afGetNouhinbi(apstrTempTbl(0,k),apstrNouhinbi) = false then
						exit function
					end if
					if cstr(apstrNouhinbi) <> "" or apstrTempTbl(9,k)="0" then
						redim preserve apstrData(7,apintDataSu)
						apstrData(0,apintDataSu) = apstrMenuTbl(0,0)		'ﾒﾆｭｰCD
						apstrData(1,apintDataSu) = agstrHyojiTbl(i-1,j)		'売上日
						apstrData(2,apintDataSu) = apstrNouhinbi			'納品日
						apstrData(3,apintDataSu) = apstrTempTbl(0,k)		'企業食材CD
						apstrData(4,apintDataSu) = apstrTempTbl(2,k)		'使用数量
						apstrData(5,apintDataSu) = apstrTempTbl(8,k)		'半製品CD
						apstrData(6,apintDataSu) = apstrTempTbl(9,k)		'発注区分
						apstrData(7,apintDataSu) = apstrTempTbl(10,k)		'発注制御区分
						apintDataSu = apintDataSu + 1
					end if
				next
			end if
		next
	next
	
	'対象食材全ての発注日がすでにすぎている場合の処理
	if apintDataSu = 0 then
		agintError = 92
		exit function
	end if
	
	'ﾒﾆｭｰ予測計算Fから不必要なデータを削除
	xStr = " DELETE FROM H_ﾒﾆｭｰ予測計算F "
	xSyoriCount = 0

	'■ﾒﾆｭｰ分類別発注を行わないまたはﾒﾆｭｰ分類2が選択された場合
	If apintMenuBunruiHacchuKbn = "0" Or apstrSelMenuBunrui2Cd <> "0" Then
		'■ﾒﾆｭｰ分類選択条件
		'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
		For apintMenuBunruiIndex = 1 To 2
			If (apintMenuBunruiIndex = 1 And apstrSelMenuBunrui1Cd <> "0") Or _
			   (apintMenuBunruiIndex = 2 And apstrSelMenuBunrui2Cd <> "0") Then
				
				if xSyoriCount = 0 then
					xStr = xStr & " from H_ﾒﾆｭｰ予測計算F"
				end if
				xStr = xStr & " INNER JOIN"
				xStr = xStr &		" (SELECT H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD"
				xStr = xStr &		" , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
				xStr = xStr &		" , M_店舗ﾒﾆｭｰ.業態CD"
				xStr = xStr &		 " FROM H_ﾒﾆｭｰ予測計算F"
				xStr = xStr &		 " LEFT JOIN"
				xStr = xStr &			  " M_店舗ﾒﾆｭｰ"
				xStr = xStr &		   " ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
				xStr = xStr &		  " AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
				xStr = xStr &	 " GROUP BY H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
				xStr = xStr &		" ) 業店" & apintMenuBunruiIndex
				xStr = xStr &	 " ON H_ﾒﾆｭｰ予測計算F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
				xStr = xStr &	" AND H_ﾒﾆｭｰ予測計算F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
				xStr = xStr &	" and H_ﾒﾆｭｰ予測計算F.店舗CD = " & aglngTenpoCd
				xStr = xStr & " INNER JOIN"
				xStr = xStr &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
				xStr = xStr &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分,M_ﾒﾆｭｰ分類選択.KeyCD"
				xStr = xStr &		  " FROM  M_ﾒﾆｭｰ分類選択"
				xStr = xStr &		  " INNER JOIN"
				xStr = xStr &				" M_ﾒﾆｭｰ分類"
				xStr = xStr &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
				xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
				xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
				xStr = xStr &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aglngKigyoCd
				If apintMenuBunruiIndex = 1 Then
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
				Else
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
					xStr = xStr &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
				End If
				xStr = xStr &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
				xStr = xStr &	   " ON H_ﾒﾆｭｰ予測計算F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
				xStr = xStr &	  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
				xStr = xStr &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
				if agstrTenpoMenuFlg = 1 then	'--- 店舗
					xStr = xStr &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
					xStr = xStr &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
					xStr = xStr &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
				else							'--- 業態
					xStr = xStr &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
				end if
				
				xSyoriCount = xSyoriCount + 1
			End If
		Next
	End If
	
	xStr = xStr & " WHERE H_ﾒﾆｭｰ予測計算F.企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND H_ﾒﾆｭｰ予測計算F.店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND H_ﾒﾆｭｰ予測計算F.売上日 >= '" & agstrMinDay & "'"
	xStr = xStr & " AND H_ﾒﾆｭｰ予測計算F.部門CD = " & aglngBumonCd 
	xStr = xStr & " AND H_ﾒﾆｭｰ予測計算F.科目CD = " & aglngKamokuCd 
	'■ﾒﾆｭｰ分類別発注を行う／行わない
	If apintMenuBunruiHacchuKbn = "1" Then
	'--- 行う
		xStr = xStr & " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
		xMenuBunruiCd = apstrSelMenuBunrui1Cd
	else
		xMenuBunruiCd = "0"
	End If
	
	objConn.execute(xStr)	
	if err <> 0 then
		agintError = 99
		exit function
	end if
	
	for i=0 to ubound(apstrData,2)
		'使用数量規定チェック
		if ccur(apstrData(4,i)) > 9999999.999 then
			agintError = 94
			exit function
		end if
		
		'--- データ存在チェック
		
		xStr = ""
		xStr = xStr & " select 企業食材CD"''企業CD,店舗CD,部門CD,科目CD,売上日,ﾒﾆｭｰCD"
''		xStr = xStr &		" ,企業食材CD,納品日,使用数量,半製品CD,発注区分"
''		xStr = xStr &		" ,発注制御区分,ﾒﾆｭｰ分類CD,ﾕｰｻﾞID,更新日付"
		xStr = xStr &   " from H_ﾒﾆｭｰ予測計算F"
		xStr = xStr &  " where 企業CD = " & aglngKigyoCd
		xStr = xStr &	 " and 店舗CD = " & aglngTenpoCd
		xStr = xStr &	 " and 部門CD = " & aglngBumonCd
		xStr = xStr &	 " and 科目CD = " & aglngKamokuCd
		xStr = xStr &	 " and 売上日 = '" & apstrData(1,i) & "'"
		xStr = xStr &	 " and ﾒﾆｭｰCD = '" & apstrData(0,i) & "'"
		xStr = xStr &	 " and 企業食材CD = '" & apstrData(3,i) & "'"
		xStr = xStr &	 " and 半製品CD = '" & apstrData(5,i) & "'"
		xStr = xStr &	 " and 発注制御区分 = " & apstrData(7,i)
		xStr = xStr &	 " and ﾒﾆｭｰ分類CD = " & xMenuBunruiCd
		
		select case cfGetSearchData(xStr,xData,false)
			Case SQL_SUCCESS	'--- Update
				xStr = ""
				xStr = xStr &  "update H_ﾒﾆｭｰ予測計算F set"
				xStr = xStr &   " 使用数量 = [使用数量] + " & apstrData(4,i)
				xStr = xStr &  " where 企業CD = " & aglngKigyoCd
				xStr = xStr &	 " and 店舗CD = " & aglngTenpoCd
				xStr = xStr &	 " and 部門CD = " & aglngBumonCd
				xStr = xStr &	 " and 科目CD = " & aglngKamokuCd
				xStr = xStr &	 " and 売上日 = '" & apstrData(1,i) & "'"
				xStr = xStr &	 " and ﾒﾆｭｰCD = '" & apstrData(0,i) & "'"
				xStr = xStr &	 " and 企業食材CD = '" & apstrData(3,i) & "'"
				xStr = xStr &	 " and 半製品CD = '" & apstrData(5,i) & "'"
				xStr = xStr &	 " and 発注制御区分 = " & apstrData(7,i)
				xStr = xStr &	 " and ﾒﾆｭｰ分類CD = " & xMenuBunruiCd
				
			case SQL_DATA_NONE	'--- Insert
				'部門／科目追加
				xStr = "INSERT INTO H_ﾒﾆｭｰ予測計算F(企業CD,店舗CD,部門CD,科目CD,売上日,ﾒﾆｭｰCD,企業食材CD,納品日,使用数量,半製品CD,発注区分,発注制御区分,ﾒﾆｭｰ分類CD,ﾕｰｻﾞID,更新日付) "
				xStr = xStr & "VALUES(" & aglngKigyoCd & "," & aglngTenpoCd & "," & aglngBumonCd & "," & aglngKamokuCd & ",'"
				xStr = xStr & apstrData(1,i) & "','" & apstrData(0,i) & "','"
				xStr = xStr & apstrData(3,i) & "','" & apstrData(2,i) & "'," & apstrData(4,i) & ",'"
				xStr = xStr & apstrData(5,i) & "'," & apstrData(6,i) & "," & apstrData(7,i) & ", " & xMenuBunruiCd & ", '"
				xStr = xStr & aglngUserCd & "','" & agstrKoushinTime & "')"
			case SQL_NG			'--- エラー
				agintError = 99
				exit function
		end select
		
		
		objConn.execute xStr,spintRecCont
		'エラーチェック
		if err <> 0 then
	'		call csInsLog(1,xStr,0,err.number,err.description,false)
			agintError = 99
			exit function
		end if
'		call csInsLog(1,xStr,spintRecCont,err.number,err.description,false)
	next
	afMenuYosokuKeisanKoushin = true
End function
%>

<%
Public Function cfExpandMenu2(ByVal apstrKigyoCd, ByRef apstrMenuTbl(), ByRef apstrRecBuf()) 
'*************************************************************************************
'*  関数名　　: function cfExpandMenu2()
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟを参照し、指定されたﾒﾆｭｰの構成原材料を抽出する
'*  引数　　　: apstrKigyoCd           企業コード
'*  　　　　　: apstrMenuTbl           ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品)
'*			  :									,新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD)
'*  　　　　　: apstrRecBuf() (OUT)    抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                             (0,n) :原材料コード
'*                                             (1,n) :使用量
'*                                             (2,n) :使用量（廃棄率込み）
'*                                             (3,n) :調理倍率
'*                                             (4,n) :基本食材コード
'*                                             (5,n) :業者食材コード
'*                                             (6,n) :業者コード
'*                                             (7,n) :調理単位区分
'*                                             (8,n) :半製品CD
'*                                             (9,n) :発注区分
'*                                            (10,n) :発注制御区分
'*                                             ※使用量は少数第４位を切上
'*  戻り値　　: True 成功, False 失敗
'*  更新履歴　: 2011/05/05 Rev 11.5.5 版数を001とする by 高木
'*************************************************************************************
    Dim apIdx 
    Dim apCnt
    Dim apbSuccess 
    Dim apintRecipeCnt 
    Dim apintKensu 
    Dim apstrWkTbl() 
    Dim apbFindFlg 
    
''    Dim xSiyouryou		'--- 計算使用量(= 使用量 * 調理倍率)
''    Dim xSiyouryou_komi	'--- 計算使用量(= 使用量(廃棄率込み) * 調理倍率)
''    Dim xBairitsu		'--- 調理倍率

    cfExpandMenu2 = False
    apbSuccess = False
    apintRecipeCnt = 0

    For apIdx = 0 To UBound(apstrMenuTbl, 2)
        ' 引数:企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 数量, ﾒﾆｭｰ区分, 新旧区分, 発注制御区分, ﾚｼﾋﾟ階層, 調理倍率の累積, 廃棄率込みの使用率累積, 原材料件数のｶｳﾝﾄ, 食材情報受取ﾊﾞｯﾌｧ
        If cfExpandRecipe2(apstrKigyoCd, CLng(apstrMenuTbl(4, apIdx)), CLng(apstrMenuTbl(5, apIdx)), CStr(apstrMenuTbl(0, apIdx)) _
                , CCur(apstrMenuTbl(1, apIdx)), CLng(apstrMenuTbl(2, apIdx)), CLng(apstrMenuTbl(3, apIdx)),0 , 0, 1, 1, apintRecipeCnt, apstrWkTbl) = False Then
            ' レシピ展開に失敗しているが無視して次のメニューの処理を実行
        Else
            ' レシピ展開に成功
            apbSuccess = True
        End If
    Next

    apintKensu = 0
    ' 1メニューでもレシピ展開に成功していれば材料の集計処理を実行
    If apbSuccess = True Then
        '原材料集計
        ReDim Preserve apstrRecBuf(10, 0)
        For apIdx = 0 To UBound(apstrWkTbl, 2)
            apbFindFlg = False
            For apCnt = 0 To apintKensu - 1

                If (CStr(apstrWkTbl(0, apIdx)) = CStr(apstrRecBuf(0, apCnt)) _
                 And CStr(apstrWkTbl(4, apIdx)) = CStr(apstrRecBuf(4, apCnt)) _
                 And CStr(apstrWkTbl(5, apIdx)) = CStr(apstrRecBuf(5, apCnt)) _
                 And CStr(apstrWkTbl(6, apIdx)) = CStr(apstrRecBuf(6, apCnt))) Then
                    '配列に原材料コードが存在していたとき
                    apstrRecBuf(1, apCnt) = Int((CCur(apstrRecBuf(1, apCnt)) + CCur(apstrWkTbl(1, apIdx)) + 0.0009) * 1000) / 1000
                    apstrRecBuf(2, apCnt) = Int((CCur(apstrRecBuf(2, apCnt)) + CCur(apstrWkTbl(2, apIdx)) + 0.0009) * 1000) / 1000
                                       
                    apbFindFlg = True
                    Exit For
                End If
            Next

            If apbFindFlg = False Then
                '配列に原材料コードが存在しなかったとき
                ReDim Preserve apstrRecBuf(10, apintKensu)
                ' 原材料コード(企業食材コード)を保存
                apstrRecBuf(0, apintKensu) = apstrWkTbl(0, apIdx)
                ' 使用量を保存
                apstrRecBuf(1, apintKensu) = Int((CCur(apstrWkTbl(1, apIdx)) + 0.0009) * 1000) / 1000
                ' 使用量(廃棄分込み)を保存
                apstrRecBuf(2, apintKensu) = Int((CCur(apstrWkTbl(2, apIdx)) + 0.0009) * 1000) / 1000
                ' 調理倍率を保存
                apstrRecBuf(3, apintKensu) = CCur(apstrWkTbl(3, apIdx))
                ' 基本食材コードを保存
                apstrRecBuf(4, apintKensu) = CStr(apstrWkTbl(4, apIdx))
                ' 業者食材コードを保存
                apstrRecBuf(5, apintKensu) = CStr(apstrWkTbl(5, apIdx))
                ' 業者コードを保存
                apstrRecBuf(6, apintKensu) = CStr(apstrWkTbl(6, apIdx))
                ' 調理単位区分を保存
                apstrRecBuf(7, apintKensu) = CStr(apstrWkTbl(7, apIdx))
                '--- 半製品CDを保存
                apstrRecBuf(8, apintKensu) = CStr(apstrWkTbl(8, apIdx))
                '--- 発注区分を保存
                apstrRecBuf(9, apintKensu) = CStr(apstrWkTbl(9, apIdx))
                '--- 発注制御区分を保存
                apstrRecBuf(10, apintKensu) = CStr(apstrWkTbl(10, apIdx))
                apintKensu = apintKensu + 1
            End If
        Next
    End If

    cfExpandMenu2 = True
    Exit Function
End Function
%>

<%
Public Function cfExpandRecipe2(ByVal aplngKigyoCd, ByVal aplngGyotaiCd, ByVal aplngTenpoCd _
                        , ByVal apstrMenuCd, ByVal apcurSuryo, ByVal aplngMenuKbn, ByVal aplngOldKbn, ByVal apintHacchuCtrlKbn _
                        , ByRef aplngLevel, ByRef apcurBairitsu, ByRef apcurSiyouRuiseki _
                        , ByRef aplngZairyouCnt, ByRef apstrRecBuf())
'************************************************************************
'*  関数名　　: function cfExpandRecipe2
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟ展開補助関数（「ﾒﾆｭｰ食材計算」cfExpandMenu2から呼び出される。）
'*  引数　　　: aplngKigyoCd            企業コード
'*  　　　　　: aplngGyotaiCd           業態コード
'*  　　　　　: aplngTenpoCd            店舗コード
'*  　　　　　: apstrMenuCd             メニューコード
'*  　　　　　: apcurSuryo              数量
'*  　　　　　: aplngMenuKbn            メニュー区分(0:ﾒﾆｭｰ 1:半製品)
'*  　　　　　: aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*  　　　　　: apintHacchuCtrlKbn		発注制御区分
'*  　　　　　: aplngLevel              レシピ階層
'*  　　　　　: apcurBairitsu           調理倍率の累積
'*  　　　　　: apcurSiyouRuiseki       廃棄率込みの使用率累積
'*  　　　　　: aplngZairyouCnt         原材料件数カウント
'*  　　　　　: apstrRecBuf() (OUT)     抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                              (0,n) :原材料コード(企業食材コード)
'*                                              (1,n) :使用量
'*                                              (2,n) :使用量（廃棄率込み）
'*                                              (3,n) :調理倍率
'*                                              (4,n) :基本食材コード
'*                                              (5,n) :業者食材コード
'*                                              (6,n) :業者コード
'*                                              (7,n) :調理単位区分
'*                                              (8,n) :半製品CD
'*                                              (9,n) :発注区分
'*											   (10,n) :発注制御区分
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/05 Rev 11.5.5 版数を001とする by 高木
'************************************************************************
    Dim aplngResult
    Dim apstrZairyoData() 
    Dim apstrTemp() 
    Dim xSql
    Dim apIdx 
    Dim xTemp

    Dim xShokuzaiSelectFlg	'--- 食材選択マスタに登録があるかの判断ﾌﾗｸﾞ（0:登録あり、1:登録なし）
    Dim xBairitsu			'--- 調理倍率
	Dim xSiyouRuiseki		'--- 廃棄率
        
    cfExpandRecipe2 = False

    ' 現在のﾚｼﾋﾟ階層を1階層深める
    aplngLevel = aplngLevel + 1
    ' レシピ展開の現在階層チェック(最大深度は3)
    If aplngLevel > 3 Then
        ' これ以上はレシピ展開を行わないので現在の半製品情報を原材料情報として保存
        ReDim Preserve apstrRecBuf(10, aplngZairyouCnt)

        xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
        xSql = xSql & " where 企業CD = " & aplngKigyoCd
        xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
        xSql = xSql & " and 半製品区分 = 1 "
        
''		select case cfGetSearchData(xSql,apstrTemp,false)
		select case cfMkArraySearchData(xSql,xTemp ,apstrTemp,false)
        Case SQL_NG, SQL_DATA_NONE
            Exit Function
        End Select

        ' 原材料(半製品の企業食材CD)
        apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
        ' 調理倍率の累積
''        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
        xBairitsu = CCur(apcurBairitsu) ''* CCur(apstrTemp(0, 0))
        ' 廃棄率を含めた使用率の累積
''        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
		xSiyouRuiseki = CCur(apcurSiyouRuiseki) ''* (1 + CCur(apstrTemp(1, 0)) / 100)
''        If apcurBairitsu = 0 Then
        If xBairitsu = 0 Then
            ' 使用量
            apstrRecBuf(1, aplngZairyouCnt) = 0
            ' 使用量(廃棄込み)
            apstrRecBuf(2, aplngZairyouCnt) = 0
        Else
            ' 使用量
''            apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
            apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) / xBairitsu
            ' 使用量(廃棄込み)
''            apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
            apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(xSiyouRuiseki) / xBairitsu
        End If
        ' 調理倍率
''        apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
        apstrRecBuf(3, aplngZairyouCnt) = xBairitsu
        ' 基本食材CD
        apstrRecBuf(4, aplngZairyouCnt) = ""
        ' 業者食材CD
        apstrRecBuf(5, aplngZairyouCnt) = ""
        ' 業者CD
        apstrRecBuf(6, aplngZairyouCnt) = 0
        ' 調理単位区分
        apstrRecBuf(7, aplngZairyouCnt) = 1
		'--- 半製品CD
		apstrRecBuf(8, aplngZairyouCnt) = apstrMenuCd
		'--- 発注区分
		apstrRecBuf(9, aplngZairyouCnt) = 0		
		'--- 発注制御区分
		apstrRecBuf(10, aplngZairyouCnt) = apintHacchuCtrlKbn	
        ' 原材料件数カウンタインクリメント
        aplngZairyouCnt = aplngZairyouCnt + 1

        Exit Function
    End If

    ' 該当メニューのレシピ情報を検索
    ' 新旧設定が新もしくは旧で店舗レシピに登録されているか調べる
    aplngResult = cfGetTenpoRecipeInfo2(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, apstrZairyoData)
    Select Case aplngResult
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        ' 新旧設定が共通の店舗レシピに登録されているか調べる
        aplngResult = cfGetTenpoRecipeInfo2(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, 0, apstrZairyoData)
        Select Case aplngResult
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            ' 新旧設定が新もしくは旧で業態専用レシピとして登録されているか調べる
            aplngResult = cfGetGyotaiRecipeInfo2(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 0, apstrZairyoData)
            Select Case aplngResult
            Case SQL_NG
                Exit Function
            Case SQL_DATA_NONE
                ' 新旧設定が共通で業態専用レシピとして登録されているか調べる
                aplngResult = cfGetGyotaiRecipeInfo2(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 0, apstrZairyoData)
                Select Case aplngResult
                Case SQL_NG
                    Exit Function
                Case SQL_DATA_NONE
                    ' 新旧設定が新もしくは旧で業態/店舗共通レシピに登録されているか調べる
                    aplngResult = cfGetGyotaiRecipeInfo2(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 1, apstrZairyoData)
                    Select Case aplngResult
                    Case SQL_NG
                        Exit Function
                    Case SQL_DATA_NONE
                        ' 新旧設定が共通の業態/店舗共通レシピに登録されているか調べる
                        aplngResult = cfGetGyotaiRecipeInfo2(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 1, apstrZairyoData)
                        Select Case aplngResult
                        Case SQL_NG
                            Exit Function
                        Case SQL_DATA_NONE
                            ' 企業専用レシピとして登録されているか調べる(この登録がされるのは半製品のみ)
                            aplngResult = cfGetGyotaiRecipeInfo2(aplngKigyoCd, 0, apstrMenuCd, aplngMenuKbn, 0, 3, apstrZairyoData)
                            Select Case aplngResult
                            Case SQL_NG
                                Exit Function
                            Case SQL_DATA_NONE
                                ' 2階層目以下のチェック中で上記の全てのパターンで見つからなかった(レシピ登録のされていない半製品)
                                If aplngLevel > 1 Then
                                  ' 現在の半製品の情報を保存
                                  ReDim Preserve apstrRecBuf(10, aplngZairyouCnt)

                                  xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
                                  xSql = xSql & " where 企業CD = " & aplngKigyoCd
                                  xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
                                  xSql = xSql & " and 半製品区分 = 1 "
									Select Case cfMkArraySearchData(xSql,xTemp,apstrTemp,false)
                                  Case SQL_NG, SQL_DATA_NONE
                                      Exit Function
                                  End Select
                                  
                                  ' 原材料(半製品の企業食材)CD
                                  apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
                                  ' 調理倍率の累積
''                                  apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
                                  xBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
                                  ' 廃棄率を含めた使用率の累積
''                                  apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
                                  xSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
''                                  If apcurBairitsu = 0 Then
                                  If xBairitsu = 0 Then
                                      ' 使用量
                                      apstrRecBuf(1, aplngZairyouCnt) = 0
                                      ' 使用量(廃棄込み)
                                      apstrRecBuf(2, aplngZairyouCnt) = 0
                                  Else
                                      ' 使用量
''                                      apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
                                      apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) / xBairitsu
                                      ' 使用量(廃棄込み)
''                                      apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
                                      apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(xSiyouRuiseki) / xBairitsu
                                  End If
                                  ' 調理倍率
''                                  apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
                                  apstrRecBuf(3, aplngZairyouCnt) = xBairitsu
                                  ' 基本食材CD
                                  apstrRecBuf(4, aplngZairyouCnt) = ""
                                  ' 業者食材CD
                                  apstrRecBuf(5, aplngZairyouCnt) = ""
                                  ' 業者CD
                                  apstrRecBuf(6, aplngZairyouCnt) = 0
                                  ' 調理単位区分
                                  apstrRecBuf(7, aplngZairyouCnt) = 1
								  '--- 半製品CD
								  apstrRecBuf(8, aplngZairyouCnt) = apstrMenuCd
								  '--- 発注区分
								  apstrRecBuf(9, aplngZairyouCnt) = 0
								  '--- 発注制御区分
								  apstrRecBuf(10, aplngZairyouCnt) = apintHacchuCtrlKbn	

                                  ' 原材料件数カウンタをインクリメント
                                  aplngZairyouCnt = aplngZairyouCnt + 1
                                End If
                                Exit Function
                            End Select
                        End Select
                    End Select
                End Select
            End Select
        End Select
    End Select
	
    ' 取得した材料情報でループしながら食材情報を保存
    For apIdx = 0 To UBound(apstrZairyoData, 2)
		
		xShokuzaiSelectFlg = 0	'--- 初期値ｾｯﾄ
		
		'--- 食材CDが""で基本食材CDにデータがある場合、計算対象外とする
''        If apstrZairyoData(0, apIdx) = "" and apstrZairyoData(5, apIdx) <> "" Then
        If apstrZairyoData(0, apIdx) = "" Then
        
			' 食材CD(企業食材CD)が空の場合は基本食材情報から取得
        
	        xSql = "select top 1 isnull(M_基本食材選択.企業食材CD, '') as 企業食材CD "
	        xSql = xSql & ", isnull(M_基本食材選択.調理倍率, 1) as 調理倍率 "
	        xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
	        xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
	        xSql = xSql & ", VM_企業店舗食材.廃棄率 "
	        xSql = xSql & "from M_基本食材選択 "
	        xSql = xSql & "left join ("
	        xSql = xSql & "  select * from VM_企業店舗食材 "
	        xSql = xSql & "  where 企業CD = " & aplngKigyoCd & " and 店舗CD = " & aplngTenpoCd
	        xSql = xSql & " ) as VM_企業店舗食材  "
	        xSql = xSql & "  on  M_基本食材選択.企業CD = VM_企業店舗食材.企業CD "
	        xSql = xSql & "  and M_基本食材選択.企業食材CD = VM_企業店舗食材.企業食材CD "
	        xSql = xSql & "where M_基本食材選択.企業CD = " & aplngKigyoCd
	        xSql = xSql & "  and M_基本食材選択.基本食材CD = '" & apstrZairyoData(5, apIdx) & "' "
	        xSql = xSql & "  and VM_企業店舗食材.業者食材CD is not null "
	        xSql = xSql & "order by M_基本食材選択.優先順位, M_基本食材選択.企業食材CD "
            
	        Select Case cfMkArraySearchData(xSql,xTemp,apstrTemp,false)
	        Case SQL_NG
	            Exit Function
			case SQL_DATA_NONE
				'--- 食材選択ﾏｽﾀに登録がない場合はデータ作成しない
				xShokuzaiSelectFlg = 1
	        Case SQL_SUCCESS
	            ' 取得した基本食材の情報を設定
	            ' 企業食材CD
	            apstrZairyoData(0, apIdx) = apstrTemp(0, 0)
	            ' 調理倍率
	            apstrZairyoData(3, apIdx) = apstrTemp(1, 0)
	            ' 業者食材CD
	            apstrZairyoData(6, apIdx) = apstrTemp(2, 0)
	            ' 仕入先CD
	            apstrZairyoData(7, apIdx) = apstrTemp(3, 0)
	            ' 廃棄率
	            apstrZairyoData(4, apIdx) = apstrTemp(4, 0)
	        End Select

	        ' 調理単位区分を基本食材を基準に設定
	        apstrZairyoData(8, apIdx) = 0
	    End If

		if xShokuzaiSelectFlg = 0 then
		
	        ' 調理倍率の累積
''	        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrZairyoData(3, apIdx))
	        xBairitsu = CCur(apcurBairitsu) * CCur(apstrZairyoData(3, apIdx))
	        ' 廃棄率を含めた使用率の累積
''	        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrZairyoData(4, apIdx)) / 100)
	        xSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrZairyoData(4, apIdx)) / 100)

	        If apstrZairyoData(1, apIdx) = "0" Then
	            ' 食材についての処理
	            ReDim Preserve apstrRecBuf(10, aplngZairyouCnt)

	            ' 原材料(企業食材)コード
	            apstrRecBuf(0, aplngZairyouCnt) = apstrZairyoData(0, apIdx)
''	            If apcurBairitsu = 0 Then
	            If xBairitsu = 0 Then
	                ' 使用量
	                apstrRecBuf(1, aplngZairyouCnt) = 0
	                ' 使用量(廃棄込み)
	                apstrRecBuf(2, aplngZairyouCnt) = 0
	            Else
	                ' 使用量
''	                apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx))
	                apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)) / xBairitsu
	                ' 使用量(廃棄込み)
''	                apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)) * CCur(xSiyouRuiseki)
	                apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)) * CCur(xSiyouRuiseki) / xBairitsu
	            End If
	            ' 調理倍率
''	            apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
	            apstrRecBuf(3, aplngZairyouCnt) = xBairitsu
	            ' 基本食材コード
	            apstrRecBuf(4, aplngZairyouCnt) = CStr(apstrZairyoData(5, apIdx))
	            ' 業者食材コード
	            apstrRecBuf(5, aplngZairyouCnt) = CStr(apstrZairyoData(6, apIdx))
	            ' 業者コード
	            apstrRecBuf(6, aplngZairyouCnt) = CStr(apstrZairyoData(7, apIdx))
	            ' 調理単位区分
	            apstrRecBuf(7, aplngZairyouCnt) = CStr(apstrZairyoData(8, apIdx))  
	            '--- 半製品CD
				If aplngLevel = 1 Then
		            apstrRecBuf(8, aplngZairyouCnt) = ""
				Else
		            apstrRecBuf(8, aplngZairyouCnt) = apstrMenuCd
				End If
	            '--- 発注区分
		        If apstrZairyoData(1, apIdx) = "0" Then
					apstrRecBuf(9, aplngZairyouCnt) = 1
		        Else
					apstrRecBuf(9, aplngZairyouCnt) = 0
				end if
	            '--- 発注制御区分
	            apstrRecBuf(10, aplngZairyouCnt) = CStr(apstrZairyoData(9, apIdx))


	            ' 原材料件数カウンタをインクリメント
	            aplngZairyouCnt = aplngZairyouCnt + 1
	        Else
	        
				'--- 発注制御区分の値を引き渡すため
				apintHacchuCtrlKbn = CStr(apstrZairyoData(9, apIdx))
				' 半製品に対しての処理(企業CD,業態CD,店舗CD,ﾒﾆｭｰCD(半製品の食材CD),数量,半製品区分
				' ,新旧区分,階層レベル,調理倍率,廃棄込使用率,食材カウンタ,データ受取バッファ
				If cfExpandRecipe2(aplngKigyoCd, aplngGyotaiCd, aplngTenpoCd, apstrZairyoData(0, apIdx) _
				        , CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)), 1, aplngOldKbn, apintHacchuCtrlKbn, aplngLevel _
				        , xBairitsu, xSiyouRuiseki, aplngZairyouCnt, apstrRecBuf) = False Then
				      '--- ↑①apcurBairitsu⇒xBairitsu、②apcurSiyouRuiseki⇒xSiyouRuiseki
				    ' 半製品の場合も展開に失敗しても無視して処理続行
				End If

				' 1階層上へ戻る
				aplngLevel = aplngLevel - 1
	        End If
		end if

''        apcurBairitsu = 1
''        apcurSiyouRuiseki = 1
        xBairitsu = 1
        xSiyouRuiseki = 1
    Next 
    
    cfExpandRecipe2 = True
    Exit Function
End Function
%>

<%
Public Function cfGetTenpoRecipeInfo2(ByVal aplngKigyoCd, ByVal aplngTenpoCd, ByVal apstrMenuCd _
                            , ByVal aplngMenuKbn, ByVal aplngOldKbn, ByRef apstrZairyoData())
'************************************************************************
'* 関数名     : Function  cfGetTenpoRecipeInfo2()
'* 版数       : 001
'* 機能概要   : 引数情報から店舗レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngTenpoCd            店舗CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                         ,基本食材CD,業者食材CD,仕入先CD,調理単位区分,発注制御区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴	  : 2011/05/05 Rev 11.5.5 版数を001とする by 高木
'************************************************************************
    Dim xSql 
    Dim xTemp

    On Error resume next
    cfGetTenpoRecipeInfo2 = SQL_NG

    If CLng(aplngTenpoCd) <> 0 Then
        ' 店舗レシピから該当メニューの情報を検索
        xSql = "select isnull(M_店舗ﾚｼﾋﾟ.食材CD, '') as 食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.使用数量, 1) as 使用数量 "
        xSql = xSql & ", isnull(VM_企業店舗食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & ", isnull(VM_企業店舗食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & ", 1 as 調理単位区分 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.発注制御区分, 0) as 発注制御区分 "
        xSql = xSql & " from ( "
        xSql = xSql & "   select * from M_店舗ﾚｼﾋﾟ"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        xSql = xSql & "     and 店舗CD = " & aplngTenpoCd
        xSql = xSql & "     and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "     and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "     and 新旧区分 = " & aplngOldKbn
        xSql = xSql & " ) as M_店舗ﾚｼﾋﾟ "
        xSql = xSql & " left join ("
        xSql = xSql & "   select * from VM_企業店舗食材 "
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd 
        xSql = xSql & "     and 店舗CD = " & aplngTenpoCd 
        xSql = xSql & " ) as VM_企業店舗食材"
        xSql = xSql & "   on  M_店舗ﾚｼﾋﾟ.食材CD = VM_企業店舗食材.企業食材CD "
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.企業CD = VM_企業店舗食材.企業CD "
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.店舗CD = VM_企業店舗食材.店舗CD "
        xSql = xSql & " where M_店舗ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.店舗CD = " & aplngTenpoCd
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "   and M_店舗ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
		
		cfGetTenpoRecipeInfo2 = cfMkArraySearchData(xSql,xTemp,apstrZairyoData,false)
    Else
        cfGetTenpoRecipeInfo2 = SQL_DATA_NONE
    End If
    
    Exit Function

End Function
%>

<%
Public Function cfGetGyotaiRecipeInfo2(ByVal aplngKigyoCd, ByVal aplngGyotaiCd, ByVal apstrMenuCd _
                            , ByVal aplngMenuKbn, ByVal aplngOldKbn, ByVal aplngRecipeKbn, ByRef apstrZairyoData())
'************************************************************************
'* 関数名     : Function  cfGetGyotaiRecipeInfo2()
'* 版数       : 001
'* 機能概要   : 引数情報から業態レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngGyotaiCd           業態CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : aplngRecipeKbn          レシピ区分(0:業態専用ﾚｼﾋﾟ 1:業態/店舗共通ﾚｼﾋﾟ 3:企業専用ﾚｼﾋﾟ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                                 ,基本食材CD,業者食材CD,仕入先CD,調理単位区分,発注制御区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴	  : 2011/05/05 Rev 11.5.5 版数を001とする by 高木
'************************************************************************
    Dim xSql
    Dim xTemp
    
    On Error resume next
    
    cfGetGyotaiRecipeInfo2 = SQL_NG

    If CLng(aplngGyotaiCd) = 0 And CLng(aplngRecipeKbn) <> 3 Then
        ' 業態CDの指定がなく、かつ企業専用レシピでもないので処理しない
        cfGetGyotaiRecipeInfo2 = SQL_DATA_NONE
    Else
        ' 業態レシピから該当メニューの情報を検索
        xSql = "select isnull(M_ﾚｼﾋﾟ.食材CD, '') as 食材CD  "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.使用数量, 0) as 使用数量 "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & " , 1 as 調理単位区分 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.発注制御区分, 0) as 発注制御区分 "
        xSql = xSql & " from ( "
        xSql = xSql & "   select * from M_ﾚｼﾋﾟ"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        xSql = xSql & "     and 業態CD = " & aplngGyotaiCd
        xSql = xSql & "     and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "     and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "     and 新旧区分 = " & aplngOldKbn
        xSql = xSql & "     and ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
        xSql = xSql & " ) as M_ﾚｼﾋﾟ"
        xSql = xSql & " left join ( "
        xSql = xSql & "   select * from VM_ﾚｼﾋﾟ用_企業業態食材"
        xSql = xSql & "   where 企業CD = " & aplngKigyoCd
        
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and 業態CD = " & aplngGyotaiCd
        End If
        
        xSql = xSql & " ) as VM_ﾚｼﾋﾟ用_企業業態食材 "
        xSql = xSql & "   on  M_ﾚｼﾋﾟ.企業CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業CD "
        xSql = xSql & "   and M_ﾚｼﾋﾟ.食材CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業食材CD "
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and M_ﾚｼﾋﾟ.業態CD = VM_ﾚｼﾋﾟ用_企業業態食材.業態CD "
        End If
        xSql = xSql & " where M_ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & "   and M_ﾚｼﾋﾟ.業態CD = " & aplngGyotaiCd
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & "   and M_ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
        xSql = xSql & "   and M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
        
        cfGetGyotaiRecipeInfo2 = cfMkArraySearchData(xSql,xTemp,apstrZairyoData,false)
    End If
    Exit Function

End Function
%>


<%
function afGetNouhinbi(apstrSyokuzaiCd,byRef apstrNouhinbi)
'************************************************************************
'*  関数名　　: function afGetNouhinbi() 
'*  版数　　　: 001
'*  機能概要　: 正確な納品日を取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/21 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2003/06/20 Ver 002 納品日取得方法大幅改定  by 山村
'*  更新履歴　: 2005/07/05 Ver 003 配送部門対応・新旧仕入先対応  by toho大森
'*  更新履歴　: 2010/05/25 Rev 10.5.25 当日納品がある場合の不具合対応 by M.Iiduka
'*			  : Rev 11.6.30 検索対象の企業食材が半製品の場合にエラーになるバグ修正　by takaki 
'************************************************************************
'dim apstrNouhinTbl()	'納品日設定配列
'dim apstrNouhinTbl2()	'納品日設定配列
'dim apstrTempTbl()
dim apstrShireTbl()
'dim apstrTempTbl2()
'dim apstrEigyoCd
'dim apstrHacchubi
'dim xIdx
'dim xIdx2
'dim apintWeekDay
Dim xWkNouhinbi
Dim xchkNouhinbi
'Dim xWkHacchubi
Dim xWkShiiresaki
Dim xTemp
Dim xRow
Dim xRow2
Dim xarrRow
Dim xIdx
Dim xIndex
Dim xCount
Dim xShokiNouhinbi
Dim xHoziNouhinbi
'Dim xTempArray()

'	'on error resume next
	afGetNouhinbi = false
	xchkNouhinbi = Format(agstrMinDay,"yyyy/mm/dd")
	
''	xStr = "SELECT 新仕入先開始日,仕入先CD,ISNULL(CONVERT(VARCHAR,新仕入先CD),''),配送部門CD,半製品区分, "
	xStr = "SELECT 新仕入先開始日,ISNULL(CONVERT(VARCHAR,仕入先CD),'') AS 仕入先CD,ISNULL(CONVERT(VARCHAR,新仕入先CD),''),配送部門CD,半製品区分, "
'	xStr = xStr & "配送ﾊﾟﾀｰﾝCD,ISNULL(CONVERT(VARCHAR,新配送ﾊﾟﾀｰﾝCD),''),本部配送ﾊﾟﾀｰﾝCD "
''	xStr = xStr & "配送ﾊﾟﾀｰﾝCD,ISNULL(CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD),'') AS 新配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝCD AS 本部配送ﾊﾟﾀｰﾝCD "
	xStr = xStr & "ISNULL(CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD),'') AS 配送ﾊﾟﾀｰﾝCD,ISNULL(CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD),'') AS 新配送ﾊﾟﾀｰﾝCD, "
	xStr = xStr & "ISNULL(CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD),'') AS 本部配送ﾊﾟﾀｰﾝCD "
	xStr = xStr & "FROM VM_企業店舗食材 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & aglngTenpoCd & " AND 企業食材CD = '" & apstrSyokuzaiCd & "'"
	select case cfMkArraySearchData(xStr,xTemp,apstrShireTbl,false)		
	case SQL_DATA_NONE
		afGetNouhinbi = true
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	if apstrShireTbl(3,0)<>"0" then
	'配送部門 ⇒ 追加
		'配送部門用配列と比較
		xRow=""
		xCount=0
		for xIdx=0 to ubound(apstrHyojiTbl2,2)
			if cstr(apstrHyojiTbl2(0,xIdx))=cstr(apstrShireTbl(3,0)) and cstr(apstrHyojiTbl2(1,xIdx))=cstr(apstrShireTbl(7,0)) then
				if CStr(xRow)="" then
					xRow=xIdx
				else
					xRow=xRow & "," & xIdx
				end if
				xCount = xCount + 1
			end if
		next
		xarrRow = Split(xRow,",",xCount)
		xShokiNouhinbi = apstrNouhinbi
		xHoziNouhinbi = apstrNouhinbi
		for xIndex = 0 to xCount - 1 
			xRow = xarrRow(xIndex)
			apstrNouhinbi = xShokiNouhinbi
			for xIdx=datediff("d",agstrHacchuDay,xShokiNouhinbi)+3 to 3 step -1
				if apstrHyojiTbl2(xIdx,xRow)="o" then
					if CInt(DateDiff("d",xHoziNouhinbi,apstrNouhinbi)) >  0 then
						xHoziNouhinbi = apstrNouhinbi
					end if
					exit for
				end if
				'納品日の仮設定
				apstrNouhinbi=Format(DateAdd("d",-1,apstrNouhinbi),"yyyy/mm/dd")
				xHoziNouhinbi=apstrNouhinbi
			next
		
		next
		apstrNouhinbi = xHoziNouhinbi
	else
	'仕入先
		'仕入先用配列と比較
		if apstrShireTbl(4,0)<>"0" then
			apstrNouhinbi = ""
			afGetNouhinbi = true
			exit function
		end if
		
		xRow=""
		xCount=0
		if apstrShireTbl(0,0) > apstrNouhinbi then	'仕入先
			for xIdx=0 to ubound(apstrHyojiTbl,2)
				if cstr(apstrHyojiTbl(0,xIdx))=cstr(apstrShireTbl(1,0)) and cstr(apstrHyojiTbl(1,xIdx))=cstr(apstrShireTbl(5,0)) then
					if CStr(xRow)="" then
						xRow=xIdx
					else
						xRow=xRow & "," & xIdx
					end if
					xCount = xCount + 1
				end if
			next
		else '新仕入先用
			for xIdx=0 to ubound(apstrHyojiTbl,2)
				if cstr(apstrHyojiTbl(0,xIdx))=cstr(apstrShireTbl(2,0)) and cstr(apstrHyojiTbl(1,xIdx))=cstr(apstrShireTbl(6,0)) then
					if CStr(xRow2)="" then
						xRow=xIdx
					else
						xRow=xRow & "," & xIdx
					end if
					xCount = xCount + 1
				end if
			next
		end if
		xarrRow = Split(xRow,",",xCount)
		xShokiNouhinbi = apstrNouhinbi
		xHoziNouhinbi = apstrNouhinbi
		for xIndex = 0 to xCount - 1 
			xRow = xarrRow(xIndex)
			apstrNouhinbi = xShokiNouhinbi
			for xIdx=datediff("d",agstrHacchuDay,xShokiNouhinbi)+3 to 3 step -1
				'仕入先がHITしない場合は納品日を変更しない
				if apstrHyojiTbl(xIdx,xRow)="o" then
					if CInt(DateDiff("d",xHoziNouhinbi,apstrNouhinbi)) >  0 then
						xHoziNouhinbi = apstrNouhinbi
					end if
					exit for
				end if
				'納品日の仮設定
				apstrNouhinbi=Format(DateAdd("d",-1,apstrNouhinbi),"yyyy/mm/dd")
				xHoziNouhinbi=apstrNouhinbi
			next
		
		next
		apstrNouhinbi = xHoziNouhinbi
	end if

	afGetNouhinbi = true

end function
%>

<%
function afMenuYosokuTeiseiKoushin()
'************************************************************************
'*  関数名　　: function afMenuYosokuTeiseiKoushin() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ予測訂正Fにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'************************************************************************
Dim apstrTourokuDay		'登録日

On Error Resume Next

	afMenuYosokuTeiseiKoushin = false
	
	'システム日付～納品日までのデータ登録
	apstrTourokuDay =left(cfSetDatetime,10)
	'ﾒﾆｭｰ予測訂正Fから不必要なデータを削除
	xStr = "DELETE FROM H_ﾒﾆｭｰ予測訂正F "
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD=" & aglngTenpoCd 
	xStr = xStr & " AND 納品日>='" & apstrTourokuDay & "'"
'	xStr = xStr & " AND 納品日<='" & dateadd("d",7,apstrTourokuDay) & "'"
	xStr = xStr & " AND 部門CD=" & aglngBumonCd
	xStr = xStr & " AND 科目CD=" & aglngKamokuCd 
	objConn.execute(xStr)
	if err <> 0 then
		agintError = 99
		exit function
	end if
	
	xStr = " INSERT INTO H_ﾒﾆｭｰ予測訂正F"
	xStr = xStr & " (企業CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",科目CD"
	xStr = xStr & ",納品日"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",訂正数量"
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付)"
	xStr = xStr & " SELECT"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",科目CD"
	xStr = xStr & ",納品日"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",SUM(使用数量)"
	xStr = xStr & ",'" & aglngUserCd & "'"
	xStr = xStr & ",'" & agstrKoushinTime & "'" 
	xStr = xStr & " FROM H_ﾒﾆｭｰ予測計算F"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD=" & aglngTenpoCd 
	xStr = xStr & " AND 納品日>='" & apstrTourokuDay & "'"
'	xStr = xStr & " AND 納品日<='" & dateadd("d",7,apstrTourokuDay) & "'"
	xStr = xStr & " AND 部門CD=" & aglngBumonCd
	xStr = xStr & " AND 科目CD=" & aglngKamokuCd 
	xStr = xStr & " AND 発注区分=1"
	xStr = xStr & " AND 発注制御区分=0"
	xStr = xStr & " GROUP BY 企業CD,店舗CD,部門CD,科目CD,納品日,企業食材CD"
	objConn.execute xStr
	if err <> 0 then
		agintError = 99
		exit function
	end if

	
	afMenuYosokuTeiseiKoushin = true
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/22 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*  更新履歴　: 2005/07/06 Ver 003 ヘッダ固定化対応  by toho大森
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'************************************************************************
Dim apstrFocus	'初期フォーカス位置
Dim xIdx

Dim xButtonBack
Dim xButtonNext

	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if (ChkKoushin()){frmKoushin.hidPageHoukou.value=1;frmKoushin.hidPhase.value=1;frmKoushin.submit();}'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if (ChkKoushin()){frmKoushin.hidPageHoukou.value=2;frmKoushin.hidPhase.value=1;frmKoushin.submit();}'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if (ChkKoushin()){frmKoushin.hidPageHoukou.value=2;frmKoushin.hidPhase.value=1;frmKoushin.submit();}'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if (ChkKoushin()){frmKoushin.hidPageHoukou.value=1;frmKoushin.hidPhase.value=1;frmKoushin.submit();}'>"
	end select

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
//指定ページへ移動
function MovePage(xNum)
{
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidPhase.value=1;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.submit();
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
	'初期フォーカス位置の検索
	apstrFocus = ""
	for i= 0 to ubound(agstrHyojiTbl,2)
		if agstrHyojiTbl(10,i) = "1" then
			apstrFocus = "document.frmKoushin.txt1UriageSuryo" & i & ".focus()"
			exit for
		end if
	next
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(13,i) = "1" then
				apstrFocus = "document.frmKoushin.txt2UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(16,i) = "1" then
				apstrFocus = "document.frmKoushin.txt3UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(19,i) = "1" then
				apstrFocus = "document.frmKoushin.txt4UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(22,i) = "1" then
				apstrFocus = "document.frmKoushin.txt5UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(25,i) = "1" then
				apstrFocus = "document.frmKoushin.txt6UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	if apstrFocus = "" then
		for i= 0 to ubound(agstrHyojiTbl,2)
			if agstrHyojiTbl(28,i) = "1" then
				apstrFocus = "document.frmKoushin.txt7UriageSuryo" & i & ".focus()"
				exit for
			end if
		next
	end if
	
	if agstrPhase = "2" then
	'ﾒﾆｭｰ別食材訂正入力画面を開く
		%>
		<script Language="JavaScript">
		<!--
		function ajAlert()
		{
			alert("計算が終了しました");
		}
		var Window2
		function OpenWindow()
		{
			setTimeout("Window2 = window.open('','SyokuzaiWindow','toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes')",200);
			setTimeout("document.frmSyokuzaiWindow.submit()",200);
		}
		function CloseWindow(xValue)
		{
			if (Window2==null){
				return true;
			}
			if (Window2.closed){
				return true;
			}else{
				Window2.close();
			}
		}
		-->
		</script>
		<body OnLoad="<% = apstrFocus %>;CommandRedrawKoushinOK();ajAlert();"  OnUnload="CloseWindow();">
		<%
	else
		%><body OnLoad="CommandRedrawKoushinOK();<% = apstrFocus %>;"><%
	end if	
%>

<center>
<table width="824" border="0" height="100%">
<tr height="46px"><td>
	<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 5px;">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px">
		<td width="25%" align="right"><%=xButtonBack%></td>
		<td NOWRAP align="center" width="50%">
			<input type="hidden" name="hidPageHoukou">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr><td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngRecCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmKoushin.selPage.value);">
				<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
					if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
				</font></td></tr>
			</table></td>
		<td width="25%" align="left"><%=xButtonNext%></td>
		</table>

		<table width="750" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="110px" height="20px" nowrap align=left>
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="200px" height="20px" nowrap align=left>
			<font color="white">ﾒﾆｭｰ名</font></td>
<%
		'売上日タイトル表示
		for i=8 to 26 step 3
%>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="65px" height="20px" nowrap align=center>
			<font color="white">
			<% = mid(agstrHyojiTbl(i,0),6,2) %>/<% = right(agstrHyojiTbl(i,0),2) %>(<% = weekdayname(weekday(agstrHyojiTbl(i,0)),true) %>)
			</font></td>
<%
		next
%>
		</tr></table>
	</div>
</td></tr>

<tr><td>
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 55px;">
		<table width="750" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
<%
		'結果データ表示
		xStr = ""
		for i=0 to ubound(agstrHyojiTbl,2)
	%>
			<tr>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="110px" NOWRAP align=right>
				<% = cfSetSpace(agstrHyojiTbl(6,i)) %></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="200px" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(7,i)) %></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP>
			<% '各売上日の数量表示(入力可能ﾁｪｯｸも含む)
			if agstrHyojiTbl(10,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(9,i))
				xStr = xStr & "<input type=hidden name=txt1UriageSuryo" & i & " value=" & agstrHyojiTbl(9,i) & ">"
			else
			'入力可能
				if cstr(agstrHyojiTbl(9,i)) = "0" then
					agstrHyojiTbl(9,i) = ""
				end if%>
				<INPUT type="text" name="txt1UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(9,i) %>"
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = i %> onFocus="document.frmKoushin.txt1UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(13,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(12,i))
				xStr = xStr & "<input type=hidden name=txt2UriageSuryo" & i & " value=" & agstrHyojiTbl(12,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(12,i)) = "0" then
					agstrHyojiTbl(12,i) = ""
				end if%>
				<INPUT type="text" name="txt2UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(12,i) %>"
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = agintHyojiKensu + i %> onFocus="document.frmKoushin.txt2UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(16,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(15,i))
				xStr = xStr & "<input type=hidden name=txt3UriageSuryo" & i & " value=" & agstrHyojiTbl(15,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(15,i)) = "0" then
					agstrHyojiTbl(15,i) = ""
				end if%>
				<INPUT type="text" name="txt3UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(15,i) %>" 
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = 2 * clng(agintHyojiKensu) + i %> onFocus="document.frmKoushin.txt3UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(19,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(18,i))
				xStr = xStr & "<input type=hidden name=txt4UriageSuryo" & i & " value=" & agstrHyojiTbl(18,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(18,i)) = "0" then
					agstrHyojiTbl(18,i) = ""
				end if%>
				<INPUT type="text" name="txt4UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(18,i) %>"
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = 3 * clng(agintHyojiKensu) + i %> onFocus="document.frmKoushin.txt4UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(22,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(21,i))
				xStr = xStr & "<input type=hidden name=txt5UriageSuryo" & i & " value=" & agstrHyojiTbl(21,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(21,i)) = "0" then
					agstrHyojiTbl(21,i) = ""
				end if%>
				<INPUT type="text" name="txt5UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(21,i) %>"
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = 4 * clng(agintHyojiKensu) + i %> onFocus="document.frmKoushin.txt5UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(25,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(24,i))
				xStr = xStr & "<input type=hidden name=txt6UriageSuryo" & i & " value=" & agstrHyojiTbl(24,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(24,i)) = "0" then
					agstrHyojiTbl(24,i) = ""
				end if%>
				<INPUT type="text" name="txt6UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(24,i) %>" 
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = 5 * clng(agintHyojiKensu) + i %> onFocus="document.frmKoushin.txt6UriageSuryo<% = i %>.focus();">
				<%
			end if
			%></td><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" width="65px" align=right NOWRAP><%
			if agstrHyojiTbl(28,i) = "0" then
				'入力不可
				Response.Write(agstrHyojiTbl(27,i))
				xStr = xStr & "<input type=hidden name=txt7UriageSuryo" & i & " value=" & agstrHyojiTbl(27,i) & ">"
			else
				'入力可能
				if cstr(agstrHyojiTbl(27,i)) = "0" then
					agstrHyojiTbl(27,i) = ""
				end if%>
				<INPUT type="text" name="txt7UriageSuryo<% = i %>" value="<% = agstrHyojiTbl(27,i) %>"
				style="HEIGHT: 18px; WIDTH: 60px" maxlength=7 style="text-align:right" onkeydown="KakuninOn();" 
				tabindex=<% = 6 * clng(agintHyojiKensu) + i %> onFocus="document.frmKoushin.txt7UriageSuryo<% = i %>.focus();">
				<%
			end if
		next
		%>
		</td></tr></table>
	</div></td></tr>
</table></center>

<%
'******* hiddenで持っていくデータ ****************************************************************
'フェイズ,件数,企業CD,店舗CD,発注日,売上日,レコードナンバー,
'各行のﾒﾆｭｰCD,各行の売上数量
'*************************************************************************************************
%>
<input type="hidden" name="hidPhase" value="1">
<input type="hidden" name="hidKensu" value="<% = i %>">
<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
<% '部門／科目追加 %>
<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
<input type="hidden" name="hidKamoku" value="<% = aglngKamokuCd %>">
<!--■ﾒﾆｭｰ分類別発注区分／ﾒﾆｭｰ分類1／ﾒﾆｭｰ分類2／店舗ﾒﾆｭｰﾌﾗｸﾞ(0:業態ﾒﾆｭｰ、1:店舗ﾒﾆｭｰ）-->
<input type="hidden" name="hidMenuBunruiHacchuKbn" value="<% = apintMenuBunruiHacchuKbn %>">
<input type="hidden" name="hidMenuBunrui1" value="<% = apstrSelMenuBunrui1Cd %>">
<input type="hidden" name="hidMenuBunrui2" value="<% = apstrSelMenuBunrui2Cd %>">
<input type="hidden" name="hidTenpoMenuFlg" value="<% = agstrTenpoMenuFlg %>">

<input type="hidden" name="hidHacchuDay" value="<% = agstrHacchuDay %>">
<input type="hidden" name="hidUriageDay" value="<% = agstrUriageDay %>">
<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
<input type="hidden" name="selKensu" value="<% = Request("selKensu") %>">
<%for i=0 to ubound(agstrHyojiTbl,2)%>
<input type="hidden" name="hidMenuCd<% = i %>" value="<% = agstrHyojiTbl(6,i) %>">
<%next%>
<% = xStr %>
</form>
<%
if agstrPhase = "2" then
	'ﾒﾆｭｰ別食材訂正入力画面を開く ⇒ 未使用
	%>
	<!--ﾒﾆｭｰ別食材訂正入力画面を開く-->
	<form action="default_s.asp" method="POST" name="frmSyokuzaiWindow" target="SyokuzaiWindow">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<% '部門／科目追加 %>
	<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
	<input type="hidden" name="hidKamoku" value="<% = aglngKamokuCd %>">
	<input type="hidden" name="hidHacchuDay" value="<% = agstrHacchuDay %>">
	<input type="hidden" name="hidUriageDay" value="<% = agstrUriageDay %>">
	<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
	<input type="hidden" name="hidSeigyoDate" value="<% = left(agstrSeigyoDate,4) & mid(agstrSeigyoDate,6,2) & right(agstrSeigyoDate,2) %>">
	</form>
	<%
end if	
%>

</body>
<script Language="JavaScript">
<!--
//更新前チェック
function ChkKoushin()
{
	var idx;
	var chkFlg=false;
	for (idx=0; idx<document.frmKoushin.elements.length; idx++){
		if (document.frmKoushin.elements[idx].type=="text"){
			if (document.frmKoushin.elements[idx].value!=""){
				<% csIsNumeric2 "document.frmKoushin.elements[idx]","7","0" %>
				if (document.frmKoushin.elements[idx].value < 0){
					alert("発注量はマイナス入力できません");
					document.frmKoushin.elements[idx].focus();
					document.frmKoushin.elements[idx].select();
					return false;
				}else{
					chkFlg=true;
				}			
			}
		}
	}
//	if (chkFlg == false){
//		alert("全項目が未入力の時は計算できません");
//		return false;
//	}
	return true;
}
//-->
</script>
</html>
<%	
End sub
%>

<%
Sub asKekkaHTML(apintErr)
'************************************************************************
'*  関数名　　: Sub asKekkaHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'			  : Rev.11.7.14 食材計算を行うデータがない場合（数量未入力）ﾒｯｾｰｼﾞ表示 by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 2
'更新正常終了
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新が終了しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 0
'表示データ無し
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 4
'計算対象データなし
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>食材計算を行うデータがありませんでした（未入力）<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>