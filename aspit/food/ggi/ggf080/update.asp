<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　     　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%'Apd -S- Rev 13.7.9%>
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%'Apd -E- Rev 13.7.9%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<%'Apd -S- Rev 13.7.9%>
<script type="text/javascript" src="../../../food/common/javascript/jquery.js?201211151530"></script>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%'Apd -E- Rev 13.7.9%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyojiKensu				'検索結果の表示件数
	Dim agintError					'ｴﾗｰ用変数
	
	Dim agstrTaisyobi				'対象年月日
	Dim agstrTaisyoYM				'対象年月
	Dim aglngKigyoCd				'企業CD
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim aglngGyotaiCd				'業態ｺｰﾄﾞ
	Dim agintKensakuHoko			'検索方向

	Dim agstrShimeYM_Last			'締年月	
	Dim agstrZKanriDate_F			'在庫ファイル更新可能期間From
	Dim	agstrZKanriDate_T			'在庫ファイル更新可能期間To
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrTankaNm					
	Dim agstrProcID					'処理ID

	Dim agintPhase					'フェイズ【0:登録 1:更新】
	Dim agintExeFlg					'実行フラグ【0:登録 1:更新 2:削除 99:未実行】
	CONST PCON_INSERT = 0 
	CONST PCON_UPDATE = 1
 	CONST PCON_DELETE = 2
	
	Dim aglngRiyuCd					'廃棄理由CD
	Dim agstrRiyuNm					'廃棄理由名称
	Dim aglngMenuKbn				'ﾒﾆｭｰ区分
	Dim aglngMenuCd					'ﾒﾆｭｰCD
	Dim agstrMenuNm					'ﾒﾆｭｰ名
	Dim aglngSuryo					'数量
	Dim aglngBaika					'売価
	Dim aglngGenka					'原価	
	Dim agingShinKyuKbn             '新旧区分（0;共通 1;旧 2;新）
	Dim agingGyoTenKbn	            '業店区分（0;業態 1;店舗）
	
	Const COLR_SYOKUZAICD = 0		
	Const COLR_SURYO = 1

	Dim apstrYokuShimebi			'在庫翌締日
	Dim apblnZaikoFlg				'在庫Fの有無ﾌﾗｸﾞ
	Dim agstrTankaKeisanKbn			'単価計算区分
	Dim apintTenpoTanka				'店舗単価
	Dim apintHonbuTanka				'本部単価
	Dim apintZaikoIdoSu				'在庫引き落とし数量

    Dim agstrMenuKbnDataTbl()		'ﾒﾆｭｰ区分名保存配列
    Dim agintMenuKbnDataCnt		    'ﾒﾆｭｰ区分名保存配列・件数
    Dim agstrRiyuDataTbl()			'廃棄理由Mデータ
    Dim aglngRiyuDataCnt			'廃棄理由Mデータ総数
	Dim agstrResultFlg				'検索結果フラグ
	Dim agstrSysDate                'システム日付
 
' Add -S- Rev 13.7.9
	Dim agstrTanniNm
	Dim agstrShimeYM_Next
' Add -E- Rev 13.7.9

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
	Dim apstrTemp()
	Dim apintTemp
	Dim apstrToday
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'パラメータ情報の取得
	call asGetParams()

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=cfSetDatetime()	

	'DB接続
	if cfConnectDatabase() = false then 
		call asErrorHTML(99)
		Exit Sub
	end if
	
	'廃棄理由マスタの情報取得
	if agintPhase = "0" then	'登録フェーズ時のみ
		if afGetHaikiRiyuM() = false then exit sub
	end if
	
	'業態マスタの情報取得
	if afGetGyotaiM() = false then exit sub
	
	'実行フラグが「99:未実行」以外の場合
	if agintExeFlg <> 99 then
		'実行処理
		'if afExecuteDone() = false then exit sub
		
		'トランザクション開始
		objConn.BeginTrans	
	
		'実行フラグ【0:登録 1:更新 2:削除】
		Select Case cint(agintExeFlg) 
		Case PCON_INSERT '登録
			If afInsert() = false then 
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Sub
			End If
	
		Case PCON_UPDATE '更新
			If afUpdate() = false then 
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Sub
			End If
				
		Case PCON_DELETE '削除
			If afDelete() = false then 
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Sub
			End If
				
		End Select
	
		'ｺﾐｯﾄ
		objConn.CommitTrans
		
		call asKoushinHTML
	else
        call asNyuuryokuHTML
    end if
end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: 遷移元のデータを変数に格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　 　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
	
	agintPhase = Request("hidPhase")						    'フェーズ
	agintExeFlg = Request("hidExeFlg")                          '実行フラグ
	
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")
	'処理ID
	agstrProcID = Request("hidProcID")

	'対象年月日
	agstrTaisyobi = Request("hidTaisyobi")
	
	'対象年月
	agstrTaisyoYM = Request("hidTaisyoYM")

	'店舗コード
	aglngTenpoCd = Request("hidTenpoCd")
	
	'部門コード
	aglngBumonCd = Request("hidBumonCd")
	
	'決算月、決算日
	agstrKessanD = Request("hidKessanD")
	agstrKessanM = Request("hidKessanM")
	'年ﾌﾗｸﾞ、月ﾌﾗｸﾞ
    agintNendoFlg = Request("hidNendoFlg")
    agintGetudoFlg = Request("hidGetudoFlg")
	'在庫締年月
	agstrShimeYM_Last = Request("hidYM_Shime_Last")
	'在庫ファイル更新可能範囲
	agstrZKanriDate_F = Request("hidZKanriDate_F")
	agstrZKanriDate_T = Request("hidZKanriDate_T")

	aglngRiyuCd			= Request("hidRiyuCd")				'廃棄理由CD
	agstrRiyuNm			= Request("hidRiyuNm")				'廃棄理由名称
	aglngMenuKbn		= Request("hidMenuKbn")				'ﾒﾆｭｰ区分
	aglngMenuCd			= Request("hidMenuCd")				'ﾒﾆｭｰCD
	agstrMenuNm			= Request("hidMenuNm")				'ﾒﾆｭｰ名
'Upd -S- Rev 13.7.9
'	aglngSuryo			= Request("hidSuryo")				'数量
	aglngSuryo			= Replace(Request("hidSuryo"), ",", "")	'数量(カンマを外し)
'Upd -E- Rev 13.7.9
	aglngBaika			= Request("hidBaika")				'売価
	aglngGenka			= Request("hidGenka")				'原価
	agingShinKyuKbn		= Request("hidShinKyuKbn")			'新旧区分（0;共通 1;旧 2;新）
	agingGyoTenKbn  	= Request("hidGyoTenKbn")			'業店区分（0;業態 1;店舗）

'Add -S- Rev 13.7.9
    agstrTanniNm        = Request("hidTanniNm")				'単位名称
	agstrShimeYM_Next   = Format(Dateadd("m", 1, agstrShimeYM_Last & "/01"),"yyyy/mm")
'Add -E- Rev 13.7.9

End sub

function afGetHaikiRiyuM()
'************************************************************************
'*  関数名　　: function afGetHaikiRiyuM() 
'*  版数　　　: 001
'*  機能概要　: 廃棄理由Mデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*  更新履歴  : Rev 12.9.9  新ﾚｼﾋﾟに対応 by tamura
'************************************************************************
    Dim apstrSQL        'SQL文
    Dim xIdx
    Dim xMenuKbn1sonzai
    Dim xMenuKbn2sonzai
	
	afGetHaikiRiyuM = false
	
	apstrSQL = "SELECT 廃棄区分,廃棄理由CD,廃棄理由名称 FROM M_廃棄理由"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd 
	apstrSQL = apstrSQL & " ORDER BY 廃棄区分" 
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngRiyuDataCnt,agstrRiyuDataTbl,False)

	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		Exit Function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetHaikiRiyuM(update.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")
		call asErrorHTML(99)
		Exit Function
	end select
	
	'廃棄理由毎存在チェック
	xMenuKbn1sonzai = 0
	xMenuKbn2sonzai = 0
	
	for xIdx = 0 to ubound(agstrRiyuDataTbl,2)
		select case cint(agstrRiyuDataTbl(0,xIdx))
			case 0
				xMenuKbn1sonzai = 1
			case 1
				xMenuKbn2sonzai = 1
		end select
	next
	
	if xMenuKbn1sonzai = 1 then
		if xMenuKbn2sonzai = 1 then
			Redim agstrMenuKbnDataTbl(1,1)		'ﾒﾆｭｰ区分名保存配列
			agstrMenuKbnDataTbl(0,0) = 0
			agstrMenuKbnDataTbl(1,0) = "メニュー"
			agstrMenuKbnDataTbl(0,1) = 1
			agstrMenuKbnDataTbl(1,1) = "半製品"
			agintMenuKbnDataCnt = 2		        'ﾒﾆｭｰ区分名保存配列・件数
		else
			Redim agstrMenuKbnDataTbl(1,0)		'ﾒﾆｭｰ区分名保存配列
			agstrMenuKbnDataTbl(0,0) = 0
			agstrMenuKbnDataTbl(1,0) = "メニュー"
			agintMenuKbnDataCnt = 1		        'ﾒﾆｭｰ区分名保存配列・件数
		end if
	else
		if xMenuKbn2sonzai = 1 then
			Redim agstrMenuKbnDataTbl(1,0)		'ﾒﾆｭｰ区分名保存配列
			agstrMenuKbnDataTbl(0,0) = 1
			agstrMenuKbnDataTbl(1,0) = "半製品"
			agintMenuKbnDataCnt = 1		        'ﾒﾆｭｰ区分名保存配列・件数
		else
			'来ることはなし
		end if
	end if
	
	call csMoveArray(agstrMenuKbnDataTbl,cgintFirst)					        '配列セット(ﾒﾆｭｰ区分)
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHaikiRiyu"								        '廃棄理由リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHaikiRiyu"									        '廃棄理由リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHaikiRiyu"								        '廃棄理由リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrRiyuDataTbl,cgintSecond)								'配列セット(廃棄理由)
	call csMakeSecondArray(SQL_SUCCESS,aglngRiyuDataCnt,0,0,1,2)				'Java配列セット
	call csChgSecondListValue
	
	afGetHaikiRiyuM = True
	
end function
%>

<%
function afGetGyotaiM()
'************************************************************************
'*  関数名　　: function afGetGyotaiM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のﾒﾆｭｰ部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetGyotaiM = false
	
	'ﾒﾆｭｰ部門ﾏｽﾀからﾃﾞｰﾀ取得
	apstrSQL = "SELECT 業態CD"
	apstrSQL =  apstrSQL & " FROM M_店舗 "
	apstrSQL =  apstrSQL & " WHERE 企業CD = " & aglngKigyoCd 
	apstrSQL =  apstrSQL & " AND 店舗CD = " & aglngTenpoCd

	select case cfGetSearchData(apstrSQL,aglngGyotaiCd,False)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotaiM(update.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")
		call asErrorHTML(99)
		Exit Function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		Exit Function
	case SQL_SUCCESS

	end select
	
	afGetGyotaiM = True
	
End function
%>

<%
'function afExecuteDone()
''************************************************************************
''*  関数名　　: function afExecuteDone()
''*  版数　　　: 001
''*  機能概要　: 実行処理
''*  引数　　　: なし
''*  戻り値　　: True:正常終了,False:異常終了
''*  備考　　　:
''*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by 中本
''************************************************************************
'    Dim apobjCommand            'ｺﾏﾝﾄﾞ
'    Dim apstrSQL                'SQL文
'
'    afExecuteDone=false
'
'    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'    On Error Resume Next
'
'    'DB接続
'    call cfConnectDatabase
'
'    'オブジェクト生成
'    Set apobjCommand = Server.CreateObject ("ADODB.Command")
'
'    'ワーク作成
'    With apobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PG_メニュー廃棄入力更新"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value",3,4)                         '結果戻り値
'        .Parameters.Append .CreateParameter("ExeFlg",3,1,,agintExeFlg)					'実行フラグ【0:登録 1:更新 2:削除】
'        .Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyoCd)                '企業CD
'        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)                '店舗CD
'        .Parameters.Append .CreateParameter("GyotaiCd",3,1,,aglngGyotaiCd)              '業態CD
'        .Parameters.Append .CreateParameter("BumonCd",3,1,,aglngBumonCd)                '部門CD
'        .Parameters.Append .CreateParameter("Haikibi",200,1,10,agstrTaisyobi)			'廃棄年月日
'        .Parameters.Append .CreateParameter("MenuKbn",3,1,,aglngMenuKbn)				'メニュー区分
'        .Parameters.Append .CreateParameter("MenuCd",200,1,14,aglngMenuCd)				'メニューCD
'        .Parameters.Append .CreateParameter("RiyuCd",3,1,,aglngRiyuCd)                  '廃棄理由CD
'        .Parameters.Append .CreateParameter("Suryo",6,1,,aglngSuryo)					'廃棄数量
'        .Parameters.Append .CreateParameter("HaikiGetsudo",200,1,7,agstrTaisyoYM)		'廃棄日の月度
'        .Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))        'ﾕｰｻﾞID
'        .Parameters.Append .CreateParameter("Update",200,1,19,cfSetDatetime())          '更新日付
'
'        Err.number = 0
'
'        '実行
'        .Execute
'
'        If Err.number <> 0 OR .Parameters("Return_Value").value <> 0 Then
'			if (.Parameters("Return_Value").value = 2) or (.Parameters("Return_Value").value = 3) or (.Parameters("Return_Value").value = 4) then
'	            call asErrorHTML(.Parameters("Return_Value").value)
'            else
'	            call asErrorHTML(99)
'			end if
'            Exit Function
'        End If
'
'    End With
'
'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set apobjCommand = Nothing
'
'    afExecuteDone = True
'    
'end function
%>
<%
Private Function afInsert() 
'************************************************************************
'* 関数名　　: afInsert
'* 機能概要　: 登録処理
'* 引数　　　: 
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xMenuTbl(5,0)
Dim xTempRecipeTbl()
Dim xRecipeTbl()
Dim xIdx

	afInsert= False

' Add -S- Rev 13.7.9
	'M_在庫ｺﾝﾄﾛｰﾙの存在チェック
	If afChkZaikoCtrlM() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
' Add -E- Rev 13.7.9

	'G_ﾒﾆｭｰ廃棄F 登録
	if afUpdMenuHaikiF(PCON_INSERT) = false then 
' Add -S- Rev 13.7.9
		'エラーHTML
		Call asErrorHTML(99)
' Add -E- Rev 13.7.9
		Exit Function
	end if

' Add -S- Rev 13.7.9
	'レシピ分解後、G_食材廃棄Fを更新し、自動生産処理を実行
	If afJidouSeisan() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function	
	End If
' Add -E- Rev 13.7.9

' Del -S- Rev 13.7.9
'    'ﾚｼﾋﾟ展開関数の引数用の配列作成 
'    '  (ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品),新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD
'    xMenuTbl(0,0) = Request("hidMenuCd")		'ﾒﾆｭｰCD
'	xMenuTbl(1,0) = Request("hidSuryo")		    '数量
'	xMenuTbl(2,0) = Request("hidMenuKbn")		'ﾒﾆｭｰ区分
'	xMenuTbl(3,0) = Request("hidShinKyuKbn")	'0;共通 1;旧 2;新
'	xMenuTbl(4,0) = aglngGyotaiCd               '業態CD
''	If cstr(Request("hidGyoTenKbn")) = "0" Then '店舗CD
''		'業態ﾒﾆｭｰ使用時
''		xMenuTbl(5,0) = 0  
''	Else
''		'店舗ﾒﾆｭｰ使用時
''		xMenuTbl(5,0) = Request("hidTenpoCd")       
''	End If	
'	xMenuTbl(5,0) = Request("hidTenpoCd")		'店舗CD
'
'	'ﾚｼﾋﾟ展開
'    If cfExpandMenu(Session("wk_ComCD"),xMenuTbl,xTempRecipeTbl) = False Then
'		'エラーHTML
'		Call asErrorHTML(99)
'		Exit Function
'	End If
'
'	'一旦WKに入れて、データを再抽出
'    If afInsWkRecipe(xTempRecipeTbl,xRecipeTbl) = false then
'		Exit Function
'    End If
'
'   	'食材ごとに処理
'   	For xIdx = 0 To ubound(xRecipeTbl,2) 
'	                        
'	    '食材CDが取得されなかったデータは処理なし
'	    If xRecipeTbl(COLR_SYOKUZAICD, xIdx) <> "" Then
'		                            
'	        '在庫F存在チェック、在庫対象期間チェック
'	        If Not afChkZaikoF(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			end If
'		                                
'	        'G_在庫Fがない場合
'	        If apblnZaikoFlg = False Then
'				'→VM_企業店舗食材より単価を取得
'	            If Not afGetSyokuzaiTanka(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'					Exit Function
'				end if
'	        End If
'		                
'	        'G_食材廃棄F 登録
'		    if afUpdSyokuzaiHaikiF(PCON_INSERT,xRecipeTbl(COLR_SYOKUZAICD, xIdx),xRecipeTbl(COLR_SURYO, xIdx)) = False Then 
'				Exit Function
'			End If           
'		                             
'	        'G_在庫F 登録 or 更新
'	        If Not afUpdZaikoF(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			End If                                           
'		    
'	     End If
'		    
'	Next 
' Del -E- Rev 13.7.9
	
	afInsert = True
	
End Function

%>	

<%
Private Function afUpdate() 
'************************************************************************
'* 関数名　　: afUpdate
'* 機能概要　: 更新処理
'* 引数　　　: 
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xMenuTbl(5,0)
Dim xTempRecipeTbl()
Dim xRecipeTbl()
Dim xOldRecipeTbl()
Dim xIdx
Dim xSql
Dim xCnt

	afUpdate= False

' Add -S- Rev 13.7.9
	'M_在庫ｺﾝﾄﾛｰﾙの存在チェック
	If afChkZaikoCtrlM() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
' Add -E- Rev 13.7.9

	'G_ﾒﾆｭｰ廃棄F 更新
	if afUpdMenuHaikiF(PCON_UPDATE) = false then 
' Add -S- Rev 13.7.9
		'エラーHTML
		Call asErrorHTML(99)
' Add -E- Rev 13.7.9
		Exit Function
	end if

' Add -S- Rev 13.7.9
	'前回メニュー廃棄時の食材廃棄、自動生産データを消しこむ
	If afJidouSeisanKeshikomi() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
	
	'レシピ分解後、G_食材廃棄Fを更新し、自動生産処理を実行
	If afJidouSeisan() = False Then	
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
' Add -E- Rev 13.7.9

' Del -S- Rev 13.7.9
'    'ﾚｼﾋﾟ展開関数の引数用の配列作成 
'    '  (ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品),新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD
'    xMenuTbl(0,0) = Request("hidMenuCd")		'ﾒﾆｭｰCD
'	xMenuTbl(1,0) = Request("hidSuryo")		    '数量
'	xMenuTbl(2,0) = Request("hidMenuKbn")		'ﾒﾆｭｰ区分
'	xMenuTbl(3,0) = Request("hidShinKyuKbn")	'0;共通 1;旧 2;新
'	xMenuTbl(4,0) = aglngGyotaiCd               '業態CD
''	If cstr(Request("hidGyoTenKbn")) = "0" Then '店舗CD
''		'業態ﾒﾆｭｰ使用時
''		xMenuTbl(5,0) = 0  
''	Else
''		'店舗ﾒﾆｭｰ使用時
''		xMenuTbl(5,0) = Request("hidTenpoCd")       
''	End If	
'	xMenuTbl(5,0) = Request("hidTenpoCd")		'店舗CD
'	
'	'ﾚｼﾋﾟ展開
'    If cfExpandMenu(Session("wk_ComCD"),xMenuTbl,xTempRecipeTbl) = False Then
'		'エラーHTML
'		Call asErrorHTML(99)
'		Exit Function
'	End If
'
'	'一旦WKに入れて、データを再抽出
'    If afInsWkRecipe(xTempRecipeTbl,xRecipeTbl) = false then
'		Exit Function
'    End If
'
'   	'食材ごとに処理
'   	For xIdx = 0 To ubound(xRecipeTbl,2) 
'	                        
'	    '食材CDが取得されなかったデータは処理なし
'	    If xRecipeTbl(COLR_SYOKUZAICD, xIdx) <> "" Then
'		                            
'	        '在庫F存在チェック、在庫対象期間チェック
'	        If Not afChkZaikoF(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			end If
'		                                
'	        'G_在庫Fがない場合
'	        If apblnZaikoFlg = False Then
'				'→VM_企業店舗食材より単価を取得
'	            If Not afGetSyokuzaiTanka(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'					Exit Function
'				end if
'	        End If
'		                
'	        'G_食材廃棄F 更新（該当食材があれば更新、なければ登録）
'		    if afUpdSyokuzaiHaikiF(PCON_UPDATE,xRecipeTbl(COLR_SYOKUZAICD, xIdx),xRecipeTbl(COLR_SURYO, xIdx)) = False Then 
'				Exit Function
'			End If           
'		                             
'	        'G_在庫F 登録 or 更新
'	        If Not afUpdZaikoF(xRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			End If                                           
'		    
'	     End If
'		    
'	Next 
'		
'	'ﾚｼﾋﾟから外された食材を取得
'	xSql = "SELECT 企業食材CD from G_食材廃棄F "
'	xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
'	xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
'	xSql = xSql & "  AND 部門CD= " & aglngBumonCd
'	xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
'	xSql = xSql & "  AND 廃棄区分= 0 "
'	xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
'	xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
'	xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd
'	xSql = xSql & "  AND 企業食材CD not in ("   '今回ﾚｼﾋﾟ展開されたもの以外の食材を検索
'	For xIdx = 0 To ubound(xRecipeTbl,2) 
'		If xIdx = 0 Then
'			xSql = xSql & "'" & xRecipeTbl(COLR_SYOKUZAICD, xIdx) & "'"
'		Else
'			xSql = xSql & ",'" & xRecipeTbl(COLR_SYOKUZAICD, xIdx) & "'"
'		End If
'	Next 
'	xSql = xSql & "      )"
'
'	Select Case cfMkArraySearchData(xSql,xCnt,xOldRecipeTbl,false) 
'	Case SQL_NG		'ｴﾗｰ
'        call asErrorHTML(99)
'		call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
'        Exit Function
'        
'    Case SQL_SUCCESS     'データ有り
'		
'		'取得した食材分、削除処理を行う
'		For xIdx = 0 To ubound(xOldRecipeTbl,2) 
'		
' 			'在庫F存在チェック、在庫対象期間チェック
'			If Not afChkZaikoF(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			end If
'			                                
'			'G_在庫Fがない場合
'			If apblnZaikoFlg = False Then
'				'→VM_企業店舗食材より単価を取得
'			    If Not afGetSyokuzaiTanka(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'					Exit Function
'				end if
'			End If
'			                
'			'G_食材廃棄F 削除
'			if afUpdSyokuzaiHaikiF(PCON_DELETE,xOldRecipeTbl(COLR_SYOKUZAICD, xIdx),0) = False Then 
'				Exit Function
'			End If           
'			                             
'			'G_在庫F 登録 or 更新
'			If Not afUpdZaikoF(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			End If
'		  
'		Next
'	End Select     
' Del -E- Rev 13.7.9
	
	afUpdate = True
	
End Function

%>	
<%
Private Function afDelete() 
'************************************************************************
'* 関数名　　: afDelete
'* 機能概要　: 削除処理
'* 引数　　　: 
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xOldRecipeTbl()
Dim xIdx
Dim xSql
Dim xCnt

	afDelete= False

' Add -S- Rev 13.7.9
	'M_在庫ｺﾝﾄﾛｰﾙの存在チェック
	If afChkZaikoCtrlM() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
' Add -E- Rev 13.7.9

	'G_ﾒﾆｭｰ廃棄F 更新
	if afUpdMenuHaikiF(PCON_DELETE) = false then 
' Add -S- Rev 13.7.9
		'エラーHTML
		Call asErrorHTML(99)
' Add -E- Rev 13.7.9
		Exit Function
	end if

' Add -S- Rev 13.7.9
	'前回メニュー廃棄時の食材廃棄、自動生産データを消しこむ
	If afJidouSeisanKeshikomi() = False Then
		'エラーHTML
		Call asErrorHTML(99)
		Exit Function
	End If
' Add -E- Rev 13.7.9

' Del -S- Rev 13.7.9
'	'G_食材廃棄Fより削除対象の食材を取得
'	xSql = "SELECT 企業食材CD from G_食材廃棄F "
'	xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
'	xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
'	xSql = xSql & "  AND 部門CD= " & aglngBumonCd
'	xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
'	xSql = xSql & "  AND 廃棄区分= 0 "
'	xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
'	xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
'	xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd
'
'	Select Case cfMkArraySearchData(xSql,xCnt,xOldRecipeTbl,false) 
'	Case SQL_NG		'ｴﾗｰ
'        call asErrorHTML(99)
'		call csOutputLogTxt(err.number, "afDelete(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
'        Exit Function
'        
'    Case SQL_SUCCESS     'データ有り
'
'		'取得した食材分、削除処理を行う
'		For xIdx = 0 To ubound(xOldRecipeTbl,2) 
'		
' 			'在庫F存在チェック、在庫対象期間チェック
'			If Not afChkZaikoF(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			end If
'			                                
'			'G_在庫Fがない場合
'			If apblnZaikoFlg = False Then
'				'→VM_企業店舗食材より単価を取得
'			    If Not afGetSyokuzaiTanka(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'					Exit Function
'				end if
'			End If
'			                
'			'G_食材廃棄F 削除
'			if afUpdSyokuzaiHaikiF(PCON_DELETE,xOldRecipeTbl(COLR_SYOKUZAICD, xIdx),0) = False Then 
'				Exit Function
'			End If           
'			                             
'			'G_在庫F登録・更新
'			If Not afUpdZaikoF(xOldRecipeTbl(COLR_SYOKUZAICD, xIdx)) Then 
'				Exit Function
'			End If
'		  
'		Next
'	End Select     
' Del -E- Rev 13.7.9
		
	afDelete = True
	
End Function

%>
<%
Private Function afInsWkRecipe(ByVal vTempRecipeTbl(),ByRef rRecipeTbl()) 
'************************************************************************
'* 関数名　　: afInsWkRecipe
'* 機能概要　: 一旦WKに入れて、データを再抽出
'* 引数　　　: vTempRecipeTbl (in)  ﾚｼﾋﾟ格納配列
'* 　　　　　: vRecipeTbl     (ont) ﾚｼﾋﾟ格納配列
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
Dim xSql 
Dim xIdx
Dim xCnt

afInsWkRecipe = false

On Error resume next

	'WKにinsert
	for xIdx = 0 to ubound(vTempRecipeTbl,2)
		
		xSql = "insert into WG_ﾚｼﾋﾟ展開 values ("
		xSql = xSql & "'" & Session.SessionID & "', '" & agstrSysDate & "', "
		xSql = xSql & "'" & vTempRecipeTbl(0, xIdx) & "', "
		xSql = xSql & vTempRecipeTbl(1, xIdx) & ", "
		xSql = xSql & vTempRecipeTbl(2, xIdx) & ", "
		xSql = xSql & vTempRecipeTbl(3, xIdx) & ", "
		xSql = xSql & "'" & vTempRecipeTbl(4, xIdx) & "', "
		xSql = xSql & "'" & vTempRecipeTbl(5, xIdx) & "', "
		xSql = xSql & vTempRecipeTbl(6, xIdx) & ", "
		xSql = xSql & vTempRecipeTbl(7, xIdx) & ")"
	
		objConn.Execute xSql
		
		if err<>0 then  'エラー
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsWkRecipe(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
			Exit Function		
		end if 

	next
	
	'データ抽出
	xSql = "select 企業食材CD,"
	xSql = xSql & "round(sum(case when 調理倍率=0 then 0 else 廃棄率込み数量/調理倍率 end),3) "
	xSql = xSql & "from WG_ﾚｼﾋﾟ展開 "
	xSql = xSql & "where SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "  and 作成日時='" & agstrSysDate & "'"
 	xSql = xSql & "group by 企業食材CD"

	Select Case cfMkArraySearchData(xSql,xCnt,rRecipeTbl,false)    
	    Case SQL_DATA_NONE
			call asErrorHTML(9)
			Exit Function	
			
	    Case SQL_NG
			call csOutputLogTxt(err.number, "afInsWkRecipe(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
			call asErrorHTML(99)
			Exit Function	
	end select
	
	
afInsWkRecipe = True	

end function
%>	
<%
Private Function afChkZaikoF(ByVal vSyokuzaiCd) 
'************************************************************************
'* 関数名　　: afChkZaikoF
'* 機能概要　: 在庫F存在チェック、在庫対象期間チェック
'* 引数　　　: vSyokuzaiCd 食材CD
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
Dim xSql  
Dim xCnt
Dim xTemp 
Dim xstrZaikoTbl()             'G_在庫F格納配列
Dim xDateFr
Dim xDateTo

afChkZaikoF = False

On Error resume next

    'G_在庫Fの存在チェック
    
    xSql = "SELECT 年月,当月末最終仕入単価,翌月末最終仕入単価,現移動平均単価 from G_在庫F "
    xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD")
    xSql = xSql & "  AND 店舗CD=" & Request("hidTenpoCd") 
    xSql = xSql & "  AND 部門CD=" & aglngBumonCd
    xSql = xSql & "  AND 企業食材CD='" & vSyokuzaiCd & "'"
    
    Select Case cfMkArraySearchData(xSql,xCnt,xstrZaikoTbl,false)    
    Case SQL_SUCCESS
        apblnZaikoFlg = True      'ﾌﾗｸﾞｾｯﾄ(有)
        
        '翌締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(xstrZaikoTbl(0,0), agstrKessanD, agintGetudoFlg, xDateFr, apstrYokuShimebi)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, apstrYokuShimebi),"yyyy/mm/dd"), agstrKessanD, agintGetudoFlg, xTemp, xDateTo)
        
	    if agstrTaisyobi < xDateFr or agstrTaisyobi > xDateTo then
           
           '在庫対象期間外
           call asErrorHTML(3)
           Exit Function
           
        end if
        
        '単価
		if cint(agstrTankaKeisanKbn) = 0 then
			'単価計算区分=0(最終仕入単価)の場合
			if agstrTaisyobi <= apstrYokuShimebi then
				apintTenpoTanka = xstrZaikoTbl(1,0)  '当月末最終仕入単価
			else
				apintTenpoTanka = xstrZaikoTbl(2,0)  '翌月末最終仕入単価
			end if 
		else
			'単価計算区分=1(月別総平均単価)の場合
			apintTenpoTanka = xstrZaikoTbl(3,0)      '現移動平均単価
		end if
      
    Case SQL_DATA_NONE
        apblnZaikoFlg = False     'ﾌﾗｸﾞｾｯﾄ(無)
        
        if agstrTaisyobi < agstrZKanriDate_F or agstrTaisyobi > agstrZKanriDate_T then
           '在庫対象期間外
           call asErrorHTML(3)
           Exit Function
        end if        
                
    Case SQL_NG
		call csOutputLogTxt(err.number, "afchkZaikoF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
		call asErrorHTML(99)
        Exit Function
        
    End Select

afchkZaikoF= True

end function
%>
<% ' Add -S- Rev 13.7.9
Private Function afChkZaikoCtrlM() 
'************************************************************************
'* 関数名　　: afChkZaikoCtrlM
'* 機能概要　: M_在庫ｺﾝﾄﾛｰﾙ存在チェック
'* 引数　　　: なし
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  
Dim xCnt
Dim xTemp 
Dim xstrZaikoCtrlTbl()             'M_在庫ｺﾝﾄﾛｰﾙ格納配列
Dim xDateFr
Dim xDateTo

afChkZaikoCtrlM = False

On Error resume next

    'M_在庫ｺﾝﾄﾛｰﾙの存在チェック
    
    xSql = "SELECT LEFT(CONVERT(varchar, DATEADD(month, 1, 締年月 + '/01'), 111), 7) FROM M_在庫ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD")
    
    Select Case cfMkArraySearchData(xSql,xCnt,xstrZaikoCtrlTbl,false)    
    Case SQL_SUCCESS
        
        '翌締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(xstrZaikoCtrlTbl(0,0), agstrKessanD, agintGetudoFlg, xDateFr, apstrYokuShimebi)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, apstrYokuShimebi),"yyyy/mm/dd"), agstrKessanD, agintGetudoFlg, xTemp, xDateTo)
        
	    if agstrTaisyobi < xDateFr or agstrTaisyobi > xDateTo then
           
           '在庫対象期間外
           call asErrorHTML(3)
           Exit Function
           
        end if
             
    Case SQL_DATA_NONE
       'M_在庫ｺﾝﾄﾛｰﾙなし
       call asErrorHTML(5)
       Exit Function
                
    Case SQL_NG
		call csOutputLogTxt(err.number, "afChkZaikoCtrlM(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
		call asErrorHTML(99)
        Exit Function
        
    End Select

afChkZaikoCtrlM = True

End function
' Add -E- Rev 13.7.9 %>
<% 'Add -S- Rev 13.7.9
Function afJidouSeisanKeshikomi()
'************************************************************************
'*  関数名　　: Function afJidouSeisanKeshikomi() 
'*  版数　　　: 001
'*  機能概要　: 前回自動生産の消込処理
'*  引数　　　: なし
'*  戻り値　　: 正常 ： True / 異常 ： Flse
'*  備考　　　:
'*  更新履歴　: 2013/07/9 Rev 13.7.9 新規作成 by 福岡
'************************************************************************
	Dim	xIdx
	Dim xSql				' SQL文字列

	Dim xSqlJoinOn			' SQL文字列(JOIN ON)
	Dim xSqlWhereMain		' SQL文字列(WHERE)MAIN
	Dim xSqlWhereSub		' SQL文字列(WHERE)SUB
	Dim xSqlInto			' SQL文字列 INTO
	Dim xSqlSelect			' SQL文字列 SELECT
	Dim xTsukiKbn			' 0:当月 / 1:翌月

	Dim xTmp				' Dummy引数
	Dim xTargetMonth		' 処理対象月(当月/翌月)
	Dim	xResult				' 関数返却値

	Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
	Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
	Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
	Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
	Dim	xJidouDataIn()		' 自動生産データ(入庫)
	Dim	xJidouCntIn			' 自動生産件数  (入庫)
	Dim	xJidouDataOut()		' 自動生産データ(出庫)
	Dim	xJidouCntOut		' 自動生産件数  (出庫)

	Dim xKeyCd				' 存在チェック用CD

	On Error Resume Next
	
	afJidouSeisanKeshikomi = False

	' G_在庫Fの登録・更新時に使用する対象月
	If apstrYokuShimebi >= agstrTaisyobi Then
		xTargetMonth = "当月"
		xTsukiKbn = 0
	Else
		xTargetMonth = "翌月"
		xTsukiKbn = 1
	End If

	' JIDOU 【G_自動生産F_廃棄】のJOIN
	xSqlJoinOn = ""
	xSqlJoinOn = xSqlJoinOn & "      MAIN.企業CD     = JIDOU.企業CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.店舗CD     = JIDOU.店舗CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.部門CD     = JIDOU.部門CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  

	' WHERE【G_自動生産F_廃棄】の基本条件
	xSqlWhereMain = ""
	xSqlWhereMain = xSqlWhereMain & "      JIDOU.企業CD     = "		& aglngKigyoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.店舗CD     = "		& aglngTenpoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.部門CD     = "		& aglngBumonCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄日     = '"	& agstrTaisyobi & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰ区分   = "		& aglngMenuKbn
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄理由CD = "		& aglngRiyuCd

	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	' ■  前回廃棄時の自動生産データを消し込み
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

	' ■ G_生産入庫Fの消し込み
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分 = 1 "	'1(入庫)

	If cfUpdateSeisanNyuukoF(G_CON_EXEC_HAIK, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function

	' ■ G_出庫Fの消し込み
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分  = 2 "	'2(出庫)
'	xSqlWhereSub = xSqlWhereSub & " AND MAIN.出庫区分 = 2 "	'2(生産出庫)

	If cfUpdateSyukkoF(G_CON_EXEC_HAIK, "-", agstrSysDate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
	
	' ■ G_在庫Fの消し込み

	'------------------------------
	'入出庫区分： 1(入庫) 
	'------------------------------
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分 = 1 "	'1(入庫)
	
	If cfUpdateZaikoF(G_CON_EXEC_HAIK, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
					aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xTsukiKbn) = False Then Exit Function

	'------------------------------
	'入出庫区分： 2(出庫) 
	'------------------------------
	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分       = 2 "	'2(出庫)
	
	If cfUpdateZaikoF(G_CON_EXEC_HAIK, "-", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
					aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xTsukiKbn) = False Then Exit Function

	'------------------------------
	'≪前回食材廃棄データ≫
	'------------------------------
	xSql = ""
	xSql = xSql & "UPDATE G_在庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  "	& xTargetMonth	& "棚卸出庫数   = " & xTargetMonth & "棚卸出庫数   + CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= SUB.廃棄日 THEN 数量 ELSE 0 END"
	xSql = xSql & ", "	& xTargetMonth	& "棚卸出庫金額 = " & xTargetMonth & "棚卸出庫金額 + CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= SUB.廃棄日 THEN 金額 ELSE 0 END"
	xSql = xSql & ",                       現在庫数     =                     現在庫数     + CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') <  SUB.廃棄日 THEN 数量 ELSE 0 END"	
	xSql = xSql & ",                       現在庫金額   =                     現在庫金額   + CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') <  SUB.廃棄日 THEN 金額 ELSE 0 END"
	xSql = xSql & ", "	& xTargetMonth	& "ﾒﾆｭｰ廃棄数   = " & xTargetMonth & "ﾒﾆｭｰ廃棄数   - 数量"
	xSql = xSql & ", "	& xTargetMonth	& "ﾒﾆｭｰ廃棄金額 = " & xTargetMonth & "ﾒﾆｭｰ廃棄金額 - 金額"
	xSql = xSql & ", ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & ", 更新日付 = '" & agstrSysDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "      G_在庫F MAIN "
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & "( SELECT"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 廃棄日"
	xSql = xSql & "  , ﾒﾆｭｰCD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & "  , ISNULL(廃棄数量, 0) AS 数量"
	xSql = xSql & "  , ISNULL(廃棄金額, 0) AS 金額"
	xSql = xSql & "  FROM"
	xSql = xSql & "    G_食材廃棄F	"
	xSql = xSql & "  WHERE 企業CD     = "	& aglngKigyoCd
	xSql = xSql & "    AND 店舗CD     = "	& aglngTenpoCd
	xSql = xSql & "    AND 部門CD     = "	& aglngBumonCd
	xSql = xSql & "    AND 廃棄日     ='"	& agstrTaisyobi & "'"
	xSql = xSql & "    AND 廃棄区分   = 0"
	xSql = xSql & "    AND ﾒﾆｭｰ区分   = "	& aglngMenuKbn
	xSql = xSql & "    AND ﾒﾆｭｰCD     ='"	& aglngMenuCd & "'"
	xSql = xSql & "    AND 廃棄理由CD = "	& aglngRiyuCd
	xSql = xSql & ") SUB"
	xSql = xSql & "  ON  MAIN.企業CD     = SUB.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SUB.店舗CD "  
	xSql = xSql & "  AND MAIN.部門CD     = SUB.部門CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = SUB.企業食材CD "  
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & "( SELECT"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & "  , MAX(年月日) AS 棚卸最大年月日"
	xSql = xSql & "  FROM"
	xSql = xSql & "    G_棚卸F	"
	xSql = xSql & "  WHERE 企業CD     = "	& aglngKigyoCd
	xSql = xSql & "    AND 店舗CD     = "	& aglngTenpoCd
	xSql = xSql & "    AND 部門CD     = "	& aglngBumonCd
	xSql = xSql & "  GROUP BY"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & ") TANA"
	xSql = xSql & "  ON  MAIN.企業CD     = TANA.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = TANA.店舗CD "  
	xSql = xSql & "  AND MAIN.部門CD     = TANA.部門CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = TANA.企業食材CD "  
	xSql = xSql & "WHERE MAIN.企業CD = "	& aglngKigyoCd
	xSql = xSql & "  AND MAIN.店舗CD = "	& aglngTenpoCd
	xSql = xSql & "  AND MAIN.部門CD = "	& aglngBumonCd
	xSql = xSql & "  AND SUB.ﾒﾆｭｰCD = '" & aglngMenuCd & "'"  
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(err.number, "afJidouSeisan(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if

	' ■ G_自動生産F_廃棄の削除
	If cfDeleteJidouSeisanF(G_CON_EXEC_HAIK, xSqlWhereMain) = False Then Exit Function

	' ■ G_食材廃棄Fの削除
	xSql = ""
	xSql = xSql & "DELETE FROM G_食材廃棄F "
	xSql = xSql & "WHERE 企業CD     = "		& aglngKigyoCd
	xSql = xSql & "  AND 店舗CD     = "		& aglngTenpoCd
	xSql = xSql & "  AND 部門CD     = "		& aglngBumonCd
	xSql = xSql & "  AND 廃棄日     = '"	& agstrTaisyobi & "'"
	xSql = xSql & "  AND ﾒﾆｭｰ区分   = "		& aglngMenuKbn
	xSql = xSql & "  AND ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
	xSql = xSql & "  AND 廃棄理由CD = '"	& aglngRiyuCd & "'"
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(err.number, "afJidouSeisan(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf030")
	   exit function
	end if

	afJidouSeisanKeshikomi = True
	
End Function
 'Add -E- Rev 13.7.9 %>
<% 'Add -S- Rev 13.7.9
Private Function afGetSyokuzaiM(ByRef rSyokuzaiM) 
'************************************************************************
'* 関数名　　: afChkSyokuzaiM
'* 機能概要　: M_企業食材より半製品のマスタ情報を取得する
'* 引数　　　: なし
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  
Dim xCnt
Dim xTemp 
Dim xarrSYokuzaiM()             'M_企業食材格納配列
Dim xDateFr
Dim xDateTo

afGetSyokuzaiM = False

On Error resume next

    'M_企業食材データの取得
    
    xSql = "SELECT ロス管理対象区分, 配送部門CD, 配送区分 FROM M_企業食材 "
    xSql = xSql & "WHERE 企業CD     = " & Session("wk_ComCD")
    xSql = xSql & "  AND 企業食材CD = '" & aglngMenuCd & "'"
    
    Select Case cfMkArraySearchData(xSql,xCnt,rSyokuzaiM,false)    
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
       'M_企業食材なし
       call asErrorHTML(6)
       Exit Function
                
    Case SQL_NG
		call csOutputLogTxt(err.number, "afGetSyokuzaiM(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
		call asErrorHTML(99)
        Exit Function
        
    End Select

afGetSyokuzaiM = True

End function
%>

<% ' Add -S- Rev 13.7.9
Private Function afJidouSeisan() 
'************************************************************************
'* 関数名　　: afJidouSeisan
'* 機能概要　: G_食材廃棄Fの登録
'* 引数　　　: なし
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  
Dim xCnt  
Dim xIdx
Dim xSyokuzaiM()	'M_企業食材情報
Dim xTenpoKbn		'店舗区分
Dim xFlgBunkai		'レシピ分解実行フラグ
Dim xFlgSeisan		'自動生産実行フラグ
Dim xRecipeData()	'レシピ分解情報
Dim xRecipeCnt		'レシピ分解件数
Dim xTableNm		'レシピ展開テーブル名
Dim xSyokuzaiCdNm	'レシピ展開テーブルの企業食材CDカラム名
Dim xKeyCd			' 存在チェック用CD
Dim xResult

Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
Dim	xJidouDataIn()		' 自動生産データ(入庫)
Dim	xJidouCntIn			' 自動生産件数  (入庫)
Dim	xJidouDataOut()		' 自動生産データ(出庫)
Dim	xJidouCntOut		' 自動生産件数  (出庫)
Dim xTargetMonth		' 処理対象月(当月/翌月)
Dim	xHaikiData()		' 食材廃棄データ
Dim	xHaikiCnt			' 食材廃棄件数

Dim xSqlJoinOn			' SQL文字列(JOIN ON)
Dim xSqlWhereMain		' SQL文字列(WHERE)MAIN
Dim xSqlWhereSub		' SQL文字列(WHERE)SUB
Dim xSqlInto			' SQL文字列 INTO
Dim xSqlSelect			' SQL文字列 SELECT
Dim xTsukiKbn			' 0:当月 / 1:翌月
Dim xRecipeKbn			' 1:半製品 / 2:メニュー
Dim xHaisoBumonSet		' 配送部門設定
Dim xSyukoKbn			' 自動生産出庫 Or 自動生産出庫 + 出庫

afJidouSeisan = False

On Error resume next
	
	xFlgBunkai = False	'レシピ分解実行フラグOFF
	xFlgSeisan = False	'自動生産実行フラグOFF

	' 半製品廃棄の場合
	If CInt(aglngMenuKbn) = 1 Then
		' 企業食材情報の取得
		If afGetSyokuzaiM(xSyokuzaiM) = False Then Exit Function

		' 店舗区分の取得
		If cfGetTenpoKbn(aglngKigyoCd, aglngTenpoCd, xTenpoKbn) = False Then Exit Function

		' 店舗区分が2(配送部門)の場合
		If CInt(xTenpoKbn) = 2 Then
			' ロス管理対象区分が0(対象外)の場合
			If CInt(xSyokuzaiM(0, 0)) = 0 Then
				xFlgBunkai = True	'レシピ分解実行フラグON
			End If
		' 店舗区分が2(配送部門)以外の場合・・・0(店舗) Or 2(本部)
		Else
			' ロス管理対象区分が0(対象外)、かつ配送部門CDが0、かつ配送区分が0(特定配送部門)の場合
			If CInt(xSyokuzaiM(0, 0)) = 0 And CInt(xSyokuzaiM(1, 0)) = 0 And CInt(xSyokuzaiM(2, 0)) = 0Then
				xFlgBunkai = True	'レシピ分解実行フラグON
			End If		
		End If

		' 店舗区分が2(配送部門)の場合
		If CInt(xTenpoKbn) = 2 Then
			' ロス管理対象区分が2(対象（廃棄ロスのみ）)の場合
			If CInt(xSyokuzaiM(0, 0)) = 2 Then
				xFlgSeisan = True	'自動生産実行フラグON
			End If
		' 店舗区分が2(配送部門)以外の場合・・・0(店舗) Or 2(本部)
		Else
			' ロス管理対象区分が0(対象外)、かつ配送部門CDが0、かつ配送区分が0(特定配送部門)の場合
			If CInt(xSyokuzaiM(0, 0)) = 2 And CInt(xSyokuzaiM(1, 0)) = 0 And CInt(xSyokuzaiM(2, 0)) = 0Then
				xFlgSeisan = True	'自動生産実行フラグON
			End If		
		End If
	End If

	' メニュー廃棄の場合
	If CInt(aglngMenuKbn) = 0 Then
		' ■ メニューのレシピ展開処理を実行
		If cfEsecExpandRecipe(G_CON_RECIPE_MENU, agstrSysDate, aglngKigyoCd, aglngTenpoCd, aglngGyotaiCd, aglngMenuCd) = False Then Exit Function

		' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
		If cfLockRecipe(G_CON_RECIPE_MENU, aglngKigyoCd, aglngTenpoCd, aglngMenuCd, agstrTaisyobi) = False Then Exit Function

	' 半製品廃棄の場合
	Else
		' ■ 半製品のレシピ展開処理を実行
		If cfEsecExpandRecipe(G_CON_RECIPE_HANS, agstrSysDate, aglngKigyoCd, aglngTenpoCd, 0, aglngMenuCd) = False Then Exit Function

		' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
		If cfLockRecipe(G_CON_RECIPE_HANS, aglngKigyoCd, aglngTenpoCd, aglngMenuCd, agstrTaisyobi) = False Then Exit Function
	End If

	'メニュー区分が0(メニュー廃棄)の場合
	If CInt(aglngMenuKbn) = 0 Then
		xTableNm = "TMP_レシピ展開_メニュー"
		xSyokuzaiCdNm = "メニューCD"
	'メニュー区分が0(半製品廃棄)の場合
	Else
		xTableNm = "TMP_レシピ展開_半製品"
		xSyokuzaiCdNm = "半製品企業食材CD"
	End If

	'メニュー区分が0(メニュー廃棄)の場合
	If CInt(aglngMenuKbn) = 0 Then
		xRecipeKbn = G_CON_RECIPE_MENU
	'メニュー区分が0(半製品廃棄)の場合
	Else
		xRecipeKbn = G_CON_RECIPE_HANS
	End If

	xSqlInto = ""
	xSqlSelect = ""
	xSqlInto = xSqlInto & ", 店舗CD " 
	xSqlSelect = xSqlSelect & ", "	& aglngTenpoCd
	xSqlInto = xSqlInto & ", 部門CD "
	xSqlSelect = xSqlSelect & ", "	& aglngBumonCd
	xSqlInto = xSqlInto & ", 廃棄日 "
	xSqlSelect = xSqlSelect & ",'"	& agstrTaisyobi & "'"
	xSqlInto = xSqlInto & ", 廃棄区分 "
	xSqlSelect = xSqlSelect & ", 0"	'固定値：0(メニュー廃棄)
	xSqlInto = xSqlInto & ", ﾒﾆｭｰ区分 "
	xSqlSelect = xSqlSelect & ", "	& aglngMenuKbn
	xSqlInto = xSqlInto & ", ﾒﾆｭｰCD "
	xSqlSelect = xSqlSelect & ",'"	& aglngMenuCd & "'"
	xSqlInto = xSqlInto & ", 廃棄理由CD "
	xSqlSelect = xSqlSelect & ", "	& aglngRiyuCd

	' WHERE【G_食材廃棄F】の基本条件
	xSqlWhereMain = ""
	xSqlWhereMain = xSqlWhereMain & "      JIDOU.企業CD     = "		& aglngKigyoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.店舗CD     = "		& aglngTenpoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.部門CD     = "		& aglngBumonCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄日     = '"	& agstrTaisyobi & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄区分   = 0 "
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰ区分   = "		& aglngMenuKbn
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄理由CD = "		& aglngRiyuCd

	' 半製品廃棄、かつレシピ分解対象外の場合
	If CInt(aglngMenuKbn) = 1 And xFlgBunkai = False Then

		' 配送部門CDが0以外、もしくは配送区分が1(特定配送部門)の場合
		If  CInt(xSyokuzaiM(1, 0)) <> 0 Or CInt(xSyokuzaiM(2, 0)) <> 0 Then
			xHaisoBumonSet = 1	'配送部門設定=1
		Else
			xHaisoBumonSet = 0	'配送部門設定=0		
		End If		

		' G_在庫Fの存在チェック
		xKeyCd = ""
		If cfChkTankaSetZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, agstrShimeYM_Next, xKeyCd) = False Then Exit Function
	
		' 手動半製品、かつ在庫が存在する場合
		If (CInt(xSyokuzaiM(0, 0)) = 1 Or CInt(xHaisoBumonSet) = 1) And xKeyCd <> "" Then
			If cfCreateJidouSeisanFFromZaiko(G_CON_EXEC_SHAI, 9, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
									aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, "", 0) = False Then Exit Function
		' 配送部門設定=1(設定あり)の場合
		ElseIf CInt(xHaisoBumonSet) = 1 Then
			If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_SHAI, 9, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
											agstrTaisyobi, aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, aglngMenuCd, 1, xHaisoBumonSet) = False Then Exit Function						
		Else
			If cfCreateJidouSeisanF(G_CON_EXEC_SHAI, G_CON_RECIPE_HANS, 9, _
									agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
									aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, aglngMenuCd, "", 0, 0, 0, 0) = False Then Exit Function
		End If
	'上記以外（メニュー廃棄またはレシピ分解対象）の場合
	Else
		'廃棄対象をレシピ分解したデータから≪レシピ分解廃棄対象食材≫の一覧を取得する
		If cfGetTmpRecipe(xRecipeKbn, G_CON_SYUKO, aglngKigyoCd, aglngTenpoCd, _
						agstrTaisyobi , aglngMenuCd, xRecipeCnt, xRecipeData) = False Then Exit Function
	
		'▽▽▽ 取得した≪レシピ分解廃棄対象食材≫毎にループ ここから ▽▽▽
		If xRecipeCnt > 0 Then
			For xIdx = 0 To Ubound(xRecipeData, 2)

				xKeyCd = ""
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & " JIDOU.企業食材CD = '"	& xRecipeData(G_CON_RECDATA_SYKZCD, xIdx) & "'"

				If cfChkJidouSeisanF(G_CON_EXEC_SHAI, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then Exit Function

				' 存在チェックでデータがある場合、入庫数量、金額を加算する
				If xKeyCd <> "" Then
					If cfUpdateJidouSeisanF(G_CON_EXEC_SHAI, agstrSysDate, xSqlWhereMain, xSqlWhereSub, _
											xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), aglngSuryo) = False Then Exit Function
				Else
					' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfChkTankaSetZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), agstrShimeYM_Next, xKeyCd) = False Then Exit Function

					' 食材の場合
					If CInt(xRecipeData(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
						If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_SHAI, 9, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
														agstrTaisyobi, aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
					' 半製品の場合
					Else
						' 手動半製品、かつ在庫が存在する場合
						If (CInt(xRecipeData(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CInt(xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
	
							If cfCreateJidouSeisanFFromZaiko(G_CON_EXEC_SHAI, 9, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
												aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
						' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
						ElseIf CInt(xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CInt(xRecipeData(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
							If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_SHAI, 9, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
															agstrTaisyobi, aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function						
						Else
							'≪レシピ分解廃棄対象食材≫の廃棄データを『G_食材廃棄F』に登録する
							If cfCreateJidouSeisanF(G_CON_EXEC_SHAI, xRecipeKbn, 9, _
													agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
													aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, _
													aglngMenuCd, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), _
													xRecipeData(G_CON_RECDATA_KAISOU, xIdx), xRecipeData(G_CON_RECDATA_JOUI_1, xIdx), _
													xRecipeData(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
						End If
					End If
				End If
			Next
		End If

	End If

	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■	
	' メニュー・半製品廃棄に伴う自動生産処理を実行する
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■	
	
	' JIDOU 【G_自動生産F_廃棄】のJOIN
	xSqlJoinOn = ""
	xSqlJoinOn = xSqlJoinOn & "      MAIN.企業CD     = JIDOU.企業CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.店舗CD     = JIDOU.店舗CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.部門CD     = JIDOU.部門CD "  
	xSqlJoinOn = xSqlJoinOn & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  

	' WHERE【G_自動生産F_廃棄】の基本条件
	xSqlWhereMain = ""
	xSqlWhereMain = xSqlWhereMain & "      JIDOU.企業CD     = "		& aglngKigyoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.店舗CD     = "		& aglngTenpoCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.部門CD     = "		& aglngBumonCd
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄日     = '"	& agstrTaisyobi & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰ区分   = "		& aglngMenuKbn
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
	xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.廃棄理由CD = "		& aglngRiyuCd

	' G_在庫Fの登録・更新時に使用する対象月
	If apstrYokuShimebi >= agstrTaisyobi Then
		xTargetMonth = "当月"
		xTsukiKbn = 0
	Else
		xTargetMonth = "翌月"
		xTsukiKbn = 1
	End If

	xSqlInto = ""
	xSqlSelect = ""
	xSqlInto = xSqlInto & ", 店舗CD " 
	xSqlSelect = xSqlSelect & ", "	& aglngTenpoCd
	xSqlInto = xSqlInto & ", 部門CD "
	xSqlSelect = xSqlSelect & ", "	& aglngBumonCd
	xSqlInto = xSqlInto & ", 廃棄日 "
	xSqlSelect = xSqlSelect & ",'"	& agstrTaisyobi & "'"
	xSqlInto = xSqlInto & ", ﾒﾆｭｰ区分 "
	xSqlSelect = xSqlSelect & ", "	& aglngMenuKbn
	xSqlInto = xSqlInto & ", ﾒﾆｭｰCD "
	xSqlSelect = xSqlSelect & ",'"	& aglngMenuCd & "'"
	xSqlInto = xSqlInto & ", 廃棄理由CD "
	xSqlSelect = xSqlSelect & ","	& aglngRiyuCd

	' 半製品廃棄かつ、自動生産対象の場合
	If CInt(aglngMenuKbn) = 1 And xFlgSeisan = True Then
		' 廃棄対象半製品の自動生産入庫データをG_自動生産F_廃棄に登録

		If cfCreateJidouSeisanF(G_CON_EXEC_HAIK, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, _
								agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
								aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, aglngMenuCd, "", 0, 0, 0, 0) = False Then Exit Function
	End If

	' 半製品廃棄で、自動生産対象でない場合以外に以下の処理を行う
	If Not (CInt(aglngMenuKbn) = 1 And xFlgSeisan = False And xFlgBunkai = False) Then
	
		' メニュー廃棄に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
		xRendoCntIn = 0

		If cfGetTmpRecipe(xRecipeKbn, G_CON_INOUT_NYUK, aglngKigyoCd, aglngTenpoCd, _
						agstrTaisyobi , aglngMenuCd, xRendoCntIn, xRendoDataIn) = False Then Exit Function

		' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
		If xRendoCntIn > 0 Then
			For xIdx = 0 To Ubound(xRendoDataIn, 2)

				xKeyCd = ""
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"

				If cfChkJidouSeisanF(G_CON_EXEC_HAIK, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then Exit Function

				' 存在チェックでデータがある場合、入庫数量、金額を加算する
				If xKeyCd <> "" Then
					If cfUpdateJidouSeisanF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub, _
											xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), aglngSuryo) = False Then Exit Function

				' 存在チェックでデータがない場合、データを新規登録する
				Else
					If cfCreateJidouSeisanF(G_CON_EXEC_HAIK, xRecipeKbn, G_CON_INOUT_NYUK, _
											agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
											aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, _
											aglngMenuCd, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), _
											xRendoDataIn(G_CON_RECDATA_KAISOU, xIdx), xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdx), _
											xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
				End If
	
			Next
		End If
		' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△


		' ■ ≪廃棄対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
		' 　 ≪自動生産出庫食材≫の一覧として取得する
		xRendoCntOut = 0
		
		' 廃棄対象が自動生産対象の場合
		If xFlgSeisan = True Then
			xSyukoKbn = G_CON_SYUKO_SYUK	'自動生産出庫 + 出庫
		Else
			xSyukoKbn = G_CON_INOUT_SYUK	'自動生産出庫
		End If
		
		If cfGetTmpRecipe(xRecipeKbn, xSyukoKbn, aglngKigyoCd, aglngTenpoCd, _
						agstrTaisyobi , aglngMenuCd, xRendoCntOut, xRendoDataOut) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽
		If xRendoCntOut > 0 Then
			For xIdx = 0 To Ubound(xRendoDataOut, 2)
				xKeyCd = ""
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"

				If cfChkJidouSeisanF(G_CON_EXEC_HAIK, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then Exit Function
			
				' 存在チェックでデータがある場合、出庫数量、金額を加算する
				If xKeyCd <> "" Then				
					If cfUpdateJidouSeisanF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub, _
											xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), aglngSuryo) = False Then Exit Function
				' 存在チェックでデータがない場合、データを新規登録する
				Else

				' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfChkTankaSetZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), agstrShimeYM_Next, xKeyCd) = False Then Exit Function

					' 食材の場合
					If CInt(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
						If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
												agstrTaisyobi, aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
					' 半製品の場合
					Else
						' 手動半製品、かつ在庫が存在する場合
						If (CInt(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
							If cfCreateJidouSeisanFFromZaiko(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
													aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
						' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
						ElseIf CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CInt(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
							If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
													agstrTaisyobi, aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, aglngMenuCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function				
						Else
							If cfCreateJidouSeisanF(G_CON_EXEC_HAIK, xRecipeKbn, G_CON_INOUT_SYUK, _
													agstrSysDate, xSqlInto, xSqlSelect, agstrTaisyoYM, _
													aglngSuryo, aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, _
													aglngMenuCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), _
													xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx), _
													xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdx)) = False Then

								Exit Function
							End If
						End If
					End If
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫食材≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産入庫データを元にG_生産入庫Fを登録する

		' 自動生産入庫データの取得
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "		'1(入庫)

		xJidouCntIn = 0
		If cfSelectJidouSeisanF(G_CON_EXEC_HAIK, xSqlWhereMain, xSqlWhereSub, xJidouDataIn, xJidouCntIn) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntIn > 0 Then
			For xIdx = 0 To Ubound(xJidouDataIn, 2)
				' G_生産入庫Fの存在チェック
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

				' G_生産入庫Fの存在チェック
				xKeyCd = ""
				If cfChkSeisanNyuukoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
		
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfUpdateSeisanNyuukoF(G_CON_EXEC_HAIK, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfCreateSeisanNyuukoF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産出庫データを元にG_出庫Fを登録する

		' 自動生産出庫データの取得
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)

		xJidouCntOut = 0

		If cfSelectJidouSeisanF(G_CON_EXEC_HAIK, xSqlWhereMain, xSqlWhereSub, xJidouDataOut, xJidouCntOut) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntOut > 0 Then
			For xIdx = 0 To Ubound(xJidouDataOut, 2)
		
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD
		
				' G_出庫Fの存在チェック
				xKeyCd = ""
				If cfChkSyukkooF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, agstrTaisyobi, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfUpdateSyukkoF(G_CON_EXEC_HAIK, "+", agstrSysDate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfCreateSyukkoF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

		' ○入庫

		' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntIn > 0 Then
			For xIdx = 0 To Ubound(xJidouDataIn, 2)
				'------------------------------
				'入出庫区分： 1(入庫) 
				'------------------------------
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

				' G_在庫Fの存在チェック
				xKeyCd = ""
				If cfChkZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

				' G_在庫Fの存在チェック
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfUpdateZaikoF(G_CON_EXEC_HAIK, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
							aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xTsukiKbn) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfCreateZaikoF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub, agstrShimeYM_Next, xTsukiKbn, G_CON_INOUT_NYUK) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

		' ○出庫

		' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntOut > 0 Then
			For xIdx = 0 To Ubound(xJidouDataOut, 2)
				'------------------------------
				'入出庫区分： 2(出庫) 
				'------------------------------
				xSqlWhereSub = ""
				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

				' G_在庫Fの存在チェック
				xKeyCd = ""
				If cfChkZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfUpdateZaikoF(G_CON_EXEC_HAIK, "+", agstrSysDate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
							aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xTsukiKbn) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfCreateZaikoF(G_CON_EXEC_HAIK, agstrSysDate, xSqlWhereMain, xSqlWhereSub, agstrShimeYM_Next, xTsukiKbn, G_CON_INOUT_SYUK) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△
	End If

	' G_食材廃棄Fに登録された食材廃棄データをG_出庫Fを登録する

	' G_食材廃棄Fデータの取得
	xHaikiCnt = 0

	xSqlWhereSub = ""
	xSqlWhereSub = xSqlWhereSub & "      JIDOU.廃棄区分 = 0 "	'
	
	If cfSelectJidouSeisanF(G_CON_EXEC_SHAI, xSqlWhereMain, xSqlWhereSub, xHaikiData, xHaikiCnt) = False Then Exit Function

	' ○食材廃棄

	' ▽▽▽ 取得した≪食材廃棄データ≫毎にループ ここから ▽▽▽
	If xHaikiCnt > 0 Then
		For xIdx = 0 To Ubound(xHaikiData, 2)

			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfChkZaikoF(aglngKigyoCd, aglngTenpoCd, aglngBumonCd, xHaikiData(0, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				xSql = ""
				xSql = xSql & "UPDATE G_在庫F "
				xSql = xSql & "SET "
				xSql = xSql & "  " & xTargetMonth & "棚卸出庫数   = "  & xTargetMonth & "棚卸出庫数   - CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= SUB.廃棄日 THEN SUB.廃棄数量 ELSE 0 END "
				xSql = xSql & ", " & xTargetMonth & "棚卸出庫金額 = "  & xTargetMonth & "棚卸出庫金額 - CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= SUB.廃棄日 THEN SUB.廃棄金額 ELSE 0 END "
				xSql = xSql & ", 現在庫数   = 現在庫数   - CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') < SUB.廃棄日 THEN SUB.廃棄数量 ELSE 0 END "
				xSql = xSql & ", 現在庫金額 = 現在庫金額 - CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') < SUB.廃棄日 THEN SUB.廃棄金額 ELSE 0 END "
				xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄数   = "  & xTargetMonth & "ﾒﾆｭｰ廃棄数   + SUB.廃棄数量 "
				xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄金額 = "  & xTargetMonth & "ﾒﾆｭｰ廃棄金額 + SUB.廃棄金額 "
		        xSql = xSql & ", ﾕｰｻﾞID ='" & Session("LogonID") & "' "
		        xSql = xSql & ", 更新日付 ='" & agstrSysDate & "' "
				xSql = xSql & "FROM "
				xSql = xSql & "  G_在庫F MAIN "
				xSql = xSql & "INNER JOIN "
				xSql = xSql & "  G_食材廃棄F SUB "
				xSql = xSql & "   ON MAIN.企業CD     = SUB.企業CD "
				xSql = xSql & "  AND MAIN.店舗CD     = SUB.店舗CD "
				xSql = xSql & "  AND MAIN.部門CD     = SUB.部門CD "
				xSql = xSql & "  AND MAIN.企業食材CD = SUB.企業食材CD "
				xSql = xSql & "LEFT JOIN"
				xSql = xSql & "( SELECT"
				xSql = xSql & "    企業CD"
				xSql = xSql & "  , 店舗CD"
				xSql = xSql & "  , 部門CD"
				xSql = xSql & "  , 企業食材CD"
				xSql = xSql & "  , MAX(年月日) AS 棚卸最大年月日"
				xSql = xSql & "  FROM"
				xSql = xSql & "    G_棚卸F	"
				xSql = xSql & "  WHERE 企業CD     = "	& aglngKigyoCd
				xSql = xSql & "    AND 店舗CD     = "	& aglngTenpoCd
				xSql = xSql & "    AND 部門CD     = "	& aglngBumonCd
				xSql = xSql & "  GROUP BY"
				xSql = xSql & "    企業CD"
				xSql = xSql & "  , 店舗CD"
				xSql = xSql & "  , 部門CD"
				xSql = xSql & "  , 企業食材CD"
				xSql = xSql & ") TANA"
				xSql = xSql & "  ON  MAIN.企業CD     = TANA.企業CD "  
				xSql = xSql & "  AND MAIN.店舗CD     = TANA.店舗CD "  
				xSql = xSql & "  AND MAIN.部門CD     = TANA.部門CD "  
				xSql = xSql & "  AND MAIN.企業食材CD = TANA.企業食材CD "  
				xSql = xSql & "WHERE SUB.企業CD     = "		& aglngKigyoCd
				xSql = xSql & "  AND SUB.店舗CD     = "		& aglngTenpoCd
				xSql = xSql & "  AND SUB.部門CD     = "		& aglngBumonCd
				xSql = xSql & "  AND SUB.廃棄日     = '"	& agstrTaisyobi & "'"
				xSql = xSql & "  AND SUB.廃棄区分   = 0 "
				xSql = xSql & "  AND SUB.ﾒﾆｭｰ区分   = "		& aglngMenuKbn
				xSql = xSql & "  AND SUB.ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
				xSql = xSql & "  AND SUB.企業食材CD = '"	& xHaikiData(0, xIdx) & "'"	' 企業食材CD
				xSql = xSql & "  AND SUB.廃棄理由CD = "		& aglngRiyuCd
			' データが無い場合は登録を行う
			Else
				xSql = ""
				xSql = xSql & "INSERT INTO G_在庫F ( "
				xSql = xSql & "  企業CD " 
				xSql = xSql & ", 店舗CD " 
				xSql = xSql & ", 部門CD "
				xSql = xSql & ", 企業食材CD "
				xSql = xSql & ", 年月 "
				xSql = xSql & ", 現在庫数 "
				xSql = xSql & ", 現在庫金額 "
				xSql = xSql & ", 現移動平均単価 "
				xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄数 "
				xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄金額 "
            	xSql = xSql & ", 当月末最終仕入単価 "
            	xSql = xSql & ", 当月末本部最終仕入単価 "
	            xSql = xSql & ", 翌月末最終仕入単価 "
	            xSql = xSql & ", 翌月末本部最終仕入単価 "
				xSql = xSql & ", ﾕｰｻﾞID "
				xSql = xSql & ", 更新日付 "
				xSql = xSql & ") " 
				xSql = xSql & "SELECT " 
				xSql = xSql & "  企業CD " 
				xSql = xSql & ", 店舗CD "
				xSql = xSql & ", 部門CD "
				xSql = xSql & ", 企業食材CD "
				xSql = xSql & ", '" & agstrShimeYM_Next & "'"
				xSql = xSql & ", -1*廃棄数量 " 
				xSql = xSql & ", -1*廃棄金額 "
				xSql = xSql & ", 廃棄単価 "
				xSql = xSql & ", 廃棄数量 " 
				xSql = xSql & ", 廃棄金額 "
				xSql = xSql & ", 廃棄単価 " '当月末最終仕入単価
				xSql = xSql & ", 廃棄単価 " '当月末本部最終仕入単価
				xSql = xSql & ", 廃棄単価 " '翌月末最終仕入単価
				xSql = xSql & ", 廃棄単価 " '翌月末本部最終仕入単価 
				xSql = xSql & ", '" & Session("LogonID") & "' "
				xSql = xSql & ", '" & agstrSysDate & "' "
				xSql = xSql & "FROM "
				xSql = xSql & "  G_食材廃棄F "
				xSql = xSql & "WHERE 企業CD     = "		& aglngKigyoCd
				xSql = xSql & "  AND 店舗CD     = "		& aglngTenpoCd
				xSql = xSql & "  AND 部門CD     = "		& aglngBumonCd
				xSql = xSql & "  AND 廃棄日     = '"	& agstrTaisyobi & "'"
				xSql = xSql & "  AND 廃棄区分   = 0 "
				xSql = xSql & "  AND ﾒﾆｭｰ区分   = "		& aglngMenuKbn
				xSql = xSql & "  AND ﾒﾆｭｰCD     = '"	& aglngMenuCd & "'"
				xSql = xSql & "  AND 企業食材CD = '"	& xHaikiData(0, xIdx) & "'"	' 企業食材CD
				xSql = xSql & "  AND 廃棄理由CD = "		& aglngRiyuCd
			End If
			'実行
			objConn.EXECUTE xSql
			'エラー
			if err<>0 then
				Call csOutputLogTxt(err.number, "afJidouSeisan(update.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				exit function
			end if
		Next
	End If
	' △△△ 取得した≪食材廃棄データ≫毎にループ ここまで △△△
		
	afJidouSeisan = True

End function
' Add -E- Rev 13.7.9 %>

<%
Private Function afGetSyokuzaiTanka(vSyokuzaiCd)  
'************************************************************************
'* 関数名　　: afGetSyokuzaiTanka
'* 機能概要　: VM_企業店舗食材より単価を取得(G_在庫F無しの場合)
'* 引数　　　: vSyokuzaiCd 食材CD
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'***********************************************************************
Dim xSql 
Dim xTankaTbl()  
Dim xCnt

afGetSyokuzaiTanka = False

On Error Resume Next

    xSql = "select case when 半製品区分=0 then"
    xSql = xSql & "  case when '" & agstrTaisyobi & "'<新仕入先開始日"
    xSql = xSql & "    then Case when '" & agstrTaisyobi & "'>=新単価開始日   then 店舗新売価   else 店舗旧売価   end "
    xSql = xSql & "    else Case when '" & agstrTaisyobi & "'>=新新単価開始日 then 新店舗新売価 else 新店舗旧売価 end "
    xSql = xSql & "  end "
    xSql = xSql & "else "
    xSql = xSql & "  半製品原価 "
    xSql = xSql & "end, "
    xSql = xSql & "case when 半製品区分=0 then"
    xSql = xSql & "  case when '" & agstrTaisyobi & "'<新仕入先開始日"
    xSql = xSql & "    then Case when '" & agstrTaisyobi & "'>=新単価開始日   then 本部新売価   else 本部旧売価   end "
    xSql = xSql & "    else Case when '" & agstrTaisyobi & "'>=新新単価開始日 then 新本部新売価 else 新本部旧売価 end "
    xSql = xSql & "  end "
    xSql = xSql & "else "
    xSql = xSql & "  半製品原価 "
    xSql = xSql & "end "
    xSql = xSql & "From VM_企業店舗食材 "
    xSql = xSql & "Where 企業CD=" & Session("wk_ComCD")
    xSql = xSql & "  and 店舗CD=" & Request("hidTenpoCd") 
    xSql = xSql & "  and 企業食材CD='" & vSyokuzaiCd & "'"
    
    Select Case cfMkArraySearchData(xSql,xCnt,xTankaTbl,false)    

    Case SQL_NG			  'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetSyokuzaiTanka(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
		call asErrorHTML(99)
        Exit Function
        
    Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し→ｴﾗｰ
        call asErrorHTML(6)
        Exit Function
               
    Case SQL_SUCCESS
        apintTenpoTanka = xTankaTbl(0, 0)  '店舗単価
        apintHonbuTanka = xTankaTbl(1, 0)  '本部単価
            
    End Select

afGetSyokuzaiTanka = True

end function
%>

<%
Private Function afUpdMenuHaikiF(vExeFlg)  
'************************************************************************
'* 関数名　　: afUpdMenuHaikiF
'* 機能概要　: G_ﾒﾆｭｰ廃棄F 登録/更新/削除
'* 引数　　　: vExeFlg  実行フラグ【0:登録 1:更新 2:削除】
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'***********************************************************************
Dim xSql
Dim xTemp

On Error Resume Next

afUpdMenuHaikiF = false

	'存在チェック
	xSql = "SELECT ﾒﾆｭｰCD from G_ﾒﾆｭｰ廃棄F "
	xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
	xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
	xSql = xSql & "  AND 部門CD= " & aglngBumonCd
	xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
	xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
	xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
	xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd
	
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_NG		'ｴﾗｰ
        call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afUpdMenuHaikiF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
        Exit Function
        
    case SQL_SUCCESS     'データ有り
    
    	'実行フラグ【0:登録 1:更新 2:削除】
		select case vExeFlg 
		
		case PCON_INSERT '登録
		
			'重複エラー
			call asErrorHTML(2)
			Exit Function
			
		case PCON_UPDATE '更新
			xSql = "UPDATE G_ﾒﾆｭｰ廃棄F set "
			xSql = xSql & " 廃棄数量= " & aglngSuryo
	        xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	        xSql = xSql & ",更新日付='" & agstrSysDate & "'"
			xSql = xSql & " WHERE 企業CD= " & Session("wk_ComCD")
			xSql = xSql & "   AND 店舗CD= " & Request("hidTenpoCd") 
			xSql = xSql & "   AND 部門CD= " & aglngBumonCd
			xSql = xSql & "   AND 廃棄日= '" & agstrTaisyobi & "'"
			xSql = xSql & "   AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
			xSql = xSql & "   AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
			xSql = xSql & "   AND 廃棄理由CD= " & aglngRiyuCd
			
			objConn.Execute xSql
		
		case PCON_DELETE  '削除
			xSql = "DELETE FROM G_ﾒﾆｭｰ廃棄F "
			xSql = xSql & " WHERE 企業CD= " & Session("wk_ComCD")
			xSql = xSql & "   AND 店舗CD= " & Request("hidTenpoCd") 
			xSql = xSql & "   AND 部門CD= " & aglngBumonCd
			xSql = xSql & "   AND 廃棄日= '" & agstrTaisyobi & "'"
			xSql = xSql & "   AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
			xSql = xSql & "   AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
			xSql = xSql & "   AND 廃棄理由CD= " & aglngRiyuCd	
			
			objConn.Execute xSql
				
		end select 
	
	case SQL_DATA_NONE   'データ無し
	
    	'実行フラグ【0:登録 1:更新 2:削除】
		select case vExeFlg 
		
		case PCON_INSERT  '登録
			xSql = "INSERT INTO G_ﾒﾆｭｰ廃棄F("
 			xSql = xSql & " 企業CD,店舗CD,部門CD,廃棄日,ﾒﾆｭｰ区分,"
			xSql = xSql & " ﾒﾆｭｰCD,廃棄理由CD,廃棄数量,ﾕｰｻﾞID,更新日付"
			xSql = xSql & ")VALUES("
	        xSql = xSql & Session("wk_ComCD") & "," & Request("hidTenpoCd") & ","
	        xSql = xSql & aglngBumonCd & ",'" & agstrTaisyobi & "',"
			xSql = xSql & aglngMenuKbn & ",'" & aglngMenuCd  & "'," & aglngRiyuCd & ","
			xSql = xSql & aglngSuryo & ",'" & Session("LogonID")  & "','" & agstrSysDate & "')"

			objConn.Execute xSql

		case else '更新・削除
		
			'あるはずなのにない→エラー
			call asErrorHTML(7)
			Exit Function		

		end select
    
    end select
    
    if err<>0 then  'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afUpdMenuHaikiF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
        Exit Function
	end if 

afUpdMenuHaikiF = True 

end function 
%>

<%
Private Function afUpdSyokuzaiHaikiF(vExeFlg,vSyokuzaiCd,vRecipeSuryo)  
'************************************************************************
'* 関数名　　: afUpdSyokuzaiHaikiF
'* 機能概要　: G_食材廃棄F 登録/更新/削除
'* 引数　　　: vExeFlg      実行フラグ【0:登録 1:更新 2:削除】
'* 　　　　　: vSyokuzaiCd  食材CD
'* 　　　　　: vRecipeSuryo ﾚｼﾋﾟ展開により取得した数量 
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'***********************************************************************
Dim xSql
Dim xCnt
Dim xSyokuzaiTbl()

On Error resume next

afUpdSyokuzaiHaikiF = false

	'存在チェック
	xSql = "SELECT 廃棄数量,廃棄金額,廃棄単価 from G_食材廃棄F "
	xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
	xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
	xSql = xSql & "  AND 部門CD= " & aglngBumonCd
	xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
	xSql = xSql & "  AND 廃棄区分= 0 "
	xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
	xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
	xSql = xSql & "  AND 企業食材CD= '" & vSyokuzaiCd & "'"
	xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd

	select case cfMkArraySearchData(xSql,xCnt,xSyokuzaiTbl,false) 
	case SQL_NG		'ｴﾗｰ
        call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afUpdSyokuzaiHaikiF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
        Exit Function
        
    case SQL_SUCCESS     'データ有り
    
    	'実行フラグ【0:登録 1:更新 2:削除】
		select case vExeFlg 
		
		case PCON_INSERT '登録
		
			'重複エラー
			call asErrorHTML(2)
			Exit Function
			
			
		case PCON_UPDATE '更新
		
			'単価→廃棄時の単価を使用
			apintTenpoTanka = xSyokuzaiTbl(2,0)
			'数量（在庫引き落とし数量）
			apintZaikoIdoSu = ccur(vRecipeSuryo) - ccur(xSyokuzaiTbl(0,0))  
						
			xSql = "UPDATE G_食材廃棄F set "
			xSql = xSql & " 廃棄数量= " & vRecipeSuryo
			xSql = xSql & ",廃棄金額= " & cfRoundFormatNumber(ccur(apintTenpoTanka) * ccur(vRecipeSuryo),0)
	        xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	        xSql = xSql & ",更新日付='" & agstrSysDate & "' "
			xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
			xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
			xSql = xSql & "  AND 部門CD= " & aglngBumonCd
			xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
			xSql = xSql & "  AND 廃棄区分= 0 "
			xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
			xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
			xSql = xSql & "  AND 企業食材CD= '" & vSyokuzaiCd & "'"
			xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd
			
			objConn.Execute xSql
			
		
		case 2  '削除
		
			'単価→廃棄時の単価を使用
			apintTenpoTanka = xSyokuzaiTbl(2,0)
			'数量（在庫引き落とし数量）
			apintZaikoIdoSu = - ccur(xSyokuzaiTbl(0,0))
							
			xSql = "DELETE FROM G_食材廃棄F "
			xSql = xSql & "WHERE 企業CD= " & Session("wk_ComCD")
			xSql = xSql & "  AND 店舗CD= " & Request("hidTenpoCd") 
			xSql = xSql & "  AND 部門CD= " & aglngBumonCd
			xSql = xSql & "  AND 廃棄日= '" & agstrTaisyobi & "'"
			xSql = xSql & "  AND 廃棄区分= 0 "
			xSql = xSql & "  AND ﾒﾆｭｰ区分=" & aglngMenuKbn 
			xSql = xSql & "  AND ﾒﾆｭｰCD= '" & aglngMenuCd & "'"
			xSql = xSql & "  AND 企業食材CD= '" & vSyokuzaiCd & "'"
			xSql = xSql & "  AND 廃棄理由CD= " & aglngRiyuCd
			
			objConn.Execute xSql

		end select 
	
	case SQL_DATA_NONE   'データ無し
	
    	'実行フラグ【0:登録 1:更新 2:削除】
		select case vExeFlg
		
		case PCON_INSERT,PCON_UPDATE  '登録・更新
		
			'単価･･･上書き無し
			
			'数量（在庫引き落とし用）
			apintZaikoIdoSu = ccur(vRecipeSuryo)
					
			xSql = "INSERT INTO G_食材廃棄F("
 			xSql = xSql & " 企業CD,店舗CD,部門CD,廃棄日,廃棄区分,ﾒﾆｭｰ区分,ﾒﾆｭｰCD,"
			xSql = xSql & " 企業食材CD,廃棄理由CD,廃棄数量,廃棄金額,廃棄単価,ﾕｰｻﾞID,更新日付"
			xSql = xSql & ")VALUES("
	        xSql = xSql & Session("wk_ComCD") & "," & Request("hidTenpoCd") & ","
	        xSql = xSql & aglngBumonCd & ",'" & agstrTaisyobi & "',0,"
			xSql = xSql & aglngMenuKbn & ",'" & aglngMenuCd  & "',"
			xSql = xSql & "'" & vSyokuzaiCd & "',"
			xSql = xSql & aglngRiyuCd & "," & ccur(vRecipeSuryo) & "," 
			xSql = xSql & cfRoundFormatNumber(ccur(apintTenpoTanka) * ccur(vRecipeSuryo),0) & ","
			xSql = xSql & apintTenpoTanka & ",'" & Session("LogonID")  & "','" & agstrSysDate & "')"

			objConn.Execute xSql

		case PCON_DELETE '削除
		
			'あるはずなのにない→エラー
			call asErrorHTML(8)
			Exit Function		

		end select
    
    end select
    
    if err<>0 then  'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afUpdSyokuzaiHaikiF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
        Exit Function		
	end if 


afUpdSyokuzaiHaikiF = True 

end function 
%>
<%

Private Function afUpdZaikoF(vSyokuzaiCd)
'************************************************************************
'* 関数名　　: afUpdZaikoF
'* 機能概要　: G_在庫F登録・更新
'* 引数　　　: vSyokuzaiCd 食材CD
'* 戻り値　　: True 成功   false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
Dim xSql  
Dim xCnt
Dim xMinus  
Dim xNengappi()  
Dim xTanaFlg     '(0;棚卸前 1;棚卸前)
Dim xNengetsu

afUpdZaikoF = False

On Error resume next

          
    '★G_在庫F有り
    If apblnZaikoFlg = True Then

		'G_棚卸Fの最新年月日を取得→棚卸済かどうか判定
		xSql = "select isnull(max(年月日),'0000/00/00') from G_棚卸F "
		xSql = xSql & "where 企業CD=" & Session("wk_ComCD")
		xSql = xSql & "  and 店舗CD=" & Request("hidTenpoCd")
		xSql = xSql & "  and 部門CD=" & aglngBumonCd
		xSql = xSql & "  and 企業食材CD='" & vSyokuzaiCd & "'"
		    
		select case cfMkArraySearchData(xSql,xCnt,xNengappi,false) 
		    
		    Case SQL_NG           'ｴﾗｰ
		        call asErrorHTML(99)
				call csOutputLogTxt(err.number, "afUpdZaikoF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
				Exit Function
		    
		    Case SQL_DATA_NONE
		        xTanaFlg = 0      '棚卸前
		        
		    Case SQL_SUCCESS
		        If xNengappi(0, 0) >= left(agstrSysDate,10) Then
		            xTanaFlg = 1  '棚卸済
		        Else
		            xTanaFlg = 0  '棚卸前
		        End If
		End Select

    
        'G_在庫F Update
        xSql = "update G_在庫F set "
        
        If xTanaFlg = 0 Then  '棚卸前→現在在庫の情報を更新
            xSql = xSql & "現在庫数=現在庫数-(" & apintZaikoIdoSu & "),"
            xSql = xSql & "現在庫金額=現在庫金額-(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & "),"
        Else
                              '棚卸済→棚卸出庫情報を更新
            If apstrYokuShimebi >= agstrTaisyobi Then      '当月
                xSql = xSql & "当月棚卸出庫数=当月棚卸出庫数-(" & apintZaikoIdoSu & "),"
                xSql = xSql & "当月棚卸出庫金額=当月棚卸出庫金額-(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & "),"
            Else                                           '翌月
                xSql = xSql & "翌月棚卸出庫数=翌月棚卸出庫数-(" & apintZaikoIdoSu & "),"
                xSql = xSql & "翌月棚卸出庫金額=翌月棚卸出庫金額-(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & "),"
            End If
        End If
        If apstrYokuShimebi >= agstrTaisyobi Then          '当月
            xSql = xSql & "当月ﾒﾆｭｰ廃棄数=当月ﾒﾆｭｰ廃棄数+(" & apintZaikoIdoSu & "),"
            xSql = xSql & "当月ﾒﾆｭｰ廃棄金額=当月ﾒﾆｭｰ廃棄金額+(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & "),"
        Else                                               '翌月
            xSql = xSql & "翌月ﾒﾆｭｰ廃棄数=翌月ﾒﾆｭｰ廃棄数+(" & apintZaikoIdoSu & "),"
            xSql = xSql & "翌月ﾒﾆｭｰ廃棄金額 =翌月ﾒﾆｭｰ廃棄金額+(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & "),"
        End If
	    xSql = xSql & "ﾕｰｻﾞID='" & Session("LogonID") & "',"
	    xSql = xSql & "更新日付='" & agstrSysDate & "' "
        xSql = xSql & "Where G_在庫F.企業CD=" & Session("wk_ComCD")
        xSql = xSql & "  and G_在庫F.店舗CD=" & Request("hidTenpoCd")
        xSql = xSql & "  and G_在庫F.部門CD=" & aglngBumonCd
        xSql = xSql & "  and G_在庫F.企業食材CD='" & vSyokuzaiCd & "'"
        
    Else
    
	'★G_在庫F無し

		'年月取得
	    call csGetGetudo(agstrZKanriDate_F,agstrKessanD,agintGetudoFlg,xNengetsu) 
	    
        'G_在庫F insert
        xSql = "INSERT INTO G_在庫F ("
        xSql = xSql & "企業CD,店舗CD,部門CD,企業食材CD,年月"
        xSql = xSql & ",現在庫数"
        xSql = xSql & ",現在庫金額"
        xSql = xSql & ",現移動平均単価"
        If Format(dateadd("m", 1, agstrZKanriDate_F),"yyyy/mm/dd") > agstrTaisyobi Then  
            xSql = xSql & ",当月ﾒﾆｭｰ廃棄数"     '当月
            xSql = xSql & ",当月ﾒﾆｭｰ廃棄金額"
        Else                               
            xSql = xSql & ",翌月ﾒﾆｭｰ廃棄数"     '翌月
            xSql = xSql & ",翌月ﾒﾆｭｰ廃棄金額"
        End If
        xSql = xSql & ",当月末最終仕入単価"
        xSql = xSql & ",当月末本部最終仕入単価"
        xSql = xSql & ",翌月末最終仕入単価"
        xSql = xSql & ",翌月末本部最終仕入単価"
        xSql = xSql & ",ﾕｰｻﾞID,更新日付"
        xSql = xSql & ") values ("
        xSql = xSql & Session("wk_ComCD") & "," & Request("hidTenpoCd") & "," & aglngBumonCd
        xSql = xSql & ",'" & vSyokuzaiCd & "','" & xNengetsu & "'" 
        xSql = xSql & ",-(" & apintZaikoIdoSu & ")"									'現在庫数
        xSql = xSql & ",-(" & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka) & ")"	'現在庫金額
        xSql = xSql & "," & apintTenpoTanka											'現移動平均単価
        xSql = xSql & "," & apintZaikoIdoSu											'当月or翌月ﾒﾆｭｰ廃棄数
        xSql = xSql & "," & ccur(apintZaikoIdoSu) * ccur(apintTenpoTanka)			'当月or翌月ﾒﾆｭｰ廃棄数
        xSql = xSql & "," & apintTenpoTanka											'当月末最終仕入単価
        xSql = xSql & "," & apintHonbuTanka											'当月末本部最終仕入単価
        xSql = xSql & "," & apintTenpoTanka											'翌月末最終仕入単価
        xSql = xSql & "," & apintHonbuTanka											'翌月末本部最終仕入単価
        xSql = xSql & ",'" & Session("LogonID")  & "','" & agstrSysDate & "')" 
      
    End If
    
    'SQL実行
    objConn.Execute xSql

    if err<>0 then  'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afUpdZaikoF(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf080")
		Exit Function
	end if

afUpdZaikoF = True

End Function
%>
<%
Sub asNyuuryokuHTML()
'************************************************************************
'*  関数名　　: function asNyuuryokuHTML()
'*  版数　　　: 001
'*  機能概要　: 入力時ののHtml作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*          　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
    Dim aplngIdx        'ループカウンタ
%>
<%if agintPhase = "0" then %>			
	<body onload="csChgSecondListValue(frmNyuryoku.hidRiyuCd,0,null,false,false,valHaikiRiyu,txtHaikiRiyu,cntHaikiRiyu);asChgMenuKbn()">
<%else%>
	<body>
<%end if%>
	<center>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
		<table width="99%" align="center" border="1" cellspacing="0" cellpadding="0" 
			   bordercolor		="<% = GG_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = GG_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<!--見出し部-->
			<tr>
				<td nowrap width="12%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄日</font></td>
				<td width="10%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ区分</font></td>
				<td nowrap width="18%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄理由</font></td>
				<td nowrap width="20%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">メニュー名</font>
<%		if agintPhase = "0" then %>			
					<input type="button" name="btnMenu" value="ﾒﾆｭｰ検索" 
						   onclick="JavaScript:parent.fraTitle.asOpenMenuSubWin(document.frmNyuryoku.hidMenuKbn.options[document.frmNyuryoku.hidMenuKbn.selectedIndex].value
														,'<% = aglngTenpoCd %>'
														,'<% = aglngGyotaiCd %>'
														,'parent.opener.afMenuNmSet(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrBaika,apstrGenka,apstrShinKyuKbn,apstrGyoTenKbn, apintTenkaiFlg, apstrTanniNm)' <%' Add Rev 13.7.9%>
														,'<% = agstrTaisyobi %>'
														,'<% = aglngBumonCd %>')">	<%' Add Rev 13.7.9%>
<%		end if%>					       
					</td>
				<td width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄数量</font></td>
<%' Add -S- Rev 13.7.9 %>
<%			If aglngMenuKbn = "0" Then %>
<%' Add -E- Rev 13.7.9 %>
				<td nowrap width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">売価</font></td>
				<td nowrap width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">売価金額</font></td>
<%' Add -S- Rev 13.7.9 %>
<%			Else %>
				<td nowrap width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">単位</font></td>
<%			End If %>
<%' Add -E- Rev 13.7.9 %>
				<td nowrap width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">原価</font></td>
				<td nowrap width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">原価金額</font></td>

<%		if agintPhase = "0" then %>			
				<td nowrap width="5%" align="center" rowspan="2" bgcolor="<% = GG_TABLE_FIELD %>">
					<input type="button" value="登録"
						   name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}"></td></tr>
<%		else %>
				<td nowrap width="5%" align="center" rowspan="2" bgcolor="<% = GG_TABLE_FIELD %>">
					<input type="button" value="更新"
					       name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
					<input type="button" value="削除"
			    	       name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}"></td></tr>
<%		end if %>

            <tr height="20px">
<!--廃棄日-->
				<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
		    		<%= Format(agstrTaisyobi,"yyyy/mm/dd")%> 
					<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>"></td>
<!--メニュー・半製品区分-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
<%				if agintPhase = "0" then %>			
<%' Upd -S- Rev 13.7.9 %>
<!--
				    <select name="hidMenuKbn" style="WIDTH:100%" size="1" onchange="asChgMenuKbn();">
					<% call csMakeList(agstrMenuKbnDataTbl,0,1,null,false,agintMenuKbnDataCnt) %>
				    </select></td>
-->
				    <select name="hidMenuKbn" style="WIDTH:100%" size="1" onchange="asChgMenuKbnDisp();">
					<% call csMakeList(agstrMenuKbnDataTbl,0,1,aglngMenuKbn,false,agintMenuKbnDataCnt) %>
				    </select></td>
<%' Upd -E- Rev 13.7.9 %>
<%				else %>
<%					if aglngMenuKbn = "0" then%>
						メニュー
<%					else%>
						半製品
<%					end if%>
				    <input type="hidden" name="hidMenuKbn" value="<%=aglngMenuKbn%>"></td>
<%				end if %>
<!--廃棄理由-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
<%		if agintPhase = "0" then %>			
				    <select name="hidRiyuCd" style="WIDTH:100%" size="1"></select></td>
<%		else %>
				    <%=agstrRiyuNm%>
				    <input type="hidden" name="hidRiyuCd" value="<%=aglngRiyuCd%>"></td>
<%		end if %>
<!--メニュー名称-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntMenuNm"><%=agstrMenuNm%></font>
					<input type="hidden" name="hidMenuCd" value="<%=aglngMenuCd%>"></td>
<!--廃棄数量-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
				    <input align="right" name="hidSuryo" maxlength="14" style="text-align:right;width:90px;" 
						   value="<%=FormatNumber(cfSetZero(aglngSuryo),3,,,-1)%>" onchange="asChgHaikiSu(false);"></td>
<%' Upd -S- Rev 13.7.9 %>
<%'<!--売価-->%>
<!--
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntBaika">
<%		if aglngMenuKbn = "0" then%>
					<%=FormatNumber(cfSetZero(aglngBaika),0)%>
<%		else%>
					&nbsp;
<%		end if %>
					</font>
					<input type="hidden" name="hidBaika" value="<%=cfSetZero(aglngBaika)%>"></td>
-->
<%'<!--売価金額-->%>
<!--
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntBaika_Kin">
<%		if aglngMenuKbn = "0" then%>
					<%=FormatNumber(cfSetZero(aglngBaika)*cfSetZero(aglngSuryo),0)%>
<%		else%>
					&nbsp;
<%		end if %>
					</font>
					<input type="hidden" name="hidBaika_Kin" value="<%=FormatNumber(cfSetZero(aglngBaika)*cfSetZero(aglngSuryo),0)%>"></td>
-->
<%		    If aglngMenuKbn = "0" Then %>
                <% '売価 %>
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntBaika">
					<%=FormatNumber(cfSetZero(aglngBaika),0)%>
					</font>
					<input type="hidden" name="hidBaika" value="<%=cfSetZero(aglngBaika)%>"></td>
                <% '売価金額 %>
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntBaika_Kin">
					<%=FormatNumber(cfSetZero(aglngBaika)*cfSetZero(aglngSuryo),0)%>
					</font>
					<input type="hidden" name="hidBaika_Kin" value="<%=FormatNumber(cfSetZero(aglngBaika)*cfSetZero(aglngSuryo),0)%>"></td>
<%		    Else %>						
                <% '単位 %>
				<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntTanniNm">
					<%=agstrTanniNm%>
					</font>
					<input type="hidden" name="hidTanniNm" value="<%=agstrTanniNm%>"></td>
<%		    End If %>						
<%' Upd -E- Rev 13.7.9 %>
<!--原価-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntGenka">
<%		if aglngMenuKbn = "0" then%>
						<%=FormatNumber(cfSetZero(aglngGenka),0)%>
<%		else%>						
						<%=FormatNumber(cfSetZero(aglngGenka),2)%>
<%		end if%>
						</font>
					<input type="hidden" name="hidGenka" value="<%=cfSetZero(aglngGenka)%>"></td>
<!--原価金額-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntGenka_Kin"><%=FormatNumber(cfSetZero(aglngGenka)*cfSetZero(aglngSuryo),0)%></font>
					<input type="hidden" name="hidGenka_Kin" value="<%=FormatNumber(cfSetZero(aglngGenka)*cfSetZero(aglngSuryo),0)%>"></td></tr>
<!--新旧区分-->		
				<INPUT type="hidden" name="hidShinKyuKbn" value="<%=Request("hidShinKyuKbn")%>" >
<!--業店区分-->		
				<INPUT type="hidden" name="hidGyoTenKbn" value="<%=Request("hidGyoTenKbn")%>">		
		</table>
		<!--検索部の情報-->
		<INPUT type="hidden" name="hidKensakuHoko" value="0">									
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<!--遷移元の情報-->
		<input type="hidden" name="hidPhase" value="<%=agintPhase%>">					    <!--フェイズ-->
		<input type="hidden" name="hidExeFlg" value="<%=agintExeFlg%>">					    <!--実行フラグ-->
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</form>
	</center>
</body>

</html>

<script language="JavaScript">
<!--
// Add -S- Rev 13.7.9
function fncUpdateTanka(vMenuCd){
	var jTanka;
	$.ajaxSetup({ timeout: 180000, type: "GET" });
	//Ajax処理
	$.ajax({
		url: "../ggf080/update_ajax.asp",
		dataType: "html",
		cache: false,
		async: false,
		data: {
			Date:'<%=agstrTaisyobi%>',
			Month:'<%=agstrTaisyoYM%>',
			KigyoCd:'<%=aglngKigyoCd%>',
			TenpoCd:'<%=aglngTenpoCd%>',
			BumonCd:'<%=aglngBumonCd%>',
			KigyoSyokuzaiCd:vMenuCd
		},
		success: function(data, textStatus){
			jTanka = data;
		},
		error: function(xhr, textStatus, errorThrown){
				// 通信失敗
				alert("非同期通信に失敗しました");
				return false;
		},
		complete: function(data, textStatus){
			parent.fraUpdate.fntGenka.innerText = jTanka;
			document.frmNyuryoku.hidGenka.value = jTanka;
		}
	});
}
// Add -E- Rev 13.7.9

-->
</script>

<%
end sub

Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by 中本
'************************************************************************
%>

<body onload="frmMeisai.submit();">	
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<!--検索部の情報-->
		<INPUT type="hidden" name="hidKensakuHoko" value="0">									
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
		<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</form>
</body>
</html>
	
<%
End Sub


Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 0
		apstrMsg = "廃棄理由マスタに必要なデータが存在しませんでした"
	case 1
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "既に登録済みです"
	case 3
		apstrMsg = "在庫管理期間外のデータです"
	case 4
		apstrMsg = "規定以上の数値を入力しています"	
	case 5
		apstrMsg = "在庫コントロールマスタに必要なデータが存在しませんでした"	
	case 6
		apstrMsg = "食材マスタが削除されています"
	case 7
		apstrMsg = "ﾒﾆｭｰ廃棄ファイルが削除されています"
	case 8
		apstrMsg = "食材廃棄ファイルが削除されています"
	case 9
		apstrMsg = "レシピ展開が失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

%>

	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<input type="hidden" name="hidMenuCd" value="0">
	</form>
	</body>
	</html>
	
<% 
end sub
%>
<script language="JavaScript">
<!--

//登録ボタン押下時データ処理
function afTourokuChk()
{
	//実行前当チェック
	if (afErrorChk()==false){return false};
	//登録確認
	<% csAskAdd "document.frmNyuryoku.hidRiyuCd" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="0";
// Add -S- Rev 13.7.9
	if (document.frmNyuryoku.btnTouroku){
		document.frmNyuryoku.btnTouroku.disabled = true;
	}
// Add -E- Rev 13.7.9
	return true;
}
//更新ボタン押下時データ処理
function afKousinChk()
{
	//実行前当チェック
	if (afErrorChk()==false){return false};
	//更新確認
	<% csAskEdit "document.frmNyuryoku.hidSuryo" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="1";
// Add -S- Rev 13.7.9
	if (document.frmNyuryoku.btnKousin){
		document.frmNyuryoku.btnKousin.disabled = true;
	}
	if (document.frmNyuryoku.btnSakujyo){
		document.frmNyuryoku.btnSakujyo.disabled = true;
	}
// Add -E- Rev 13.7.9
	return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{
	//削除確認
	<% csAskDel "document.frmNyuryoku.hidSuryo" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="2";
// Add -S- Rev 13.7.9
	if (document.frmNyuryoku.btnKousin){
		document.frmNyuryoku.btnKousin.disabled = true;
	}
	if (document.frmNyuryoku.btnSakujyo){
		document.frmNyuryoku.btnSakujyo.disabled = true;
	}
// Add -E- Rev 13.7.9
	return true;
}

//実行前チェック
function afErrorChk()
{
    var apstrMenuCd = document.frmNyuryoku.hidMenuCd.value;     //ﾒﾆｭｰｺｰﾄﾞ
    var apintPhase = document.frmNyuryoku.hidPhase.value;		//処理ﾌｪｲｽﾞ
    
    //廃棄理由存在チェック
    if (document.frmNyuryoku.hidRiyuCd.value == ""){
		if (document.frmNyuryoku.hidMenuKbn.value == 0){
            alert("廃棄理由マスタにて\nメニューの廃棄理由を登録してください");
            document.frmNyuryoku.hidMenuKbn.focus();
            return false;      
		}else{
            alert("廃棄理由マスタにて\n食材の廃棄理由を登録してください");
            document.frmNyuryoku.hidMenuKbn.focus();
            return false;      
		}
    }
    
    //登録時
    if (apintPhase == "0"){
        //ﾒﾆｭｰ選択チェック
        if (apstrMenuCd == "0"){
            alert("メニューを指定してください");
            document.frmNyuryoku.btnMenu.focus();
            return false;      
        }
    }
    
	//廃棄数量numericチェック
    if (afIsNumeric(document.frmNyuryoku.hidSuryo,7,3,false,true)==false){return false;}
    if (asChgHaikiSu(true)==false){
        return false;
    }
	//廃棄数量ZEROチェック（登録時）
    if (apintPhase == "0"){
        if (document.frmNyuryoku.hidSuryo.value == "0.000"){
            alert("廃棄数量を入力してください");
	        document.frmNyuryoku.hidSuryo.focus();
            return false;      
        }
    }

	return true;
}

//廃棄数量チェック
function asChgHaikiSu(aplngMsgFlg)
{
    var aplngHaikiSu;
    var aplngBaika;
    var aplngGenka;
    var apintSyosuKeta;
    var apcurMaxValue;


	//ﾒﾆｭｰ・半製品の原価桁数設定
// Upd -S- Rev 13.7.9
/*
	if(document.frmNyuryoku.hidMenuKbn.value =="0"){
		apintSyosuKeta = 0;		
		apcurMaxValue = 99999999;
	}else{
		apintSyosuKeta = 2;
		apcurMaxValue = 99999999.99;
	}
*/
	apintSyosuKeta = 2;
	apcurMaxValue = 99999999.99;
// Upd -E- Rev 13.7.9

    //数値チェック
    if (afIsNumeric(document.frmNyuryoku.hidSuryo,7,3,true,aplngMsgFlg)==false){
        document.frmNyuryoku.hidBaika_Kin.value = "0";
        if (document.frmNyuryoku.hidMenuKbn.value =="0"){
			parent.fraUpdate.fntBaika_Kin.innerText = "0";}
        document.frmNyuryoku.hidGenka_Kin.value = "0";
        parent.fraUpdate.fntGenka_Kin.innerText = "0";
        return false;
    }
    aplngHaikiSu = document.frmNyuryoku.hidSuryo.value;
    //フォーマット
    cfFormatNumber(document.frmNyuryoku.hidSuryo,7,3);

	//売価の設定(ﾒﾆｭｰ指定時のみ)
	if(document.frmNyuryoku.hidMenuKbn.value =="0"){
		//数値チェック
		if (afIsNumeric(document.frmNyuryoku.hidBaika,8,0,true,aplngMsgFlg)==false){
		    document.frmNyuryoku.hidBaika_Kin.value = "0";
			if (document.frmNyuryoku.hidMenuKbn.value =="0"){
				parent.fraUpdate.fntBaika_Kin.innerText = "0";
			}
		    document.frmNyuryoku.hidGenka_Kin.value = "0";
		    parent.fraUpdate.fntGenka_Kin.innerText = "0";
		    return false;
		}
		aplngBaika = document.frmNyuryoku.hidBaika.value;
		//フォーマット
		cfFormatNumber(document.frmNyuryoku.hidBaika,8,0);
		//金額の計算
		document.frmNyuryoku.hidBaika_Kin.value
			= eval(aplngBaika) * eval(aplngHaikiSu);
		document.frmNyuryoku.hidBaika_Kin.value 
		    = csRoundNumber(document.frmNyuryoku.hidBaika_Kin.value,1,1);
		//金額の数値チェック
		if (document.frmNyuryoku.hidBaika_Kin.value > 99999999){
		    if (aplngMsgFlg == true){
		        alert("規定以上の数値を入力しています");
			    document.frmNyuryoku.hidSuryo.focus();
			}
			document.frmNyuryoku.hidBaika_Kin.value = "0";
		    parent.fraUpdate.fntBaika_Kin.innerText = "0";
		    return false;
		}
		//フォーマット
		document.frmNyuryoku.hidBaika_Kin.value =
		    cfChgNumToStr(document.frmNyuryoku.hidBaika_Kin.value);
		//金額の表示
		parent.fraUpdate.fntBaika_Kin.innerText = document.frmNyuryoku.hidBaika_Kin.value;
	}
	//原価の設定
    if (afIsNumeric(document.frmNyuryoku.hidGenka,8,apintSyosuKeta,true,aplngMsgFlg)==false){
        document.frmNyuryoku.hidBaika_Kin.value = "0";
        if (document.frmNyuryoku.hidMenuKbn.value =="0"){
			parent.fraUpdate.fntBaika_Kin.innerText = "0";
		}
        document.frmNyuryoku.hidGenka_Kin.value = "0";
        parent.fraUpdate.fntGenka_Kin.innerText = "0";
        return false;
    }

    aplngGenka = document.frmNyuryoku.hidGenka.value;
    //フォーマット
    cfFormatNumber(document.frmNyuryoku.hidGenka,8,apintSyosuKeta);
    //金額の計算
    document.frmNyuryoku.hidGenka_Kin.value
        = eval(aplngGenka) * eval(aplngHaikiSu);
	document.frmNyuryoku.hidGenka_Kin.value 
		= csRoundNumber(document.frmNyuryoku.hidGenka_Kin.value,1,1);
    //金額の数値チェック
    if (document.frmNyuryoku.hidGenka_Kin.value > apcurMaxValue){
        if (aplngMsgFlg == true){
            alert("規定以上の数値を入力しています");
		    document.frmNyuryoku.hidSuryo.focus();
		}
		document.frmNyuryoku.hidGenka_Kin.value = "0";
        parent.fraUpdate.fntGenka_Kin.innerText = "0";
        return false;
    }    
    //フォーマット
    document.frmNyuryoku.hidGenka_Kin.value =
        cfChgNumToStr(document.frmNyuryoku.hidGenka_Kin.value);
    //金額の表示
    parent.fraUpdate.fntGenka_Kin.innerText = document.frmNyuryoku.hidGenka_Kin.value;
    
    return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;			//チェック値
    var aplngSeisu;			//整数部
    var aplngSyosu;			//小数部
    var apstrFugou;			//符号
    var aplngDotCnt=0;		//ドット数

    //全角→半角
    asToHankaku(obj);

	//オブジェクトより値を取得
	aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
    	aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
        	aplngValue = aplngValue.replace(",", "");
        }

		//半角全角スペースを削除
		while(aplngValue.search("[ 　]") != -1){
			aplngValue = aplngValue.replace(" ", "").replace("　", "");
		}
		
		//先頭に符号があるなら一時退避させる
		if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
			apstrFugou = aplngValue.charAt(0);
			aplngValue = aplngValue.slice(1,99);
		}
	
		//先頭が"0"なら取り除く
		while (aplngValue.charAt(0) == "0"){
			aplngValue = aplngValue.slice(1,99);
		}
		if (aplngValue == ""){
			aplngValue = "0";
		}
		
		//先頭が"."なら0を先頭に加える
		if (aplngValue.charAt(0) == "."){
			aplngValue = "0" + aplngValue;
		}
	
		//最後が"."なら"."を取り除く
		if (aplngValue.charAt(aplngValue.length) == "."){
			aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
		}
		for (i=0; i<aplngValue.length; i++){
			if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
				if(apblnMsgFlg == true){
                	alert("正しい数値を入力してください");
					obj.focus();
                }
				return false;
			}
			if (aplngValue.charAt(i) == "."){
				aplngDotCnt = aplngDotCnt + 1;
			}
			if (aplngDotCnt == 2){
				if(apblnMsgFlg == true){
                	alert("正しい数値を入力してください");
					obj.focus();
                }
				return false;
			}
		}

		//整数部桁数チェック
		aplngSeisu = Math.floor(aplngValue)
		if (("" + aplngSeisu).length > aplngSeisuuKeta){
			if(apblnMsgFlg == true){
            	alert("規定以上の数値を入力しています");
				obj.focus();
            }
			return false;
		}

		//小数部桁数チェック
		aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
		if (aplngSyosu > aplngSyousuuKeta){
			if(apblnMsgFlg == true){
            	alert("規定以上の数値を入力しています");
				obj.focus();
            }
			return false;
		}

		
		//符号の付加
		if (apstrFugou == "-"){
			aplngValue = apstrFugou + aplngValue;
		    if (apblnMinusFlg == false && apblnMsgFlg == true){
                alert("マイナス値は入力できません");
				obj.focus();
		    }
			return false;
		}
		
	}
	
	//オブジェクトに値をセット
	obj.value = aplngValue;
		
	return true;
	
}

// Add -S- Rev 13.7.9
function asChgMenuKbnDisp()
{
	//初期化の確認
	if (parent.fraUpdate.document.frmNyuryoku.hidMenuCd.value != "0"){
		if (confirm("入力された内容が無効になります。よろしいですか？")==false){
			//変更前に戻す
			if(parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value == "0"){
				parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value = "1";
			}else{
				parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value = "0";
			}
		    return true;
		}
	}

	document.frmNyuryoku.submit();
	return true;
}
// Add -E- Rev 13.7.9

//メニュー区分変更時各項目の初期化
function asChgMenuKbn()
{

// Del -S- Rev 13.7.9
/*
	//初期化の確認
	if (parent.fraUpdate.document.frmNyuryoku.hidMenuCd.value != "0"){
		if (confirm("入力された内容が無効になります。よろしいですか？")==false){
			//変更前に戻す
			if(parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value == "0"){
				parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value = "1";
			}else{
				parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value = "0";
			}
		    return true;
		}
	}
*/
// Del -E- Rev 13.7.9
	//廃棄理由
	csChgSecondListValue(frmNyuryoku.hidRiyuCd,frmNyuryoku.hidMenuKbn.selectedIndex,null,false,false,valHaikiRiyu,txtHaikiRiyu,cntHaikiRiyu);

	//メニュー名
	parent.fraUpdate.document.frmNyuryoku.hidMenuCd.value = "0";
	parent.fraUpdate.fntMenuNm.innerHTML = "&nbsp;";
	//廃棄数量
    document.frmNyuryoku.hidSuryo.value = "0.000";

	//ﾒﾆｭｰ指定時
	if(parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value == "0"){
		//売価・売価金額
		document.frmNyuryoku.hidBaika.value = "0";
		document.frmNyuryoku.hidBaika_Kin.value = "0";
		parent.fraUpdate.fntBaika.innerText = "0";
		parent.fraUpdate.fntBaika_Kin.innerText = "0";
		//原価・原価金額
		document.frmNyuryoku.hidGenka.value = "0";
		document.frmNyuryoku.hidGenka_Kin.value = "0";
		parent.fraUpdate.fntGenka.innerText = "0";
		parent.fraUpdate.fntGenka_Kin.innerText = "0";
	}else{
		//売価・売価金額
// Del -S- Rev 13.7.9
/*
		document.frmNyuryoku.hidBaika.value = "0";
		document.frmNyuryoku.hidBaika_Kin.value = "0";
		parent.fraUpdate.fntBaika.innerHTML = "&nbsp;";
		parent.fraUpdate.fntBaika_Kin.innerHTML = "&nbsp;";
*/
// Del -E- Rev 13.7.9
		//原価・原価金額
		document.frmNyuryoku.hidGenka.value = "0";
		document.frmNyuryoku.hidGenka_Kin.value = "0";
		parent.fraUpdate.fntGenka.innerText = "0.00";
		parent.fraUpdate.fntGenka_Kin.innerText = "0";
	}

	return true;
}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

-->
</script>

