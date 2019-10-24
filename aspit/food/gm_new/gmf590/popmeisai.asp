<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : popmeisai.asp
'*  版数　　　　　: 2.1.0
'*  機能概要　　　: 単価時間設定(特殊)ｳｨﾝﾄﾞｳのメイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/02/23 Rev 5.3.29 項目追加・変更 by nishimura
'*                : 2005/04/11 Rev 5.4.11 削除ボタン追加。更新、リセットボタンの配置変更。
'*                                        業態・店舗の基本の単価他１時間帯設定
'*                                        リストからブランクをなくす。 by 後藤
'*                : 2006/05/11 Ver 6.5.11 勤怠基本マスタと単価時間設定マスタの同期
'*                                        単価時間設定時、初期表示は上位設定を表示 by T.Yoshimura
'************************************************************************
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

Dim agLoginNmTbl()		'データ保存配列(企業名、業態名、店舗名)
Dim agDataTbl()			'データ保存配列(データ抽出用一時配列)
Dim agDataSetTbl()		'データ保存配列(0:基本～5:SP3,0:単価開始時間～)

'2005/04/11 削除ボタン追加対応 by goto -------------s
Dim agTankaTimeFlg		'M_単価時間存在フラグ
'2005/04/11 削除ボタン追加対応 by goto -------------e

'行数定義
const row_kihon = 0
const row_doyo = 1
const row_nitiyo = 2
const row_sp1 = 3
const row_sp2 = 4
const row_sp3 = 5
'列数定義
const col_tanka1_jikan = 0
const col_tanka1_value = 1
const col_tanka1_kbn = 2
const col_tanka1_sinya = 3
const col_tanka2_jikan = 4
const col_tanka2_value = 5
const col_tanka2_kbn = 6
const col_tanka2_sinya = 7
const col_tanka3_jikan = 8
const col_tanka3_value = 9
const col_tanka3_kbn = 10
const col_tanka3_sinya = 11
const col_tanka4_jikan = 12
const col_tanka4_value = 13
const col_tanka4_kbn = 14
const col_tanka4_sinya = 15
const col_zangyo_value = 16
const col_zangyo_kbn = 17
const col_date_sta = 18
const col_date_end = 19
const col_tankaBase_value = 20
const col_tankaBase_kbn = 21
const col_TokutanUp_kbn = 22
	
	'メイン
	call asMain
	
sub asMain()

    Dim xTemp

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asMain(popmeisai.asp):処理開始", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(popmeisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Error","gmf590")
	end if
	
	'M_企業、M_業態、M_店舗から名称取得
	xstr="SELECT DISTINCT M_企業.企業名称, M_業態.業態名称, M_店舗.店舗名称"
	xStr = xStr & "	FROM M_店舗 INNER JOIN"
    xStr = xStr & "	M_業態 ON M_店舗.企業CD = M_業態.企業CD INNER JOIN"
    xStr = xStr & "	M_企業 ON M_店舗.企業CD = M_企業.企業CD"
	xStr = xStr & "	WHERE M_店舗.企業CD = " & Session("WK_ComCD")
	
	if Request("hidGyotaiCd")<>0 then 
		xStr = xStr & " AND M_業態.業態CD = " & Request("hidGyotaiCd")	
		if 	Request("hidTenpoCd")<>0 then	
			xStr = xStr & " AND M_店舗.店舗CD = " & Request("hidTenpoCd")	
		end if
	end if
	select case cfMkArraySearchData(xStr,xTemp,agLoginNmTbl,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(popmeisai.asp):ﾏｽﾀ(企業,業態,店舗)取得[" & err.Description & "]", "Error","gmf590")
	    call asDisplayMsg(99)
	    exit sub
	end select

	select case Request("hidPhase") 
	case "1"
	'更新・新規登録
		if asDataTouroku = false then exit sub
		call asDisplayMsg(1)
	'2005/04/11 削除ボタン追加 by 後藤-----------s
	case "2"
	'削除
		if asDataSakujo = false then exit sub
		call asDisplayMsg(2)
	'2005/04/11 削除ボタン追加 by 後藤-----------e
	case else
	'初期表示
		'画面表示
		if afDataGet = false then exit sub
		call asHTML
	end select
	
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asMain(popmeisai.asp):処理終了", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	


End sub

%>

<%
function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/02/23 Rev 5.3.29 項目追加・変更 by nishimura
'*            : 2006/05/11 Ver 6.5.11 勤怠基本マスタと単価時間設定マスタの同期 by T.Yoshimura
'************************************************************************
	dim xIdx
	dim row 
	dim col
	dim RecCnt

    on error resume next

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDataGet(popmeisai.asp):明細ﾃﾞｰﾀ取得", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
		
    afDataGet = false
    
    '配列再定義
	ReDim agDataSetTbl(col_TokutanUp_kbn,row_sp3)  
	for row = row_kihon to row_sp3
		for col = col_tanka1_jikan to col_tankaBase_kbn
				
			select case col
			case col_tanka1_value ,col_tanka2_value ,col_tanka3_value ,col_tanka4_value,col_zangyo_value,col_tanka1_sinya,col_tanka2_sinya,col_tanka3_sinya,col_tanka4_sinya,col_tankaBase_value
				agDataSetTbl(col,row)="0"
			case col_tanka1_kbn ,col_tanka2_kbn ,col_tanka3_kbn ,col_tanka4_kbn ,col_zangyo_kbn,col_tankaBase_kbn
				agDataSetTbl(col,row)="1"
			case col_tanka1_jikan 
				if row = row_kihon then
					agDataSetTbl(col,row)="00:00"
				else
					agDataSetTbl(col,row)=""
				end if
			case else 
				agDataSetTbl(col,row)=""
			end select

		next
	next

	'SQL文作成
	'2005/04/11 削除ボタン追加対応 by goto -------------s
	agTankaTimeFlg = true		
	'2005/04/11 削除ボタン追加対応 by goto -------------e
	
	'M_単価時間設定からデータを抽出
	xStr = "SELECT 適用区分"
	xStr = xStr & ",単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1"
	xStr = xStr & ",単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2"
	xStr = xStr & ",単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3"
	xStr = xStr & ",単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4"
	xStr = xStr & ",残業UP設定,残業UP設定区分"
	xStr = xStr & ",特殊日付FROM,特殊日付TO "
	xStr = xStr & ",基本単価UP設定,基本単価UP設定区分 "
	xStr = xStr & ",特定単価UP区分"
	xStr = xStr & " FROM M_単価時間設定 "
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	'業態
	xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	'店舗
	xStr = xStr & " AND 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr & " ORDER BY 適用区分"	
		
	'データ取得
	select case cfMkArraySearchData(xStr,RecCnt,agDataTbl,false)
	case SQL_SUCCESS
		
		xIdx = 0
		do until xIdx >= RecCnt
			
			'適用区分
			row = cint(agDataTbl(0,xIdx))			
			
			'---配列に格納
			'率の場合Up率を%表示する
			if agDataTbl(col_tankaBase_kbn + 1,xIdx) = "1" then
				'基本単価UP設定
				agDataSetTbl(col_tankaBase_value,row)=ccur(agDataTbl(col_tankaBase_value + 1,xIdx))*100
			else
				'基本単価UP設定
				agDataSetTbl(col_tankaBase_value,row)=agDataTbl(col_tankaBase_value + 1,xIdx)
			end if
			'基本単価UP設定区分
			agDataSetTbl(col_tankaBase_kbn,row)=agDataTbl(col_tankaBase_kbn + 1,xIdx)

			'単価1開始時間
			agDataSetTbl(col_tanka1_jikan,row)=agDataTbl(col_tanka1_jikan + 1,xIdx)
			'率の場合Up率を%表示する
			if agDataTbl(col_tanka1_kbn + 1,xIdx) = "1" then
				'単価1UP設定
				agDataSetTbl(col_tanka1_value,row)=ccur(agDataTbl(col_tanka1_value + 1,xIdx))*100
			else
				'単価1UP設定
				agDataSetTbl(col_tanka1_value,row)=agDataTbl(col_tanka1_value + 1,xIdx)
			end if
			'単価1UP設定区分
			agDataSetTbl(col_tanka1_kbn,row)=agDataTbl(col_tanka1_kbn + 1,xIdx)
			'深夜区分1
			agDataSetTbl(col_tanka1_sinya,row)=agDataTbl(col_tanka1_sinya + 1,xIdx)
			'単価2開始時間
			agDataSetTbl(col_tanka2_jikan,row)=agDataTbl(col_tanka2_jikan + 1,xIdx)
			'率の場合Up率を%表示する
			if agDataTbl(col_tanka2_kbn + 1,xIdx) = "1" then
				'単価2UP設定
				agDataSetTbl(col_tanka2_value,row)=ccur(agDataTbl(col_tanka2_value + 1,xIdx))*100
			else
				'単価2UP設定
				agDataSetTbl(col_tanka2_value,row)=agDataTbl(col_tanka2_value + 1,xIdx)
			end if
			'単価2UP設定区分
			agDataSetTbl(col_tanka2_kbn,row)=agDataTbl(col_tanka2_kbn + 1,xIdx)
			'深夜区分2
			agDataSetTbl(col_tanka2_sinya,row)=agDataTbl(col_tanka2_sinya + 1,xIdx)
			'単価3開始時間
			agDataSetTbl(col_tanka3_jikan,row)=agDataTbl(col_tanka3_jikan + 1,xIdx)
			'率の場合Up率を%表示する
			if agDataTbl(col_tanka3_kbn + 1,xIdx) = "1" then
				'単価3UP設定
				agDataSetTbl(col_tanka3_value,row)=ccur(agDataTbl(col_tanka3_value + 1,xIdx))*100
			else
				'単価3UP設定
				agDataSetTbl(col_tanka3_value,row)=agDataTbl(col_tanka3_value + 1,xIdx)
			end if
			'単価3UP設定区分
			agDataSetTbl(col_tanka3_kbn,row)=agDataTbl(col_tanka3_kbn + 1,xIdx)
			'深夜区分3
			agDataSetTbl(col_tanka3_sinya,row)=agDataTbl(col_tanka3_sinya + 1,xIdx)
			'単価4開始時間
			agDataSetTbl(col_tanka4_jikan,row)=agDataTbl(col_tanka4_jikan + 1,xIdx)
			'率の場合Up率を%表示する
			if agDataTbl(col_tanka4_kbn + 1,xIdx) = "1" then
				'単価4UP設定
				agDataSetTbl(col_tanka4_value,row)=ccur(agDataTbl(col_tanka4_value + 1,xIdx))*100
			else
				'単価4UP設定
				agDataSetTbl(col_tanka4_value,row)=agDataTbl(col_tanka4_value + 1,xIdx)
			end if
			'単価4UP設定区分
			agDataSetTbl(col_tanka4_kbn,row)=agDataTbl(col_tanka4_kbn + 1,xIdx)
			'率の場合Up率を%表示する
			if agDataTbl(col_zangyo_kbn + 1,xIdx) = "1" then
				'残業UP設定
				agDataSetTbl(col_zangyo_value,row)=ccur(agDataTbl(col_zangyo_value + 1,xIdx))*100
			else
				'残業UP設定
				agDataSetTbl(col_zangyo_value,row)=agDataTbl(col_zangyo_value + 1,xIdx)
			end if
			'残業UP設定区分
			agDataSetTbl(col_zangyo_kbn,row)=agDataTbl(col_zangyo_kbn + 1,xIdx)
			'深夜区分4
			agDataSetTbl(col_tanka4_sinya,row)=agDataTbl(col_tanka4_sinya + 1,xIdx)
			'特殊日付from
			agDataSetTbl(col_date_sta,row)=agDataTbl(col_date_sta + 1,xIdx)
			'特殊日付to
			agDataSetTbl(col_date_end,row)=agDataTbl(col_date_end + 1,xIdx)
			'特定単価UP区分
			if agDataTbl(col_TokutanUp_kbn + 1,xIdx)="1" then
				agDataSetTbl(col_TokutanUp_kbn,row)="checked"
			else
				agDataSetTbl(col_TokutanUp_kbn,row)=""
			end if
			
			xIdx = xIdx + 1 
		Loop	
		
	case SQL_DATA_NONE
		'2005/04/11 削除ボタン追加対応 by goto -------------s
		agTankaTimeFlg = false		
		'2005/04/11 削除ボタン追加対応 by goto -------------e

		'新規画面表示

'2006/05/11 Ver 6.5.11 by T.Yoshimura----afGetUpperData()へ移動
'2006/05/23 Ver 6.5.11 by T.Yoshimura----BEGIN
		' 上位設定取得
		if Request("hidTenpoCd") <> 0 then
			if afGetUpperData(Session("wk_ComCD"), Request("hidGyotaiCd")) = false then
				call asDisplayMsg(99)
				exit function
			end if
		elseif Request("hidGyotaiCd") <> 0 then
			if afGetUpperData(Session("wk_ComCD"), 0) = false then
				call asDisplayMsg(99)
				exit function
			end if
		else
			if afGetUpperData(0, 0) = false then
				call asDisplayMsg(99)
				exit function
			end if
		end if
'2006/05/23 Ver 6.5.11 by T.Yoshimura----END
		
	case SQL_NG
	'エラー	
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDataGet(popmeisai.asp):ﾃﾞｰﾀ取得[" & err.Description & "]", "Error","gmf590")
	    call asDisplayMsg(99)
	    exit function
	    
	end select
	
	afDataGet = true
	
end function

'2006/05/23 Ver 6.5.11 by T.Yoshimura----BEGIN
'2006/05/23 Ver 6.5.11 by T.Yoshimura----afDataGet()より移動
function afGetUpperData(xKigyoCd,xGyotaiCd)
'************************************************************************
'*  関数名      : afGetUpperData()
'*  版数        : 001
'*  機能概要    : 上位設定データの取得
'*  引数        : xKigyoCd 企業CD(IN)
'*              : xGyotaiCd 業態CD(IN)
'*  戻り値      : true:正常終了,false:異常終了
'*  備考        :
'*  更新履歴    : 2006/05/23 Ver 6.5.11 afDataGet()からサブルーチン化 by T.Yoshimura
'************************************************************************
	dim RecCnt
	
	afGetUpperData = false
	
	if xKigyoCd <> 0 then
		'M_単価時間設定からデータを抽出
		xStr = "SELECT 適用区分"
		xStr = xStr & ",単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1"
		xStr = xStr & ",単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2"
		xStr = xStr & ",単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3"
		xStr = xStr & ",単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4"
		xStr = xStr & ",残業UP設定,残業UP設定区分"
		xStr = xStr & ",特殊日付FROM,特殊日付TO"
		xStr = xStr & ",基本単価UP設定,基本単価UP設定区分"
		xStr = xStr & ",特定単価UP区分"
		xStr = xStr & " FROM M_単価時間設定"
		xStr = xStr & " WHERE 企業CD = " & xKigyoCd
		xStr = xStr & " AND 業態CD = " & xGyotaiCd
		xStr = xStr & " AND 店舗CD = 0"
		xStr = xStr & " ORDER BY 適用区分"
		
		'データ取得
		select case cfMkArraySearchData(xStr,RecCnt,agDataTbl,false)
		case SQL_SUCCESS
			dim xIdx
			dim row
			
			xIdx = 0
			do until xIdx >= RecCnt
				'適用区分
				row = cint(agDataTbl(0,xIdx))
				
				'---配列に格納
				'単価1開始時間
				agDataSetTbl(col_tanka1_jikan,row)=agDataTbl(col_tanka1_jikan + 1,xIdx)
				'単価1UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_tanka1_value,row)=afGetTankaUpValue( _
					agDataTbl(col_tanka1_kbn + 1,xIdx),agDataTbl(col_tanka1_value + 1,xIdx))
				'単価1UP設定区分
				agDataSetTbl(col_tanka1_kbn,row)=agDataTbl(col_tanka1_kbn + 1,xIdx)
				'深夜区分1
				agDataSetTbl(col_tanka1_sinya,row)=agDataTbl(col_tanka1_sinya + 1,xIdx)
				
				'単価2開始時間
				agDataSetTbl(col_tanka2_jikan,row)=agDataTbl(col_tanka2_jikan + 1,xIdx)
				'単価2UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_tanka2_value,row)=afGetTankaUpValue( _
					agDataTbl(col_tanka2_kbn + 1,xIdx),agDataTbl(col_tanka2_value + 1,xIdx))
				'単価2UP設定区分
				agDataSetTbl(col_tanka2_kbn,row)=agDataTbl(col_tanka2_kbn + 1,xIdx)
				'深夜区分2
				agDataSetTbl(col_tanka2_sinya,row)=agDataTbl(col_tanka2_sinya + 1,xIdx)
				
				'単価3開始時間
				agDataSetTbl(col_tanka3_jikan,row)=agDataTbl(col_tanka3_jikan + 1,xIdx)
				'単価3UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_tanka3_value,row)=afGetTankaUpValue( _
					agDataTbl(col_tanka3_kbn + 1,xIdx),agDataTbl(col_tanka3_value + 1,xIdx))
				'単価3UP設定区分
				agDataSetTbl(col_tanka3_kbn,row)=agDataTbl(col_tanka3_kbn + 1,xIdx)
				'深夜区分3
				agDataSetTbl(col_tanka3_sinya,row)=agDataTbl(col_tanka3_sinya + 1,xIdx)
				
				'単価4開始時間
				agDataSetTbl(col_tanka4_jikan,row)=agDataTbl(col_tanka4_jikan + 1,xIdx)
				'単価4UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_tanka4_value,row)=afGetTankaUpValue( _
					agDataTbl(col_tanka4_kbn + 1,xIdx),agDataTbl(col_tanka4_value + 1,xIdx))
				'単価4UP設定区分
				agDataSetTbl(col_tanka4_kbn,row)=agDataTbl(col_tanka4_kbn + 1,xIdx)
				'深夜区分4
				agDataSetTbl(col_tanka4_sinya,row)=agDataTbl(col_tanka4_sinya + 1,xIdx)
				
				'残業UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_zangyo_value,row)=afGetTankaUpValue( _
					agDataTbl(col_zangyo_kbn + 1,xIdx),agDataTbl(col_zangyo_value + 1,xIdx))
				'残業UP設定区分
				agDataSetTbl(col_zangyo_kbn,row)=agDataTbl(col_zangyo_kbn + 1,xIdx)
				
				'特殊日付from
				agDataSetTbl(col_date_sta,row)=agDataTbl(col_date_sta + 1,xIdx)
				'特殊日付to
				agDataSetTbl(col_date_end,row)=agDataTbl(col_date_end + 1,xIdx)
				
				'基本単価UP設定(率の場合Up率を%表示)
				agDataSetTbl(col_tankaBase_value,row)=afGetTankaUpValue( _
					agDataTbl(col_tankaBase_kbn + 1,xIdx),agDataTbl(col_tankaBase_value + 1,xIdx))
				'基本単価UP設定区分
				agDataSetTbl(col_tankaBase_kbn,row)=agDataTbl(col_tankaBase_kbn + 1,xIdx)

				'特定単価UP区分
				if agDataTbl(col_TokutanUp_kbn + 1,xIdx)="1" then
					agDataSetTbl(col_TokutanUp_kbn,row)="checked"
				else
					agDataSetTbl(col_TokutanUp_kbn,row)=""
				end if
				
				xIdx = xIdx + 1 
			Loop
		case SQL_DATA_NONE
			'データなしの場合はさらに上位からデータを抽出
			if xGyotaiCd <> 0 then
				if afGetUpperData(xKigyoCd, 0) = false then
					exit function
				end if
			else
				if afGetUpperData(0, 0) = false then
					exit function
				end if
			end if
		case SQL_NG
			exit function
		end select
	else
'2006/05/23 Ver 6.5.11 by T.Yoshimura----END
		'M_勤怠基本からデータを抽出
		xStr = "SELECT 単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間"
		xStr = xStr & ",深夜区分1,深夜区分2,深夜区分3,深夜区分4"
		xStr = xStr & " FROM M_勤怠基本"
		xStr = xStr & " WHERE 企業CD=" & Session("wk_ComCD")
			
		'データ取得
		select case cfMkArraySearchData(xStr,RecCnt,agDataTbl,false)
		case SQL_SUCCESS
			
			'M_勤怠基本に単価１～４開始時間が設定されている場合
			'基本にﾃﾞﾌｫﾙﾄ表示する。
			if agDataTbl(0,0) <> "" then 
				agDataSetTbl(col_tanka1_jikan,row_kihon)=agDataTbl(0,0)
			end if
			agDataSetTbl(col_tanka2_jikan,row_kihon)=agDataTbl(1,0)
			agDataSetTbl(col_tanka3_jikan,row_kihon)=agDataTbl(2,0)
			agDataSetTbl(col_tanka4_jikan,row_kihon)=agDataTbl(3,0)
			agDataSetTbl(col_tanka1_sinya,row_kihon)=agDataTbl(4,0)
			agDataSetTbl(col_tanka2_sinya,row_kihon)=agDataTbl(5,0)
			agDataSetTbl(col_tanka3_sinya,row_kihon)=agDataTbl(6,0)
			agDataSetTbl(col_tanka4_sinya,row_kihon)=agDataTbl(7,0)
			
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
		case SQL_DATA_NONE
			'M_勤怠基本にも未設定の場合
			'基本には規定値をデフォルト表示する
			agDataSetTbl(col_tanka1_jikan,row_kihon)="05:00"
			agDataSetTbl(col_tanka2_jikan,row_kihon)="22:00"
			agDataSetTbl(col_tanka3_jikan,row_kihon)=""
			agDataSetTbl(col_tanka4_jikan,row_kihon)=""
			agDataSetTbl(col_tanka1_sinya,row_kihon)=0
			agDataSetTbl(col_tanka2_sinya,row_kihon)=1
			agDataSetTbl(col_tanka3_sinya,row_kihon)=0
			agDataSetTbl(col_tanka4_sinya,row_kihon)=0
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
			
		case SQL_NG
			'エラー
			
'2006/05/23 Ver 6.5.11 by T.Yoshimura----BEGIN
'			call asDisplayMsg(99)
'2006/05/23 Ver 6.5.11 by T.Yoshimura----END
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(err.number, "afGetUpperData(popmeisai.asp):ﾃﾞｰﾀ取得[" & err.Description & "]", "Error","gmf590")
			exit function
			
		end select

'2006/05/23 Ver 6.5.11 by T.Yoshimura----BEGIN
	end if
	
	afGetUpperData = true
	
end function

function afGetTankaUpValue(xTankaKbn,xInValue)
'************************************************************************
'*  関数名      : afGetTankaUpValue()
'*  版数        : 001
'*  機能概要    : ～UP設定区分の設定用の値を取得(率の場合Up率を%表示)
'*  引数        : xTankaKbn 単価区分(IN)
'*              : xInValue M_単価時間設定より取得した値(IN)
'*  戻り値      : 設定用の値
'*  備考        :
'*  更新履歴    : 2006/05/23 Ver 6.5.11 サブルーチン化 by T.Yoshimura
'************************************************************************
	if xTankaKbn = "1" then
		afGetTankaUpValue = ccur(xInValue)*100
	else
		afGetTankaUpValue = xInValue
	end if
end function

'2006/05/23 Ver 6.5.11 by T.Yoshimura----END

Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
'HTML作成
Dim i
Dim intColIndex
Dim intRowIndex
Dim intRowIndex2
Dim intColIndex2

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asHTML(popmeisai.asp):HTML出力", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin2;

//入力チェック(数字のチェック)
function asNumChk()
{
var xIdx;
var xIdx2;
	
	//数値の妥当性
	for (xIdx=1;xIdx<=6;xIdx++){
		for (xIdx2=1;xIdx2<=4;xIdx2++){
			if(frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value!= ""){
				if(csFuncIsNumeric2(frmMeisai.elements["txtUp"+xIdx+xIdx2],6,0)!= true){
						return false;
				}
				if (frmMeisai.elements["txtUp"+xIdx+xIdx2].value < 0){
					alert("単価"+xIdx2+"の設定が誤っています");
					frmMeisai.elements["txtUp"+xIdx+xIdx2].focus();
					return false;
				}
			}	
		}
		if(frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value!= ""){
			if(csFuncIsNumeric2(frmMeisai.elements["txtUp"+xIdx+"5"],6,0)!= true){
				return false;
			}
			if (frmMeisai.elements["txtUp"+xIdx+"5"].value < 0){
				alert("残業単価の設定が誤っています");
				frmMeisai.elements["txtUp"+xIdx+"5"].focus();
				return false;
			}
		}
	}
	//数値の妥当性
	for (xIdx=2;xIdx<=6;xIdx++){
		if(frmMeisai.elements["txtBaseUp"+xIdx].value!= ""){
			if(csFuncIsNumeric2(frmMeisai.elements["txtBaseUp"+xIdx],6,0)!= true){
				return false;
			}
			if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value==""){
				alert("単価時刻1を入力してください");
				frmMeisai.elements["selHour"+xIdx+"1"].focus();
				return false;
			}
		}
	}
	return true;
}

//時刻設定
function SetTime(xHour,xMin){
	if (xHour=="" || xMin==""){return("")}
	return(xHour + ':' + xMin);
}

//日付設定
function SetDays(xMonth,xDay){
	if (xMonth=="" || xDay==""){return("")}
	return(xMonth + '/' + xDay);
}

function afInputChk(){
var xIdx;
var xIdx2;

	for (xIdx=1;xIdx<=6;xIdx++){
		for (xIdx2=1;xIdx2<=4;xIdx2++){
			if (frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value=="" && (frmMeisai.elements["txtUp"+xIdx+xIdx2].value!="" || frmMeisai.elements["sinya"+xIdx+xIdx2].value!="0")){
				alert("単価時刻"+xIdx2+"を入力してください");
				frmMeisai.elements["selHour"+xIdx+xIdx2].focus();
				return false;
			}
		}
		if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value=="" && frmMeisai.elements["txtUp"+xIdx+"5"].value!=""){
			alert("単価時刻1を入力してください");
			frmMeisai.elements["selHour"+xIdx+"1"].focus();
			return false;
		}
	}
	return true;		
}

function afChkTankaTime(){
var xIdx;
var xIdx2;
var xSinya_On;
var xSinya_Off;

xArry=new Array;

//単価時間のペアチェック
	for (xIdx=1;xIdx<=6;xIdx++){
		for (xIdx2=1;xIdx2<=4;xIdx2++){
			if ((frmMeisai.elements["selHour"+xIdx+xIdx2].value!="" && frmMeisai.elements["selMin"+xIdx+xIdx2].value=="") ||
			   (frmMeisai.elements["selHour"+xIdx+xIdx2].value=="" && frmMeisai.elements["selMin"+xIdx+xIdx2].value!="")){
				alert("単価時刻"+xIdx2+"の設定が誤っています");
				if (frmMeisai.elements["selHour"+xIdx+xIdx2].value==""){
			  		document.frmMeisai.elements["selHour"+xIdx+xIdx2].focus();
			  	}
			  	else{
			  		document.frmMeisai.elements["selMin"+xIdx+xIdx2].focus();
			  	}
			  	return ;
			}
		}
	}	

//単価時間の入力順序チェック
	for (xIdx=1;xIdx<=6;xIdx++){
		for (xIdx2=1;xIdx2<=3;xIdx2++){	
			if (frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value==""){
				if (frmMeisai.elements["hidJikyuTanka"+xIdx+(xIdx2+1)].value!=""){
					alert("単価時刻は1から順に入力してください");
					frmMeisai.elements["selHour"+xIdx+"1"].focus();
					return ;
				}
			}
		}
	}	

//数値チェック
	if(asNumChk()==false){
		return ;
	}
//深夜単価チェック
	for (xIdx2=1;xIdx2<=6;xIdx2++){
		for (xIdx=1;xIdx<=4;xIdx++){
			if(frmMeisai.elements["sinya"+xIdx2+xIdx].value=="1"){
				if(frmMeisai.elements["txtUp"+xIdx2+xIdx].value == "" || frmMeisai.elements["txtUp"+xIdx2+xIdx].value < 25){
					if (confirm("深夜単価が労働基準法に準じていません。宜しいでしょうか？")==false){
						frmMeisai.elements["txtUp"+xIdx2+xIdx].focus();
						return false;
					}
				}
			}
		}
	}

//残業単価チェック
	for (xIdx=1;xIdx<=6;xIdx++){
		if(frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value != "" && frmMeisai.elements["selUp"+xIdx+"5"].value == 1){
			if(frmMeisai.elements["txtUp"+xIdx+"5"].value == "" || frmMeisai.elements["txtUp"+xIdx+"5"].value < 25){
				if (confirm("残業単価が労働基準法に準じていません。宜しいでしょうか？")==false){
					frmMeisai.elements["txtUp"+xIdx+"5"].focus();
					return false;
				}
			}
		}
	}
	
//入力関連チェック
	if (afInputChk()==false){
		return;
	}

//単価時間入力時の月日チェック
	for (xIdx=4;xIdx<=6;xIdx++){
		if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value!=""){
			
			for (xIdx2=5;xIdx2<=6;xIdx2++){
				if (frmMeisai.elements["hidSpJikyuDay"+xIdx+xIdx2].value==""){
					alert("期間を入力してください");
					frmMeisai.elements["selMonth"+xIdx+xIdx2].focus();
					return ;
				}
			}
		}
	}		

//時間の範囲チェック
	for (xIdx=1;xIdx<=6;xIdx++){
		if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value!=""){
			xArry[xIdx,1]=frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value
			for (xIdx2=2;xIdx2<=4;xIdx2++){	
				if (frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value!=""){
					if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value>frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value){
						xArry[xIdx,xIdx2]=(Number(frmMeisai.elements["selHour"+xIdx+xIdx2].value)+24+":"+frmMeisai.elements["selMin"+xIdx+xIdx2].value);}
					else{
						xArry[xIdx,xIdx2]=frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value}
					if (xArry[xIdx,xIdx2-1]>=xArry[xIdx,xIdx2]){
							alert("単価時刻の設定が誤っています");
							frmMeisai.elements["selHour"+xIdx+xIdx2].focus();
						return ;
					}		
				}	
			}
		}		
	}		

//深夜時間設定チェック
	for (xIdx=1;xIdx<=6;xIdx++){
		xSinya_On1 = 0;
		xSinya_On2 = 0;
		xSinya_Off1 = 0;		
		xSinya_Off2 = 0;		
		for (xIdx2=1;xIdx2<=4;xIdx2++){	
			if (frmMeisai.elements["hidJikyuTanka"+xIdx+xIdx2].value!=""){
				//深夜
				if (frmMeisai.elements["sinya"+xIdx+xIdx2].value=="0"){
					if (xSinya_On1 == 0 || xIdx2 == xSinya_On1 + 1){
						xSinya_On1 = xIdx2;
					}
					else {
						if (xSinya_On2 == 0 || xIdx2 == xSinya_On2 + 1){
							xSinya_On2 = xIdx2;
						}
					}
				}
				else {
					if (xSinya_Off1 == 0 || xIdx2 == xSinya_Off1 + 1){
						xSinya_Off1 = xIdx2;
					}
					else {
						if (xSinya_Off2 == 0 || xIdx2 == xSinya_Off2 + 1){
							xSinya_Off2 = xIdx2;
						}
					}
				}
			}
		}
		if (xSinya_On1 > 0 && xSinya_On2 > 0 && xSinya_Off1 > 0 && xSinya_Off2 > 0){
			alert("深夜区分の設定が誤っています");
			frmMeisai.elements["sinya"+xIdx+"1"].focus();
			return;
		}
	}
	
	if(asDateCheck()==false){
		return false;
	}
	
	if (FuncChkDateFrTo()==false){
		return false;
	}
	
	frmMeisai.submit();
	
	return true;		
}

function asDateCheck(){
var xIdx;
var xIdx2;

//日付指定時の単価の有無チェック
	for (xIdx=4;xIdx<=6;xIdx++){
		if (frmMeisai.elements["hidJikyuTanka"+xIdx+"1"].value==""){
			for (xIdx2=5;xIdx2<=6;xIdx2++){
				if (frmMeisai.elements["hidSpJikyuDay"+xIdx+xIdx2].value!=""){
					alert("単価時刻を入力してください");
					frmMeisai.elements["selHour"+xIdx+"1"].focus();
					return false;
				}
			}
		}
	}		

//日付のペアチェック
	for (xIdx=4;xIdx<=6;xIdx++){
		for (xIdx2=5;xIdx2<=6;xIdx2++){
			if ((frmMeisai.elements["selMonth"+xIdx+xIdx2].value!="" && frmMeisai.elements["selDay"+xIdx+xIdx2].value=="") ||
			   (frmMeisai.elements["selMonth"+xIdx+xIdx2].value=="" && frmMeisai.elements["selDay"+xIdx+xIdx2].value!="")){
				alert("日付の設定が誤っています");
				if (frmMeisai.elements["selMonth"+xIdx+xIdx2].value==""){
			  		document.frmMeisai.elements["selMonth"+xIdx+xIdx2].focus();
			  	}
			  	else{
			  		document.frmMeisai.elements["selDay"+xIdx+xIdx2].focus();
			  	}	
				return false;}
		}	
	}	

//日付のFrom-Toチェック
	for (xIdx=4;xIdx<=6;xIdx++){
		if ((frmMeisai.elements["hidSpJikyuDay"+xIdx+"5"].value!= "" && frmMeisai.elements["hidSpJikyuDay"+xIdx+"6"].value== "") ||
		   (frmMeisai.elements["hidSpJikyuDay"+xIdx+"5"].value=="" && frmMeisai.elements["hidSpJikyuDay"+xIdx+"6"].value!="")){
			alert("日付の設定が誤っています");
			if (frmMeisai.elements["hidSpJikyuDay"+xIdx+"5"].value==""){
		  		document.frmMeisai.elements["selMonth"+xIdx+"5"].focus();
		  	}
		  	else{
		  		document.frmMeisai.elements["selMonth"+xIdx+"6"].focus();
		  	}	
			return false;
		}
	}	

//日付の妥当性チェック
	for (xIdx=4;xIdx<=6;xIdx++){
		for (xIdx2=5;xIdx2<=6;xIdx2++){
			if(frmMeisai.elements["hidSpJikyuDay"+xIdx+xIdx2].value!= ""){
				if(FuncChkDate(frmMeisai.elements["selMonth" + xIdx+xIdx2],frmMeisai.elements["selDay" + xIdx+xIdx2])!= true){
					frmMeisai.elements["selMonth"+xIdx+xIdx2].focus();
					return false;
				}	
			}	
		}	
	}
	return true;
}

function FuncChkDate(xMonth,xDay)
{
	var xYear=2004;
	var xMonth=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		return false;
	}
	return true;
}

function FuncChkDateFrTo()
{	
var xIdx;
xDateFr = new Array(4);
xDateTo = new Array(4);
var xNenmatagiCnt=0;
var xNenmatagiIdx=0;
var xMaxIdx=4;
var xMinIdx=4;
var xSetCnt=0;

	if (frmMeisai.elements["selMonth" + "5" + "5"].value + frmMeisai.elements["selDay" + "5" + "5"].value == "" 
			&& frmMeisai.elements["selMonth" + "6" + "5"].value + frmMeisai.elements["selDay" + "6" + "5"].value == ""){
		return true;
	}
	
	if ((frmMeisai.elements["selMonth" + "4" + "5"].value + frmMeisai.elements["selDay" + "4" + "5"].value == "") || 
			(frmMeisai.elements["selMonth" + "5" + "5"].value + frmMeisai.elements["selDay" + "5" + "5"].value == "" && 
			 frmMeisai.elements["selMonth" + "6" + "5"].value + frmMeisai.elements["selDay" + "6" + "5"].value != "")){
		alert("ＳＰ単価は１から順に設定してください");
		document.frmMeisai.elements["selMonth"+"4"+"5"].focus();
		return false;
	}

	for (xIdx=4;xIdx<=6;xIdx++){
		if(frmMeisai.elements["hidSpJikyuDay"+xIdx+5].value!= ""){
			if (frmMeisai.elements["selMonth" + xIdx+"5"].value + frmMeisai.elements["selDay" + xIdx+"5"].value 
					> frmMeisai.elements["selMonth" + xIdx+"6"].value + frmMeisai.elements["selDay" + xIdx+"6"].value){
				xNenmatagiCnt += 1;
				xNenmatagiIdx = xIdx;
			}
			else {
				if (frmMeisai.elements["selMonth" + xMinIdx+"5"].value + frmMeisai.elements["selDay" + xMinIdx + "5"].value 
						> frmMeisai.elements["selMonth" + xIdx + "5"].value + frmMeisai.elements["selDay" + xIdx + "5"].value){
					xMinIdx = xIdx;
				}
				if (frmMeisai.elements["selMonth" + xMaxIdx+"5"].value + frmMeisai.elements["selDay" + xMaxIdx + "5"].value 
						< frmMeisai.elements["selMonth" + xIdx+"5"].value + frmMeisai.elements["selDay" + xIdx + "5"].value){
					xMaxIdx = xIdx;
				}
			}
			xSetCnt += 1;
		}	
	}
	
	if (xNenmatagiCnt >= 2){
		alert("ＳＰ単価の期間が重複しています");
		document.frmMeisai.elements["selMonth"+"4"+"5"].focus();
		return false;
	}

	//年月ソート
	if (xNenmatagiCnt == 1){
		xDateFr[4]=frmMeisai.elements["selMonth" + xNenmatagiIdx + "5"].value + frmMeisai.elements["selDay" + xNenmatagiIdx + "5"].value;
		xDateTo[4]=frmMeisai.elements["selMonth" + xNenmatagiIdx + "6"].value + frmMeisai.elements["selDay" + xNenmatagiIdx + "6"].value;
		xDateFr[5]=frmMeisai.elements["selMonth" + xMinIdx + "5"].value + frmMeisai.elements["selDay" + xMinIdx + "5"].value;
		xDateTo[5]=frmMeisai.elements["selMonth" + xMinIdx + "6"].value + frmMeisai.elements["selDay" + xMinIdx + "6"].value;
		if (xSetCnt == 3){
			xDateFr[6]=frmMeisai.elements["selMonth" + xMaxIdx + "5"].value + frmMeisai.elements["selDay" + xMaxIdx + "5"].value;
			xDateTo[6]=frmMeisai.elements["selMonth" + xMaxIdx + "6"].value + frmMeisai.elements["selDay" + xMaxIdx + "6"].value;
		}
	}
	else {
		xDateFr[4]=frmMeisai.elements["selMonth" + xMinIdx + "5"].value + frmMeisai.elements["selDay" + xMinIdx + "5"].value;
		xDateTo[4]=frmMeisai.elements["selMonth" + xMinIdx + "6"].value + frmMeisai.elements["selDay" + xMinIdx + "6"].value;
		if (xSetCnt == 2){
			xDateFr[5]=frmMeisai.elements["selMonth" + xMaxIdx + "5"].value + frmMeisai.elements["selDay" + xMaxIdx + "5"].value;
			xDateTo[5]=frmMeisai.elements["selMonth" + xMaxIdx + "6"].value + frmMeisai.elements["selDay" + xMaxIdx + "6"].value;
		}
		else {
			xDateFr[6]=frmMeisai.elements["selMonth" + xMaxIdx + "5"].value + frmMeisai.elements["selDay" + xMaxIdx + "5"].value;
			xDateTo[6]=frmMeisai.elements["selMonth" + xMaxIdx + "6"].value + frmMeisai.elements["selDay" + xMaxIdx + "6"].value;
//			if ((xMinIdx == 4 || xMaxIdx == 4) && (xMinIdx == 6 || xMaxIdx == 6)){
			if (xMinIdx != 6 && xMaxIdx != 6) {
				xDateFr[5]=frmMeisai.elements["selMonth" + "6" + "5"].value + frmMeisai.elements["selDay" + "6" + "5"].value;
				xDateTo[5]=frmMeisai.elements["selMonth" + "6" + "6"].value + frmMeisai.elements["selDay" + "6" + "6"].value;
			}
//			if ((xMinIdx == 5 || xMaxIdx == 5) && (xMinIdx == 6 || xMaxIdx == 6)){
			if (xMinIdx != 4 && xMaxIdx != 4) {
				xDateFr[5]=frmMeisai.elements["selMonth" + "4" + "5"].value + frmMeisai.elements["selDay" + "4" + "5"].value;
				xDateTo[5]=frmMeisai.elements["selMonth" + "4" + "6"].value + frmMeisai.elements["selDay" + "4" + "6"].value;
			}
//			if ((xMinIdx == 4 || xMaxIdx == 4) && (xMinIdx == 5 || xMaxIdx == 5)){
			if (xMinIdx != 5 && xMaxIdx != 5) {
				xDateFr[5]=frmMeisai.elements["selMonth" + "5" + "5"].value + frmMeisai.elements["selDay" + "5" + "5"].value;
				xDateTo[5]=frmMeisai.elements["selMonth" + "5" + "6"].value + frmMeisai.elements["selDay" + "5" + "6"].value;
			}
		}
	}

	//重複チェック
	if (xNenmatagiCnt == 0){
		if (xDateFr[6]==null){
			if (xDateTo[4] < xDateFr[5]){
				return true;
			}
		}
		else {
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[6]){
				return true;
			}
		}
	}
	else {
		if (xDateFr[6]==null){
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[4]){
				return true;
			}
		}
		else {
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[6] && xDateTo[6] < xDateFr[4]){
				return true;
			}
		}
	}
	
	alert("ＳＰ単価の期間が重複しています");
	document.frmMeisai.elements["selMonth"+"4"+"5"].focus();
	
	return false;
}

function afCpyTime(xKbn)
{
var xIdx;
var change_flg = false;
	
	for (xIdx=1;xIdx<=4;xIdx++){
		
		if (frmMeisai.elements["selUp"+xKbn+xIdx].value!=frmMeisai.elements["selUp1"+xIdx].value || 
				frmMeisai.elements["selHour"+xKbn+xIdx].value!=frmMeisai.elements["selHour1"+xIdx].value ||
				frmMeisai.elements["selMin"+xKbn+xIdx].value!=frmMeisai.elements["selMin1"+xIdx].value ||
				frmMeisai.elements["txtUp"+xKbn+xIdx].value!=frmMeisai.elements["txtUp1"+xIdx].value ||
				frmMeisai.elements["hidJikyuTanka"+xKbn+xIdx].value!=frmMeisai.elements["hidJikyuTanka1"+xIdx].value ||
				frmMeisai.elements["sinya"+xKbn+xIdx].value!=frmMeisai.elements["sinya1"+xIdx].value){
			change_flg = true;
			break;
		}
	}
	
	if (frmMeisai.elements["selUp"+xKbn+"5"].value!=frmMeisai.elements["selUp15"].value ||
			frmMeisai.elements["txtUp"+xKbn+"5"].value!=frmMeisai.elements["txtUp15"].value		
		){
		change_flg = true;
	}
	
	if (change_flg == true){
		//画面クリア確認
		if (afChkClear(xKbn) == false){return true;}
	}
	
	for (xIdx=1;xIdx<=4;xIdx++){
		frmMeisai.elements["selHour"+xKbn+xIdx].value=frmMeisai.elements["selHour1"+xIdx].value;
		frmMeisai.elements["selMin"+xKbn+xIdx].value=frmMeisai.elements["selMin1"+xIdx].value;
		frmMeisai.elements["hidJikyuTanka"+xKbn+xIdx].value=frmMeisai.elements["hidJikyuTanka1"+xIdx].value;
		frmMeisai.elements["txtUp"+xKbn+xIdx].value=frmMeisai.elements["txtUp1"+xIdx].value;
		frmMeisai.elements["sinya"+xKbn+xIdx].value=frmMeisai.elements["sinya1"+xIdx].value;
		if (frmMeisai.elements["sinya1"+xIdx].value == "0"){
			frmMeisai.elements["sinya"+xKbn+xIdx].checked = false;
		}
		else {
			frmMeisai.elements["sinya"+xKbn+xIdx].checked = true;
		}
		frmMeisai.elements["selUp"+xKbn+xIdx].value=frmMeisai.elements["selUp1"+xIdx].value;
	}
	frmMeisai.elements["txtUp"+xKbn+"5"].value=frmMeisai.elements["txtUp15"].value;
	
	frmMeisai.elements["selUp"+xKbn+"5"].value=frmMeisai.elements["selUp15"].value;
	return true;
}

function afSinyaTime(xKbn)
{
var xIdx;
	
	if (frmMeisai.elements["selUp"+xKbn+"1"].value==1 && 
			frmMeisai.elements["selHour"+xKbn+"1"].value=="05" &&
			frmMeisai.elements["selMin"+xKbn+"1"].value=="00" &&
			frmMeisai.elements["txtUp"+xKbn+"1"].value=="" &&
			frmMeisai.elements["hidJikyuTanka"+xKbn+"1"].value=="05:00" && 
			frmMeisai.elements["sinya"+xKbn+"1"].value=="0" && 
		frmMeisai.elements["selUp"+xKbn+"2"].value==1 &&
			frmMeisai.elements["selHour"+xKbn+"2"].value=="22" &&
			frmMeisai.elements["selMin"+xKbn+"2"].value=="00" &&
			frmMeisai.elements["txtUp"+xKbn+"2"].value=="25" &&
			frmMeisai.elements["hidJikyuTanka"+xKbn+"2"].value=="22:00" &&
			frmMeisai.elements["sinya"+xKbn+"2"].value=="1" && 
		frmMeisai.elements["selUp"+xKbn+"3"].value==1 &&
			frmMeisai.elements["selHour"+xKbn+"3"].value=="" &&
			frmMeisai.elements["selMin"+xKbn+"3"].value=="" &&
			frmMeisai.elements["txtUp"+xKbn+"3"].value=="" &&
			frmMeisai.elements["hidJikyuTanka"+xKbn+"3"].value=="" &&
			frmMeisai.elements["sinya"+xKbn+"3"].value=="0" && 
		frmMeisai.elements["selUp"+xKbn+"4"].value==1 &&
			frmMeisai.elements["selHour"+xKbn+"4"].value=="" &&
			frmMeisai.elements["selMin"+xKbn+"4"].value=="" &&
			frmMeisai.elements["txtUp"+xKbn+"4"].value=="" &&
			frmMeisai.elements["hidJikyuTanka"+xKbn+"4"].value=="" &&
			frmMeisai.elements["sinya"+xKbn+"4"].value=="0" && 
		frmMeisai.elements["selUp"+xKbn+"5"].value==1 &&
			frmMeisai.elements["txtUp"+xKbn+"5"].value=="25"		
		){
		return true;
	}
	
	if (afChkClear(xKbn) == false){return true;}

	frmMeisai.elements["selUp"+xKbn+"1"].value=1;
	frmMeisai.elements["selHour"+xKbn+"1"].value="05";
	frmMeisai.elements["selMin"+xKbn+"1"].value="00";
	frmMeisai.elements["txtUp"+xKbn+"1"].value="";
	frmMeisai.elements["hidJikyuTanka"+xKbn+"1"].value="05:00";
	frmMeisai.elements["sinya"+xKbn+"1"].value = "0"
	frmMeisai.elements["sinya"+xKbn+"1"].checked = false;
			
	frmMeisai.elements["selUp"+xKbn+"2"].value=1;
	frmMeisai.elements["selHour"+xKbn+"2"].value="22";
	frmMeisai.elements["selMin"+xKbn+"2"].value="00";
	frmMeisai.elements["txtUp"+xKbn+"2"].value="25";
	frmMeisai.elements["hidJikyuTanka"+xKbn+"2"].value="22:00";
	frmMeisai.elements["sinya"+xKbn+"2"].value="1"
	frmMeisai.elements["sinya"+xKbn+"2"].checked = true;
	
	for (xIdx=3;xIdx<=4;xIdx++){
		frmMeisai.elements["selUp"+xKbn+xIdx].value=1;
		frmMeisai.elements["selHour"+xKbn+xIdx].value="";
		frmMeisai.elements["selMin"+xKbn+xIdx].value="";
		frmMeisai.elements["txtUp"+xKbn+xIdx].value="";
		frmMeisai.elements["hidJikyuTanka"+xKbn+xIdx].value="";
		frmMeisai.elements["sinya"+xKbn+xIdx].value="0"
		frmMeisai.elements["sinya"+xKbn+xIdx].checked = false;
	}

	frmMeisai.elements["selUp"+xKbn+"5"].value=1;
	frmMeisai.elements["txtUp"+xKbn+"5"].value="25";
	
	return true;
}

function afClear(xKbn)
{
var xIdx;
	
	for (xIdx=1;xIdx<=4;xIdx++){
		frmMeisai.elements["selUp"+xKbn+xIdx].value=1;
		frmMeisai.elements["selHour"+xKbn+xIdx].value="";
		frmMeisai.elements["selMin"+xKbn+xIdx].value="";
		frmMeisai.elements["txtUp"+xKbn+xIdx].value="";
		frmMeisai.elements["hidJikyuTanka"+xKbn+xIdx].value="";
		frmMeisai.elements["sinya"+xKbn+xIdx].value="0"
		frmMeisai.elements["sinya"+xKbn+xIdx].checked = false;
	}

	frmMeisai.elements["selUp"+xKbn+"5"].value=1;
	frmMeisai.elements["txtUp"+xKbn+"5"].value="";
	
	frmMeisai.elements["selBaseUp"+xKbn].value=1;
	frmMeisai.elements["txtBaseUp"+xKbn].value="";
	if (xKbn>1) {
		frmMeisai.elements["chkTokuUp"+xKbn].checked = false;
	}
	
	if (xKbn>3) {
		frmMeisai.elements["selMonth"+xKbn+"5"].value="";
		frmMeisai.elements["selDay"+xKbn+"5"].value="";
		frmMeisai.elements["hidSpJikyuDay"+xKbn+"5"].value=""
		frmMeisai.elements["selMonth"+xKbn+"6"].value="";
		frmMeisai.elements["selDay"+xKbn+"6"].value="";
		frmMeisai.elements["hidSpJikyuDay"+xKbn+"6"].value=""
	}
	
	return true;
}

function afChkClear(xKbn)
{
var xIdx;
var change_flg = false;
	
	//単価１～４
	for (xIdx=1;xIdx<=4;xIdx++){
		//項目に値が設定されている場合
		if (frmMeisai.elements["selHour"+xKbn+xIdx].value != "" || frmMeisai.elements["selMin"+xKbn+xIdx].value != "" || frmMeisai.elements["txtUp"+xKbn+xIdx].value != ""){
			change_flg = true;
			break;
		}
	}
	
	//残業
	if (frmMeisai.elements["txtUp"+xKbn+5].value != ""){
		change_flg = true;
	}
	
	//月日
	if (xKbn >=4 && frmMeisai.elements["txtUp"+xKbn+5].value != ""){
		change_flg = true;
	}
	
	if (change_flg == true){
		if (confirm("入力中の内容は破棄されます。宜しいですか？")){
			return true;
		}			
		else 
		{
			return false;
		}		
	}
	else
	{
	return true;
	}
	
}

//2005/04/11 削除ボタン追加対応 by goto ----s
function afChkSakujo(){
	//削除確認
	<% csAskDel "document.frmMeisai.btnSakujo" %>

	//値を取得
	document.frmMeisai.hidPhase.value=2;

	frmMeisai.submit();

	return true;

}
//2005/04/11 削除ボタン追加対応 by goto ----e

function afFmtTanka(){
}

function afChkTanka(){
	var tanka			
	return true;
}

//ﾍﾙﾌﾟｳｲﾝﾄﾞｳを開く
function afOpenWindow()
{
	var url
	var option
	url = 'subwin.asp'

<% '2006/05/22 Ver 6.5.11 by T.Yoshimura----MODIFY [height=355] => [height=360] %>
	option = 'width=560,height=470,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin2 = window.open(url,'subWindow2',option)
}

//ﾍﾙﾌﾟｳｲﾝﾄﾞｳを閉じる
function afCloseWindow()
{
	if (subWin2==null){
		return true;
	}
	if (subWin2.closed){
		return true;
	}else{
		subWin2.close();
	}
}

function afSinyaCheck(pCol,pRow)
{
	//深夜区分にチェックがされている場合
	if (frmMeisai.elements["sinya"+pCol+pRow].checked){
		frmMeisai.elements["sinya"+pCol+pRow].value = "1";
	}
	else {
		frmMeisai.elements["sinya"+pCol+pRow].value = "0";
	}
	return true;
}


function afReset()
{
	frmMeisai.reset();
	for (xRow=1;xRow<=4;xRow++){
		for (xCol=1;xCol<=6;xCol++){
			afSinyaCheck(xCol,xRow);
		}		
	}
}

<% call csFuncIsCode %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%	call cfFormatNumber 
	call cfChgStrToNum 
	Dim xSpace 
	Dim xIntIdx
	Dim xCheck(1)
	
		xCheck(0)=""
		xCheck(1)="checked"
		
	xSpace = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" 

%>
 
</head>

<body onunload="afCloseWindow();">
<form action="popmeisai.asp" method="POST" name="frmMeisai" target="fraPopMeisai" onsubmit="return false">
	<!--ヘッダー部-->
	<a href="javascript:afOpenWindow();"><font color=red>設定方法/項目説明</font></a>
	<% if Request("hidGyotaiCd")<>"0" Then %>
		<table><tr><td>
			<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" >
			<tr height="20px" align="center">
			<% if Request("hidTenpoCd")<>"0" then	%>
				<td width="78px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">店舗設定</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>&nbsp;<%=agLoginNmTbl(2,0)%>&nbsp;</td></tr>
			<% else	%>
				<td width="78px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">業態設定</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>&nbsp;<%=agLoginNmTbl(1,0)%>&nbsp;</td></tr>
			<% end if	%>		
			</table></td>
		</table> 
	<% end if %>	
	</tr></table>
	
	<!--基本設定-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" width="700px">
	<!--見出し部-->
	<tr height="15px">
		<td width="10%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
			<font color="white">適用日</font></td>
		<td width="30%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3" rowspan="2">
			<input type="hidden" value="0" name="txtBaseUp1">
			<input type="hidden" value="0" name="selBaseUp1">
			<input type="hidden" value="0" name="chkTokuUp1">
			<font color="white">基本</font></td>
		<td width="18%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">土曜</font></td>
		<td width="18%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">日・祝日</font></td>
			
	<!--明細部-->
	<tr height="15px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td rowspan="6" width="10px"><font color="white">基本設定</font></td>
		<td noWrap align="left" ><font color="white">時間帯</font></td>
		<td noWrap width="15%" align="right"><font color="white">基本単価&nbsp;UP設定<br><input type="checkbox" name="chkTokuUp2" value="1" <%=agDataSetTbl(col_TokutanUp_kbn,1)%>>特定単価適用</font></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;"
			 name="txtBaseUp2" value="<%=cfSetNull(agDataSetTbl(col_tankaBase_value,1))%>" maxlength="6"></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<SELECT name="selBaseUp2" style="HEIGHT:22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_tankaBase_kbn,1)) %>		
			</SELECT></td>
		<td noWrap width="18%" align="right"><font color="white">基本単価&nbsp;UP設定<br><input type="checkbox" name="chkTokuUp3" value="1" <%=agDataSetTbl(col_TokutanUp_kbn,2)%>>特定単価適用</font></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" 
			 maxlength="6" name="txtBaseUp3" value="<%=cfSetNull(agDataSetTbl(col_tankaBase_value,2))%>"></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<SELECT name="selBaseUp3" style="HEIGHT: 22px;WIDTH: 100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_tankaBase_kbn,2)) %>		
			</SELECT></td></tr>
	</tr>

<% for intRowIndex = 1 to 4 %>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価<%=intRowIndex %></font></td>
	<% for intColIndex = 0 to 2 %>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="18%">
			<input type = "checkbox" name = "sinya<%=intColIndex+1 %><%=intRowIndex %>" onclick = "afSinyaCheck(<%=intColIndex+1%>,<%=intRowIndex%>);" 
				<%=xCheck(agDataSetTbl((intRowIndex-1) * 4 + 3,intColIndex))%> value = "<%=agDataSetTbl((intRowIndex-1) * 4 + 3,intColIndex)%>">
			<SELECT name="selHour<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH: 40px;"
			onchange="frmMeisai.hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>.value=SetTime(frmMeisai.selHour<%=intColIndex+1 %><%=intRowIndex %>.value,frmMeisai.selMin<%=intColIndex+1 %><%=intRowIndex %>.value);">
			<% '2005/04/11 企業の設定時のみだけでなく、業態・店舗の基本の単価他１時間帯設定リストからブランクをなくす by goto ---s %>
			<% 'if (intColIndex=0 and intRowIndex=1) and (Request("hidGyotaiCd")="0" and Request("hidTenpoCd")="0") then %>
			<%   if intColIndex=0 and intRowIndex=1 then %>
			<% '2005/04/11 企業の設定時のみだけでなく、業態・店舗の基本の単価他１時間帯設定リストからブランクをなくす by goto ---e %>
			<%	call asDropbox_time(0,agDataSetTbl((intRowIndex-1) * 4 ,intColIndex),false)
			 else 
				call asDropbox_time(0,agDataSetTbl((intRowIndex-1) * 4 ,intColIndex),True)
			 end if %>		
			</SELECT>：
			<SELECT name="selMin<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH: 40px;"
			onchange="frmMeisai.hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>.value=SetTime(frmMeisai.selHour<%=intColIndex+1 %><%=intRowIndex %>.value,frmMeisai.selMin<%=intColIndex+1 %><%=intRowIndex %>.value);">
			<% '2005/04/11 企業の設定時のみだけでなく、業態・店舗の基本の単価他１時間帯設定リストからブランクをなくす by goto ---s %>
			<% 'if (intColIndex=0 and intRowIndex=1) and (Request("hidGyotaiCd")="0" and Request("hidTenpoCd")="0") then %>
			<%   if intColIndex=0 and intRowIndex=1 then %>
			<% '2005/04/11 企業の設定時のみだけでなく、業態・店舗の基本の単価他１時間帯設定リストからブランクをなくす by goto ---e %>
			<%	call asDropbox_time(1,agDataSetTbl((intRowIndex-1) * 4,intColIndex),false)
			 else 
				call asDropbox_time(1,agDataSetTbl((intRowIndex-1) * 4,intColIndex),True)
			 end if %>		 
			</SELECT></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="6%">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" maxlength="6" 
			name="txtUp<%=intColIndex+1 %><%=intRowIndex %>" value="<%=cfSetNull(agDataSetTbl((intRowIndex-1) * 4 + 1,intColIndex))%>"></td>
		<td noWrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" width="6%">
			<SELECT name="selUp<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH: 100%;">
			<% call asDropbox_UpKbn(agDataSetTbl((intRowIndex-1) * 4 + 2,intColIndex)) %>		
			</SELECT></td>
		<input type="hidden" name="hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>" value="<% =agDataSetTbl((intRowIndex-1) * 4,intColIndex) %>"></td>
				
	<% next %>
	</tr> 
<% next %>
	<tr height="15px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">残業</font></td>
<% for intColIndex = 0 to 2 %>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" maxlength="6" 
			name="txtUp<%=intColIndex+1 %>5" value="<%=cfSetNull(agDataSetTbl(col_zangyo_value,intColIndex))%>"></td>
		<td noWrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<SELECT name="selUp<%=intColIndex+1 %>5" style="HEIGHT: 22px;WIDTH: 40px;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_zangyo_kbn,intColIndex)) %>		
			</SELECT></td>
<% next %>
	</tr> 
	<tr height="23px">
		<td colspan="2" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">入力支援</font></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnSinya1" value="労基" onclick="afSinyaTime(1);"></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnSinya2" value="労基" onclick="afSinyaTime(2);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnCopy2" value="複写" onclick="afCpyTime(2);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnClear2" value="クリア" onclick="afClear(2);"></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnSinya3" value="労基" onclick="afSinyaTime(3);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnCopy3" value="複写" onclick="afCpyTime(3);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnClear3" value="クリア" onclick="afClear(3);"></td></tr>
				
	</table>
	<br>
	<!--ＳＰ設定-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" width="700px">
	<!--見出し部-->
	<tr height="15px">
		<td width="10%" colspan="2" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">適用日</font></td>
		<td width="18%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ＳＰ１</font></td>
		<td width="18%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ＳＰ２</font></td>
		<td width="18%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ＳＰ３</font></td>
	<!--明細部-->
	<tr height="15px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td rowspan="6" widtH="10px"><font color="white">特殊設定</font></td>
		<td noWrap align="left" ><font color="white">時間帯</font></td>
		<td noWrap width="18%" align="right"><font color="white">基本単価&nbsp;UP設定<br><input type="checkbox" name="chkTokuUp4" value="1" <%=agDataSetTbl(col_TokutanUp_kbn,3)%>>特定単価適用</font></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" 
			 maxlength="6" name="txtBaseUp4" value="<%=cfSetNull(agDataSetTbl(col_tankaBase_value,3))%>"></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<SELECT name="selBaseUp4" style="HEIGHT: 22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_tankaBase_kbn,3)) %>		
			</SELECT></td>
		<td noWrap width="18%" align="right"><font color="white">基本単価&nbsp;UP設定<br><input type="checkbox" name="chkTokuUp5" value="1" <%=agDataSetTbl(col_TokutanUp_kbn,4)%>>特定単価適用</font></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;"  
			 maxlength="6" name="txtBaseUp5" value="<%=cfSetNull(agDataSetTbl(col_tankaBase_value,4))%>"></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<SELECT name="selBaseUp5" style="HEIGHT: 22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_tankaBase_kbn,4)) %>		
			</SELECT></td>
		<td noWrap width="18%" align="right"><font color="white">基本単価&nbsp;UP設定<br><input type="checkbox" name="chkTokuUp6" value="1" <%=agDataSetTbl(col_TokutanUp_kbn,5)%>>特定単価適用</font></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" 
			 maxlength="6" name="txtBaseUp6" value="<%=cfSetNull(agDataSetTbl(col_tankaBase_value,5))%>"></td>
		<td width="6%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<SELECT name="selBaseUp6" style="HEIGHT: 22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_tankaBase_kbn,5)) %>		
			</SELECT></td>
		</td></tr>

	</tr>
<% for intRowIndex = 1 to 4 %>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価<%=intRowIndex %></font></td>
<%		for intColIndex = 3 to 5 %>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type = "checkbox" name = "sinya<%=intColIndex+1 %><%=intRowIndex %>" onclick = "afSinyaCheck(<%=intColIndex+1%>,<%=intRowIndex%>);" 
			<%=xCheck(agDataSetTbl((intRowIndex-1) * 4 + 3,intColIndex))%> value = "<%=agDataSetTbl((intRowIndex-1) * 4 + 3,intColIndex)%>">
			<SELECT name="selHour<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH:40px;"
			onchange="frmMeisai.hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>.value=SetTime(frmMeisai.selHour<%=intColIndex+1 %><%=intRowIndex %>.value,frmMeisai.selMin<%=intColIndex+1 %><%=intRowIndex %>.value);">
			<%call asDropbox_time(0,agDataSetTbl((intRowIndex-1) * 4,intColIndex),True)%>
			</SELECT>：
			<SELECT name="selMin<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH:40px;"
			onchange="frmMeisai.hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>.value=SetTime(frmMeisai.selHour<%=intColIndex+1 %><%=intRowIndex %>.value,frmMeisai.selMin<%=intColIndex+1 %><%=intRowIndex %>.value);">
			<%call asDropbox_time(1,agDataSetTbl((intRowIndex-1) * 4,intColIndex),True)%>
			</SELECT></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" Align="right" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" maxlength="6" 
				name="txtUp<%=intColIndex+1 %><%=intRowIndex %>" value="<%=cfSetNull(agDataSetTbl((intRowIndex-1) * 4 + 1,intColIndex))%>"></td>
			<td noWrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<SELECT name="selUp<%=intColIndex+1 %><%=intRowIndex %>" style="HEIGHT: 22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl((intRowIndex-1) * 4 + 2,intColIndex)) %>		
			</SELECT></td>
			<input type="hidden" name="hidJikyuTanka<%=intColIndex+1 %><%=intRowIndex %>" value="<% =agDataSetTbl((intRowIndex-1) * 4,intColIndex)%>">
<%		next %>
		</tr> 
<% next %>
	<tr height="15px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">残業</font></td>
<% for intColIndex = 3 to 5 %>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" onfocus="this.select();" Style="ime-mode:disabled;WIDTH:100%;text-align:right;" maxlength="6" 
				name="txtUp<%=intColIndex+1 %>5" value="<%=cfSetNull(agDataSetTbl(col_zangyo_value,intColIndex))%>"></td>
		<td noWrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<SELECT name="selUp<%=intColIndex+1 %>5" style="HEIGHT: 22px;WIDTH:100%;">
			<% call asDropbox_UpKbn(agDataSetTbl(col_zangyo_kbn,intColIndex)) %>		
			</SELECT></td>
<% next %>
	</tr> 	
		
	<!--明細(月日)部-->
	<tr height="24"> 
		<td colspan="2" rowspan="2" align="center" nowrap bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>期間</font></td> 
<% for intColIndex = 3 to 5 %>
		<td colspan="3"　noWrap width="20%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<SELECT name="selMonth<%=intColIndex+1 %>5" style="HEIGHT: 22px;WIDTH: 40px;"
			onchange="frmMeisai.hidSpJikyuDay<%=intColIndex+1 %>5.value=SetDays(frmMeisai.selMonth<%=intColIndex+1 %>5.value,frmMeisai.selDay<%=intColIndex+1 %>5.value);">
			<%call asDropbox_Date(0,agDataSetTbl(col_date_sta,intColIndex),True)%>
			</SELECT>月
			<SELECT name="selDay<%=intColIndex+1 %>5" style="HEIGHT: 22px;WIDTH: 40px;"
			onchange="frmMeisai.hidSpJikyuDay<%=intColIndex+1 %>5.value=SetDays(frmMeisai.selMonth<%=intColIndex+1 %>5.value,frmMeisai.selDay<%=intColIndex+1 %>5.value);">
			<%call asDropbox_Date(1,agDataSetTbl(col_date_sta,intColIndex),True)%>
			</SELECT>日&nbsp;～
		</td>
		<input type="hidden" name="hidSpJikyuDay<%=intColIndex+1 %>5" value="<% =agDataSetTbl(col_date_sta,intColIndex)%>">
<% next %>
	</tr>
	<tr height="24"> 
	<% for intColIndex = 3 to 5 %>
		<td colspan="3"　noWrap width="20%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<SELECT name="selMonth<%=intColIndex+1 %>6" style="HEIGHT: 22px;WIDTH:40px;"
			onchange="frmMeisai.hidSpJikyuDay<%=intColIndex+1 %>6.value=SetDays(frmMeisai.selMonth<%=intColIndex+1 %>6.value,frmMeisai.selDay<%=intColIndex+1 %>6.value);">
			<%call asDropbox_Date(0,agDataSetTbl(col_date_end,intColIndex),True)%>
			</SELECT>月
			<SELECT name="selDay<%=intColIndex+1 %>6" style="HEIGHT: 22px;WIDTH:40px;;"
			onchange="frmMeisai.hidSpJikyuDay<%=intColIndex+1 %>6.value=SetDays(frmMeisai.selMonth<%=intColIndex+1 %>6.value,frmMeisai.selDay<%=intColIndex+1 %>6.value);">
			<%call asDropbox_Date(1,agDataSetTbl(col_date_end,intColIndex),True)%>
			</SELECT>日
		</td>
		<input type="hidden" name="hidSpJikyuDay<%=intColIndex+1 %>6" value="<% =agDataSetTbl(col_date_end,intColIndex)%>">
	<% next %>
	</tr>
	<tr height="15px">
		<td colspan="2" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">入力支援</font></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnSinya4" value="労基" onclick="afSinyaTime(4);">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnCopy4" value="複写" onclick="afCpyTime(4);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnClear4" value="クリア" onclick="afClear(4);"></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnSinya5" value="労基" onclick="afSinyaTime(5);">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnCopy5" value="複写" onclick="afCpyTime(5);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnClear5" value="クリア" onclick="afClear(5);"></td>
		<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnSinya6" value="労基" onclick="afSinyaTime(6);">
			<input type="button" style="HEIGHT: 20px;WIDTH: 40px;" name="btnCopy6" value="複写" onclick="afCpyTime(6);">
			<input type="button" style="HEIGHT:20px;WIDTH:40px;" name="btnClear6" value="クリア" onclick="afClear(6);"></td></tr></table>
	<table width="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_FIELD %> 
		 bordercolordark=<% = MASTER_TABLE_FIELD %> >
	</table>
	<!--ボタン部-->
	<br>

	<% '2005/04/11 削除ボタン追加＆更新,リセットボタンの大きさ、位置変更 by goto -----------s%>

	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="200px">
	<tr align="center">
		<td>
			<input type="button" style="HEIGHT: 25px; WIDTH: 110px;" name="btnKoushin" value="更新" onclick="afChkTankaTime();"></td> 
		<td>
			<input type="button" style="HEIGHT: 25px; WIDTH: 110px;" name="btnClear" value="入力リセット" onclick="afReset();"></td> 
		<% if agTankaTimeFlg = true and Request("hidGyotaiCd")<>"0" then %>
			<td>
				<input type="button" style="HEIGHT: 25px; WIDTH: 110px;" name="btnSakujo" value="削除" onclick="afChkSakujo();"></td>
		<% end if %>
	</tr>
	<% '2005/04/11 削除ボタン追加＆更新,リセットボタンの大きさ、位置変更 by goto -----------e%>
	
	</TABLE>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidGyotaiCd" value=<%=Request("hidGyotaiCd")%>>
	<input type="hidden" name="hidTenpoCd"value=<%=Request("hidTenpoCd")%>>
</form>
</body>
</html>

<%
End sub
%>

<%
Sub asDropbox_time(xSelect,xDefTime,xFlg)
'************************************************************************
'*  関数名　　: asDropbox_time() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(00:00～23:59)
'*  引数　　　: xSelect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻,xFlg:選択有無
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 選択無を追加 by 山村
'************************************************************************
Dim Inti
Dim Intj

	select case xSelect
	case 0
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for Inti=0 to 23
			if len(Inti) = 1 then
				Intj = "0" & Inti
			else
				Intj = Inti
			end if
			if cstr(Intj) = left(xDefTime,2) then%>
				<OPTION SELECTED value="<%=Intj%>"><%=Intj%></OPTION>
			<%else%>
				<OPTION value="<%=Intj%>"><%=Intj%></OPTION>
			<%end if
		next
	case 1
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for Inti=0 to 45 step 15
			if len(Inti) = 1 then
				Intj = "0" & Inti
			else
				Intj = Inti
			end if
			if cstr(Intj) = right(xDefTime,2) then%>
				<OPTION SELECTED value="<%=Intj%>"><%=Intj%></OPTION>
			<%else%>
				<OPTION value="<%=Intj%>"><%=Intj%></OPTION>
			<%end if
		next
	end select
End sub
%>

<%
Sub asDropbox_Date(xSelect,xDefTime,xFlg)
'************************************************************************
'*  関数名　　: asDropbox_Month() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(01～12,01～31)
'*  引数　　　: xSelect:月(=0)or日(=1)選択フラグ,
'*  　　　　　: xDefTime:デフォルト日付,
'*  　　　　　: xFlg:選択有無
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/02 Ver 1.0.0 By 元野
'************************************************************************
Dim IntiCnt
Dim IntjCnt

	select case xSelect
	case 0
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for IntiCnt=1 to 12
			if len(IntiCnt) = 1 then
				IntjCnt = "0" & IntiCnt
			else
				IntjCnt = IntiCnt
			end if
			if cstr(IntjCnt) = left(xDefTime,2) then%>
				<OPTION SELECTED value="<%=IntjCnt%>"><%=IntjCnt%></OPTION>
			<%else%>
				<OPTION value="<%=IntjCnt%>"><%=IntjCnt%></OPTION>
			<%end if
		next
	case 1
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for IntiCnt=1 to 31
			if len(IntiCnt) = 1 then
				IntjCnt = "0" & IntiCnt
			else
				IntjCnt = IntiCnt
			end if
			if cstr(IntjCnt) = right(xDefTime,2) then%>
				<OPTION SELECTED value="<%=IntjCnt%>"><%=IntjCnt%></OPTION>
			<%else%>
				<OPTION value="<%=IntjCnt%>"><%=IntjCnt%></OPTION>
			<%end if
		next
	end select
End sub
%>

<%
Sub asDropbox_min(xDefTime)
'************************************************************************
'*  関数名　　: asDropbox_min() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(15 or 30 or 60)
'*  引数　　　: xDefTime:デフォルト値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/23 Ver 2.0.0 45の削除  by 山村
'************************************************************************
	
	select case xDefTime
	case "15"
		%><OPTION SELECTED value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "30"
		%><OPTION value="15">15</OPTION><OPTION value="30" SELECTED>30</OPTION><OPTION value="60">60</OPTION><%
	case "60"
		%><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION SELECTED value="60">60</OPTION><%
	case else
		%><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	end select

End sub
%>

<%
Sub asDropbox_UpKbn(xDfaultKbn)
'************************************************************************
'*  関数名　　: asDropbox_UpKbn() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(0:額 or 1:率)
'*  引数　　　: xDfaultKbn:デフォルト値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/29 Ver 1.0.0 版数を001とする by nishimura
'************************************************************************
	
	select case xDfaultKbn
	case "0"
		%><OPTION SELECTED value=0>額</OPTION><OPTION value=1>率</OPTION><%
	case "1"
		%><OPTION value=0>額</OPTION><OPTION SELECTED value=1>率</OPTION><%
	end select

End sub
%>

<%
function asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/11/04 Ver 1.0.0 by 元野
'************************************************************************
    Dim apintRecCont
    Dim apintMsgCd
    
    asDataTouroku = false

	'データベース接続
'	call cfConnectDatabase

    objConn.BeginTrans

    '単価時間設定マスタ更新
    if asDataTouroku_TankaKihon = false then
        objConn.RollbackTrans
        exit function
    end if    
	
    objConn.CommitTrans

	'データベース接続解除
'	call cfCloseDatabase
	 
	asDataTouroku = true 
	
end function

function asDataTouroku_TankaKihon()
'************************************************************************
'*  関数名　　: function asDataTouroku_TankaKihon() 
'*  版数　　　: 001
'*  機能概要　: データ更新(単価時間設定)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/11/04 Ver 1.0.0  by 元野
'*  更新履歴　: 2005/03/29 Rev 5.3.29 by nishimura
'*            : 2006/05/11 Ver 6.5.11 勤怠基本マスタと単価時間設定マスタの同期 by T.Yoshimura
'************************************************************************
    Dim apintRecCont
    Dim xIdx
    Dim xIdx2
    
    asDataTouroku_TankaKihon = false

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ更新", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

    
on error resume next    

	'SQL文作成(M_単価時間設定:削除)
	xStr = "DELETE FROM M_単価時間設定"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	if Request("hidTenpoCd")=0 then 
		xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	end if
	xStr = xStr & " AND 店舗CD = " & Request("hidTenpoCd")	
	
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(単価時間設定)削除[" & err.Description & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	end if
		 	
	'新規登録(M_単価時間設定:追加)
	For xIdx = 1 To 6
		xStr = "INSERT INTO M_単価時間設定 ("
		xStr = xStr & "企業CD,業態CD,店舗CD,適用区分,"
		For xIdx2 =1 To 4
			xStr = xStr & "単価" & xIdx2 & "開始時間,"
			xStr = xStr & "単価" & xIdx2 & "UP設定,"
			xStr = xStr & "単価" & xIdx2 & "UP設定区分,"
			xStr = xStr & "深夜区分" & xIdx2 & ","
		Next
		xStr = xStr & "残業UP設定,"
		xStr = xStr & "残業UP設定区分,"
		xStr = xStr & "特殊日付FROM,特殊日付TO,"
		xStr = xStr & "基本単価UP設定,基本単価UP設定区分,"
		xStr = xStr & "特定単価UP区分,"
		xStr = xStr & "ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & Request("hidGyotaiCd") & ","
		xStr = xStr & Request("hidTenpoCd") & ","
		xStr = xStr & xIdx - 1 & ","
		For xIdx2 =1 To 4
			xStr = xStr & "'" & Request("hidJikyuTanka" & xIdx & xIdx2) & "',"
			'率の場合Up率を100で割る
			if Request("selUp" & xIdx & xIdx2) = 1 then
				xStr = xStr & cfSetZero(Request("txtUp" & xIdx & xIdx2)) / 100 & ","
			else
				xStr = xStr & cfSetZero(Request("txtUp" & xIdx & xIdx2)) & ","
			end if
			xStr = xStr & cfSetZero(Request("selUp" & xIdx & xIdx2)) & ","
			xStr = xStr & cfSetZero(Request("sinya" & xIdx & xIdx2)) & ","
		Next
		'率の場合Up率を100で割る
		if Request("selUp" & xIdx & "5") = 1 then
			xStr = xStr & cfSetZero(Request("txtUp" & xIdx & "5")) / 100 & ","
		else
			xStr = xStr & cfSetZero(Request("txtUp" & xIdx & "5")) & ","
		end if
		xStr = xStr & cfSetZero(Request("selUp" & xIdx & "5")) & ","
		
		xStr = xStr & "'" & Request("hidSpJikyuDay" & xIdx & "5") & "',"
		xStr = xStr & "'" & Request("hidSpJikyuDay" & xIdx & "6") & "',"
		if 	cint(Request("selBaseUp" & xIdx))=1 then 
			xStr = xStr & cfSetZero(Request("txtBaseUp" & xIdx)) / 100 & ","
		else
			xStr = xStr & cfSetZero(Request("txtBaseUp" & xIdx)) & ","
		end if
		xStr = xStr & Request("selBaseUp" & xIdx) & ","
		if Request("chkTokuUp" & xIdx)="1" then
			xStr = xStr & "1,"
		else
			xStr = xStr & "0,"
		end if
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
		if Request("hidJikyuTanka" & xIdx & 1)<>""  then
		
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
			if (Request("hidGyotaiCd") = 0 AND Request("hidTenpoCd") = 0 AND xIdx = 1) then

				'M_単価時間設定更新
				objConn.EXECUTE xStr,apintRecCont
				
				if err<>0 then
					'ｴﾗｰﾛｸﾞ出力
					call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(単価時間設定)更新[" & err.Description & "]", "Error","gmf590")
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if

				'M_勤怠基本更新
				xStr = "SELECT COUNT([企業CD]) FROM [M_勤怠基本]"
				xStr = xStr & " WHERE [企業CD] = " & Session("wk_ComCD")
				
				if cfGetSearchData(xStr,apintRecCont,false) = SQL_SUCCESS and apintRecCont > 0 then
					xStr = "UPDATE M_勤怠基本 SET "
					xStr = xStr & "単価1開始時間 = '" & Request("hidJikyuTanka11") & "'"
					xStr = xStr & ",単価2開始時間 = '" & Request("hidJikyuTanka12") & "'"
					xStr = xStr & ",単価3開始時間 = '" & Request("hidJikyuTanka13") & "'"
					xStr = xStr & ",単価4開始時間 = '" & Request("hidJikyuTanka14") & "'"
					xStr = xStr & ",深夜区分1 = " & cfSetZero(Request("sinya11"))
					xStr = xStr & ",深夜区分2 = " & cfSetZero(Request("sinya12"))
					xStr = xStr & ",深夜区分3 = " & cfSetZero(Request("sinya13"))
					xStr = xStr & ",深夜区分4 = " & cfSetZero(Request("sinya14"))
					xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
					objConn.EXECUTE xStr,apintRecCont
					
					if err<>0 then
						'ｴﾗｰﾛｸﾞ出力
						call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(勤怠基本)更新[" & err.Description & "]", "Error","gmf590")
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit function
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				else
					xStr = "INSERT INTO M_勤怠基本 ("
					xStr = xStr & "企業CD,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替時刻,金額計算端数"
					xStr = xStr & ",深夜残業率,休出残業率,出勤時間,出勤まるめ,遅刻時間,遅刻まるめ"
					xStr = xStr & ",早退時間,早退まるめ,休憩時間,休憩まるめ,普通残業上限,深夜残業上限"
					xStr = xStr & ",休出残業上限,普通残業端数,普通残業まるめ,深夜残業端数,深夜残業まるめ"
					xStr = xStr & ",休出残業端数,休出残業まるめ,WEB修正区分,EXE修正区分,退勤時間設定区分"
					xStr = xStr & ",ﾕｰｻﾞID,更新日付"
					xStr = xStr & ",単価1開始時間,深夜区分1"
					xStr = xStr & ",単価2開始時間,深夜区分2"
					xStr = xStr & ",単価3開始時間,深夜区分3"
					xStr = xStr & ",単価4開始時間,深夜区分4"
					xStr = xStr & ",ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称"
					xStr = xStr & ",人件費まるめ区分,本部承認区分"
					xStr = xStr & ") VALUES ("
					xStr = xStr & Session("wk_ComCD")
					xStr = xStr & ",1,0,1,0,'00:00',0"
					xStr = xStr & ",0,0,15,0,15,0"
					xStr = xStr & ",15,0,15,0,0,0"
					xStr = xStr & ",0,0,0,0,0"
					xStr = xStr & ",0,0,0,0,0"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "'"
					xStr = xStr & ",'" & Request("hidJikyuTanka11") & "'," & cfSetZero(Request("sinya11"))
					xStr = xStr & ",'" & Request("hidJikyuTanka12") & "'," & cfSetZero(Request("sinya12"))
					xStr = xStr & ",'" & Request("hidJikyuTanka13") & "'," & cfSetZero(Request("sinya13"))
					xStr = xStr & ",'" & Request("hidJikyuTanka14") & "'," & cfSetZero(Request("sinya14"))
					xStr = xStr & ",'','',''"
					xStr = xStr & ",'0','0'"
					xStr = xStr & ")"
					objConn.EXECUTE xStr,apintRecCont
					
					if err<>0 then
						'ｴﾗｰﾛｸﾞ出力
						call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(勤怠基本)登録[" & err.Description & "]", "Error","gmf590")
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit function
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				end if

				'M_ｼﾌﾄ基本更新
				xStr = "SELECT COUNT([企業CD]) FROM [M_ｼﾌﾄ基本]"
				xStr = xStr & " WHERE [企業CD] = " & Session("wk_ComCD")
				
				if cfGetSearchData(xStr,apintRecCont,false) = SQL_SUCCESS and apintRecCont > 0 then
					xStr = "UPDATE M_ｼﾌﾄ基本 SET "
					xStr = xStr & "単価1時間 = '" & Request("hidJikyuTanka11") & "'"
					xStr = xStr & ",単価2時間 = '" & Request("hidJikyuTanka12") & "'"
					xStr = xStr & ",単価3時間 = '" & Request("hidJikyuTanka13") & "'"
					xStr = xStr & ",単価4時間 = '" & Request("hidJikyuTanka14") & "'"
					xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
					objConn.EXECUTE xStr,apintRecCont
					
					if err<>0 then
						'ｴﾗｰﾛｸﾞ出力
						call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(ｼﾌﾄ基本)更新[" & err.Description & "]", "Error","gmf590")
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit function
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				else
					xStr = "INSERT INTO M_ｼﾌﾄ基本 ("
					xStr = xStr & "企業CD,出力時間区分,分析時間単位,開始時間,終了時間,必要人数区分"
					xStr = xStr & ",ﾕｰｻﾞID,更新日付"
					xStr = xStr & ",単価1時間,単価2時間,単価3時間,単価4時間"
					xStr = xStr & ") VALUES ("
					xStr = xStr & Session("wk_ComCD") & ",0,0,'00:00','00:00',0"
					xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "'"
					xStr = xStr & ",'" & Request("hidJikyuTanka11") & "'"
					xStr = xStr & ",'" & Request("hidJikyuTanka12") & "'"
					xStr = xStr & ",'" & Request("hidJikyuTanka13") & "'"
					xStr = xStr & ",'" & Request("hidJikyuTanka14") & "'"
					xStr = xStr & ")"
					objConn.EXECUTE xStr,apintRecCont
					
					if err<>0 then
						'ｴﾗｰﾛｸﾞ出力
						call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(ｼﾌﾄ基本)登録[" & err.Description & "]", "Error","gmf590")
					'ﾒｯｾｰｼﾞ表示
						CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						exit function
					else
						CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				end if
			else
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
				
				objConn.EXECUTE xStr,apintRecCont

				if err<>0 then
					'ｴﾗｰﾛｸﾞ出力
					call csOutputLogTxt(err.number, "asDataTouroku_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ(単価時間設定)更新[" & err.Description & "]", "Error","gmf590")
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
			end if
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		end if	
		
	Next	
	
	'更新(M_勤怠基本:更新)
	'if Request("hidGyotaiCd")=0 AND Request("hidTenpoCd")=0 then
	'	xStr = "UPDATE M_勤怠基本 SET"
	'	For xIdx =1 To 4
	'		xStr = xStr & " 単価" & xIdx & "開始時間 = '" & Request("hidJikyuTanka" & "1" & xIdx) & "'"
	'		if xIdx <> 4 Then	
	'			xStr = xStr & ","
	'		end if	
	'	Next
	'	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
	'	objConn.EXECUTE xStr,apintRecCont
	'end if
	
	asDataTouroku_TankaKihon = true
	
end function

Function cfSetNull(ByVal aplngNum)
'************************************************************************
'*  関数名　　: function cfSetNull()
'*  版数　　　: 001
'*  機能概要　: ゼロの場合にNULLに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/11/11 Ver 001 版数を001とする  by Motono
'************************************************************************
	if aplngNum=0 then
		cfSetNull = ""
	else
		cfSetNull = aplngNum
	end if
End function

'2005/04/11 削除処理追加 by goto-------------------s
Function asDataSakujo()
'************************************************************************
'*  関数名　　: function asDataSakujo()
'*  版数　　　: 001
'*  機能概要　: 指定単価時間設定を削除する
'*  引数　　　: なし
'*  戻り値　　: true:成功 false:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/11 Ver 001 版数を001とする  by 後藤
'************************************************************************
    Dim apintRecCont
    Dim apintMsgCd


on error resume next    
    
    asDataSakujo = false

	'データベース接続
'	call cfConnectDatabase

    objConn.BeginTrans

    '単価時間設定マスタ更新
    if asDataSakujo_TankaKihon = false then
        objConn.RollbackTrans
        exit function
    end if    
	
    objConn.CommitTrans

	'データベース接続解除
'	call cfCloseDatabase
	 
	asDataSakujo = true 

End function

function asDataSakujo_TankaKihon()
'************************************************************************
'*  関数名　　: function asDataSakujo_TankaKihon() 
'*  版数　　　: 001
'*  機能概要　: データ更新(削除)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/04/11 Ver 001 版数を001とする  by 後藤
'************************************************************************
    Dim apintRecCont

on error resume next    

	asDataSakujo_TankaKihon = false

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataSakujo_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ削除", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'SQL文作成(M_単価時間設定:削除)
	xStr = "DELETE FROM M_単価時間設定"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	xStr = xStr & " AND 店舗CD = " & Request("hidTenpoCd")	
	
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataSakujo_TankaKihon(popmeisai.asp):ﾃﾞｰﾀ削除[" & err.Description & "]", "Error","gmf590")
		'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	asDataSakujo_TankaKihon = true


End function
'2005/04/11 削除処理追加 by goto-------------------e



Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2005/04/11 Ver 5.4.11 削除メッセージ追加 by 後藤
'************************************************************************
    Dim apstrMsg

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDisplayMsg(popmeisai.asp):ﾒｯｾｰｼﾞHTML", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	'2005/04/11 削除ボタン追加 by goto --------------s
	case 2
		apstrMsg = "削除が終了しました"
	'2005/04/11 削除ボタン追加 by goto --------------e
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
<% 
End sub
%>
