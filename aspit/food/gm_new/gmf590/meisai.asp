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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 2.1.0
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 志藤
'*  更新履歴　	 : 2001/08/24 Ver 002 項目追加  by 山村
'*  更新履歴　	 : 2001/09/26 Ver 003 項目追加  by 大谷
'*  更新履歴　	 : 2001/12/25 Ver 004 項目追加(M_ｼﾌﾄ基本)、
'*  　　　　　	 :                    項目削除(単価開始時間)  by 田代
'*  　　　　　	 : 2002/02/22         項目追加(必要人数区分)  by 田代
'*  　　　　　	 : 2002/03/26 Rev 2.0.0 項目追加(修正区分)		by J.Yamaguchi
'*  　　　　　	 : 2002/06/18 Rev 2.1.0 項目追加(食事単価)		by J.Yamaguchi
'*  　　　　　	 : 2002/06/18 Rev 2.1.0 項目追加(退勤時間設定区分)	by MIYAGI
'*  　　　　　　　: 2005/02/23 Rev 5.3.29 項目追加・変更 by nishimura
'*  　　　　　　　: ①企業・業態・店舗単位に時間単価を設定。
'*  　　　　　　　: ②時間端数処理の丸め単位を追加。
'*  　　　　　　　: ③ｶｳﾝﾄ1～3名称を追加。
'*				 : 2005/04/11 Ver 5.4.11 人件費まるめ区分～カウント3名称の
'*                                       表示をシフト項目の上に移動 by 後藤
'*				 : 2006/03/16 Ver 6.3.16 締日コンボのリスト項目不具合変更 by toho大森
'*               : 2006/05/11 Ver 6.5.11 従業員承認機能の設定項目追加
'*                                       単価時間設定マスタとの同期 by T.Yoshimura
'*               : 2007/11/29 Rev 7.11.29 必要人数計算区分に「全員配置」を追加 by 安倍
'*               : 2009/12/14 Rev 9.12.14 休憩自動打刻対応 by Seike
'************************************************************************
%>

<%
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

    Dim agDataTbl()		    'データ保存配列
    Dim agDataTbl_Shift()   'データ保存配列(シフト基本)
    Dim agDataTbl_Time()	'データ保存配列(M_単価時間設定)
    dim agDataTbl_Kintai()  '勤怠区分取得　2009/1/7 追加　ｂｙ東嶋
    Dim agPhase			    'フェイズフラグ
	Dim KintaiHyoujiKbn
	dim Kintaiouenkbn       '勤怠応援区分 2009/1/7 追加　ｂｙ東嶋
    Dim agTime(3)			'M_単価時間設定の単価１～４開始時間
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
    Dim agShinnyaKubun(3)	'M_単価時間設定の深夜区分１～４
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END

On error Resume next
	
	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase	
	
sub asMain()

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asMain(meisai.asp):処理開始", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Error","gmf590")
	end if
	objConn.CommandTimeout=30
	select case Request("hidPhase") 
	case "1"
	'更新・新規登録
		if asDataTouroku = false then exit sub
		call asDisplayMsg(1)
	case else
	'初期表示
'項目追加 2001/12/25 by tashiro----s
		'画面表示
		if afDataGet = false then exit sub
		if afDataGet_Shift = false then exit sub
		if afDataGet_Syusei = false then exit sub
		call asHTML
'項目追加 2001/12/25 by tashiro----e
	end select

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asMain(meisai.asp):処理終了", CON_DEBUG,"gmf590")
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 項目追加  by 山村
'*  更新履歴　: 2002/03/26 Ver 2.0.0 「修正区分」  by J.Yamaguchi
'*            : 2006/05/10 Ver 6.5.11 従業員承認機能の設定項目追加 by T.Yoshimura
'*            : 2009/12/14 Rev 9.12.14 休憩自動打刻対応 by Seike
'************************************************************************
    Dim xTemp
    dim idx

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDataGet(meisai.asp):明細ﾃﾞｰﾀ(勤怠)取得", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
    
    afDataGet = false

	'SQL文作成
	xStr = "SELECT 締日,日付切替時刻,金額計算端数,"
'項目削除 2004/11/09 by Motono----s
	'xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,金額計算端数,"
'項目削除 2004/11/09 by Motono----e
	xStr = xStr & "深夜残業率,休出残業率,出勤時間,出勤まるめ,遅刻時間,遅刻まるめ,早退時間,早退まるめ,"
	xStr = xStr & "休憩時間,休憩まるめ,普通残業上限,深夜残業上限,休出残業上限,普通残業端数,"
	xStr = xStr & "普通残業まるめ,深夜残業端数,深夜残業まるめ,休出残業端数,休出残業まるめ,"
'項目削除 2004/11/09 by Motono----s
'項目追加 2001/08/24 by yamamura----s
	xStr = xStr & "月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA "
'	xStr = xStr & "単価4開始時間,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA "
'項目追加 2001/08/24 by yamamura----e
'項目削除 2004/11/09 by Motono----e

'Rev 2.0.0 2002/03/26 By J.Yamaguchi---Begin
	xStr = xStr & ",WEB修正区分,EXE修正区分 "
'Rev 2.0.0 2002/03/26 By J.Yamaguchi---End

'Rev 2.1.0 2002/06/18 By J.Yamaguchi---Begin
	'xStr = xStr & ",食事単価 "
'Rev 2.1.0 2002/06/18 By J.Yamaguchi---End
	
	'02/09/10 MIYAGI---str
	xStr = xStr & ",退勤時間設定区分 "
	'------------------end
	
	'ins-sta Rev 5.3.29 by nishimura
	for idx = 1 to 3
		xStr = xStr & ",ｶｳﾝﾄ" & idx & "名称 "
	next
	xStr = xStr & ",人件費まるめ区分 "
	'ins-end Rev 5.3.29
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
	xStr = xStr & ",本部承認区分 "
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
'▼Rev 9.12.14	add▼
	xStr = xStr & ",休憩打刻区分 "
	xStr = xStr & ",休憩設定時間1 "
	xStr = xStr & ",休憩設定時間2 "
'▲by Seike		end▲

	xStr = xStr & "FROM M_勤怠基本 WHERE 企業CD = " & Session("wk_ComCD")
	
	'データ取得
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'新規画面表示
		
		'ins-sta Rev 5.3.29 by nishimura
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
		'ReDim agDataTbl(31,0)
		ReDim agDataTbl(35,0)
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
		agDataTbl(1,0)="00:00"
		agDataTbl(25,0)=0
		agDataTbl(26,0)=0
		agDataTbl(27,0)=0
		agDataTbl(31,0)="0"
		'▼Rev 9.12.14	add▼
		agDataTbl(33,0)="0"
		agDataTbl(34,0)="0"
		agDataTbl(35,0)="0"
		'▲△by Seike end△▲
		'ReDim agDataTbl(31,0)
		'agDataTbl(2,0)="00:00"
		'agDataTbl(29,0)=0
		'agDataTbl(30,0)=0
		'ins-end Rev 5.3.29
		
	case SQL_NG
	'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDataGet(meisai.asp):勤怠ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
	    call asDisplayMsg(99)
	    exit function
	end select
	
	afDataGet = true
	
end function

function afDataGet_Shift()
'************************************************************************
'*  関数名　　: afDataGet_Shift() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得(シフト基本)
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim xTemp

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDataGet_Shift(meisai.asp):明細ﾃﾞｰﾀ(ｼﾌﾄ)取得", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
    
    afDataGet_Shift = false

    xStr = "SELECT 出力時間区分,分析時間単位,開始時間,終了時間,必要人数区分"
    xStr = xStr & " FROM M_ｼﾌﾄ基本 WHERE 企業CD=" & Session("wk_ComCD")
    
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_Shift,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		ReDim agDataTbl_Shift(4,0)
		agDataTbl_Shift(4,0) = 0
	case SQL_NG
	'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDataGet_Shift(meisai.asp):ｼﾌﾄﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
	    call asDisplayMsg(99)
	    exit function
	end select

    afDataGet_Shift = true

end function


function afDataGet_Syusei()
'************************************************************************
'*  関数名　　: afDataGet_Syusei() 
'*  版数　　　: 001
'*  機能概要　: 企業修正データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする  by 宮城
'*  更新履歴　: 2009/01/07 Ver 9.1.7 勤怠応援区分取得  by 東嶋
'*  更新履歴　: 2009/12/14 Ver 9.12.14 ﾊﾞｸﾞ修正  by Seike
'************************************************************************
    Dim xTemp

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDataGet_Syusei(meisai.asp):明細ﾃﾞｰﾀ(企業修正)取得", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
    
    afDataGet_Syusei = false

    xStr = "SELECT 勤怠修正区分,勤怠応援区分 FROM M_企業修正 WHERE 企業CD=" & Session("wk_ComCD")
    
	'Select Case cfGetSearchData(xStr,KintaiHyoujiKbn,false)
	'case SQL_DATA_NONE
	'	KintaiHyoujiKbn = 0
	'case SQL_NG
	''エラー
	'	'ｴﾗｰﾛｸﾞ出力
	'	call csOutputLogTxt(err.number, "afDataGet_Syusei(meisai.asp):企業修正ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
	'    call asDisplayMsg(99)
	'    exit function
	'end select
	
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_Kintai,false)
	case SQL_SUCCESS
	'▼Rev 9.12.14	upd▼
	if isnull(agDataTbl_Kintai(0,0) ) = true then
		KintaiHyoujiKbn = 0
	else
		KintaiHyoujiKbn = agDataTbl_Kintai(0,0)
	end if
	if isnull(agDataTbl_Kintai(1,0)) = true then
		Kintaiouenkbn = 0
	else
		Kintaiouenkbn = agDataTbl_Kintai(1,0)
	end if
	'▲by Seike		end▲
	case SQL_DATA_NONE
		KintaiHyoujiKbn = 0
		Kintaiouenkbn = 0
		
	case SQL_NG
	'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDataGet_Shift(meisai.asp):企業修正ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
	    call asDisplayMsg(99)
	    exit function
	end select

    afDataGet_Syusei = true

end function

Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2005/04/11 Ver 5.4.11 人件費まるめ区分～カウント3名称の
'*                                    表示をシフト項目の上に移動 by 後藤
'*            : 2006/05/10 Ver 6.5.11 従業員承認機能の設定項目追加 by T.Yoshimura
'*            : 2009/12/14 Rev 9.12.14 休憩自動打刻対応 by Seike
'************************************************************************
'HTML作成
Dim i
Dim idx

'▼Rev 9.12.14	add▼
Dim xChk0		'Checkbox変数
Dim xChk1		'Checkbox変数

Dim xDisabled	'Disabled変数

Dim xSelect0	'Select変数
Dim xSelect15	'Select変数
Dim xSelect30	'Select変数
Dim xSelect60	'Select変数
Dim xSelect90	'Select変数
'▲by Seike		end▲

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asHTML(meisai.asp):HTML作成", CON_DEBUG,"gmf590")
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
//時刻設定
function SetTime(xHour,xMin){
	if (xHour=="" || xMin==""){return("")}
	return(xHour + ':' + xMin);
}
//未選択項目のデフォルト値設定
function DefaultSet(){
	if (frmKoushin.hidKintai.value == ''){frmKoushin.hidKintai.value = '1';}
	if (frmKoushin.hidKintaiPA.value == ''){frmKoushin.hidKintaiPA.value = '1';}
	if (frmKoushin.hidKirikae.value == ''){frmKoushin.hidKirikae.value = '00:00';}
	if (frmKoushin.hidSyukkinT.value == ''){frmKoushin.hidSyukkinT.value = '15';}
	if (frmKoushin.hidKyukeiT.value == ''){frmKoushin.hidKyukeiT.value = '15';}
//項目削除 2001/12/25 by tashiro
//	if (frmKoushin.hidJikyuTanka1.value == ''){frmKoushin.hidJikyuTanka1.value = '00:00';}
	if (frmKoushin.hidKingakuKeisan.value == ''){frmKoushin.hidKingakuKeisan.value = '0';}
}
//項目削除 2001/12/25 by tashiro----s
//項目追加 2002/02/28 by hayashida----s

function afChkTankaTime(){
	
	//ins-sta Rev 5.3.29 by nishimura 
	//ｶｳﾝﾄ１～３名称（文字数チェック）
	<% dim apIdx %>
	<% for apIdx = 1 to 3%>
		<% csChkLength "frmKoushin.txtCountNm" + cstr(apIdx) ,"10" %>
	<% next %>
	//ind-end Rev 5.3.29
	
	return true;		
}
//項目追加 2002/02/28 by hayashida----e
//項目削除 2001/12/25 by tashiro----e

//▼Rev 9.12.14	add▼
//休憩自動打刻用の入力チェック
function afKyukeiSetteiChk(){

	var xSetteiTime	//公倍数調査用変数
	var xResult		//公倍数調査用変数

	if (document.frmKoushin.hidKyukeiShien.value == 1){
	//必須入力チェック
		if (document.frmKoushin.hidKyukeiSetteiTimeFirst.value =='0'){
			if (document.frmKoushin.hidKyukeiSetteiTimeSecond.value =='0'){
				alert('休憩設定支援ありの時は休憩設定時間を必ず設定してください。')
				return false;
			}
		}
		//公倍数以外不可
		xSetteiTime	=	document.frmKoushin.hidKyukeiSetteiTimeFirst.value
		xResult		=	xSetteiTime % document.frmKoushin.selKyukeiT.value;
		if (xResult!=0){
			alert('時間端数処理・休憩時間に対して休憩設定時間の設定が間違っています')
			return false;
		}
		//公倍数以外不可
		xSetteiTime	=	document.frmKoushin.hidKyukeiSetteiTimeSecond.value
		xResult		=	xSetteiTime % document.frmKoushin.selKyukeiT.value;
		if (xResult!=0){
			alert('時間端数処理・休憩時間に対して休憩設定時間の設定が間違っています')
			return false;
		}
		
	}
	
	return true;
}
//休憩自動打刻用のDisabled制御
function ajChangeKyukeiSettei(int){
	//有の時は仕様か
	if(int==1){
	document.frmKoushin.selKyukeiSetteiTimeFirst.disabled=false
	document.frmKoushin.selKyukeiSetteiTimeSecond.disabled=false
	//無は値を0にして使用不可
	}else{
	document.frmKoushin.selKyukeiSetteiTimeFirst.value=0
	document.frmKoushin.selKyukeiSetteiTimeSecond.value=0
	document.frmKoushin.hidKyukeiSetteiTimeFirst.value=0
	document.frmKoushin.hidKyukeiSetteiTimeSecond.value=0
	document.frmKoushin.selKyukeiSetteiTimeFirst.disabled=true
	document.frmKoushin.selKyukeiSetteiTimeSecond.disabled=true
	}
}
//▲by Seike	end▲


function afFmtTanka(){
}

function afChkTanka(){
	var tanka
	
			
	return true;
}
<% call csFuncIsCode %>

//-->
</script>
<% call cfFormatNumber %>
<% call cfChgStrToNum %>
</head>

<body OnLoad=" afChgBunsekiTanni();frmKoushin.selKintai.focus();" onunload="asWindowClose();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="1">
			
			<table WIDTH="500px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">勤怠締日</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKintai style="HEIGHT: 22px; WIDTH: 75px;"
				onchange="frmKoushin.hidKintai.value=frmKoushin.selKintai.value;">
				<%if agDataTbl(0,0) <> "" and isnull(agDataTbl(0,0))=false then
					for i=1 to 27
						if cstr(i) = cstr(agDataTbl(0,0)) then%>
							<OPTION SELECTED value="<%=i%>"><%=i%></OPTION>
						<%else%>
							<OPTION value="<%=i%>"><%=i%></OPTION>
						<%end if
					next
					if cstr(agDataTbl(0,0)) = "99" then%>
						<OPTION SELECTED value="<%=99%>">月末</OPTION>
					<%else%>
						<OPTION value="<%=99%>">月末</OPTION>
					<%end if%>
				<%else
					for i=1 to 27%>
						<OPTION value="<%=i%>"><%=i%></OPTION>
					<%next%>
						<OPTION value="<%=99%>">月末</OPTION>
				<%end if%></SELECT>&nbsp;&nbsp;
				<% 
				'ins-sta Rev 5.2.23 by nishimura バグ修正
				if (cint(agDataTbl(22,0)) <> 1) then 
				'if (cint(agDataTbl(24,0)) <> 1) then 
				'ins-end Rev 5.2.23
				%>
					<input type="radio" name="radGetudo" value="0" checked>開始月
					<input type="radio" name="radGetudo" value="1">終了月
				<% else %>
					<input type="radio" name="radGetudo" value="0">開始月
					<input type="radio" name="radGetudo" value="1" checked>終了月
				<% end if %>
				<input type="hidden" name="hidKintai" value="<% =agDataTbl(0,0) %>"></td></tr>

<% '項目追加 2001/09/26 Otani s %>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">勤怠締日PA</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKintaiPA style="HEIGHT: 22px; WIDTH: 75px;"
				onchange="frmKoushin.hidKintaiPA.value=frmKoushin.selKintaiPA.value;">
				<%if agDataTbl(23,0) <> "" and isnull(agDataTbl(23,0))=false then
					for i=1 to 27
						if cstr(i) = cstr(agDataTbl(23,0)) then%>
							<OPTION SELECTED value="<%=i%>"><%=i%></OPTION>
						<%else%>
							<OPTION value="<%=i%>"><%=i%></OPTION>
						<%end if
					next
					if cstr(agDataTbl(23,0)) = "99" then%>
						<OPTION SELECTED value="<%=99%>">月末</OPTION>
					<%else%>
						<OPTION value="<%=99%>">月末</OPTION>
					<%end if%>
				<%else
					for i=1 to 27%>
						<OPTION value="<%=i%>"><%=i%></OPTION>
					<%next%>
						<OPTION value="<%=99%>">月末</OPTION>
				<%end if%></SELECT>&nbsp;&nbsp;
				<% if (cint(agDataTbl(24,0)) <> 1) then %>
					<input type="radio" name="radGetudoPA" value="0" checked>開始月
					<input type="radio" name="radGetudoPA" value="1">終了月
				<% else %>
					<input type="radio" name="radGetudoPA" value="0">開始月
					<input type="radio" name="radGetudoPA" value="1" checked>終了月
				<% end if %>
				<input type="hidden" name="hidKintaiPA" value="<% =agDataTbl(23,0) %>"></td></tr>

<% '項目追加 2001/09/26 Otani e %>

			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">日付切替時刻</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour0 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidKirikae.value=SetTime(frmKoushin.selHour0.value,frmKoushin.selMin0.value);">
				<%call asDropbox_time(0,agDataTbl(1,0),false)%>
				</SELECT>時
				<SELECT name=selMin0 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidKirikae.value=SetTime(frmKoushin.selHour0.value,frmKoushin.selMin0.value);">
				<%call asDropbox_time(1,agDataTbl(1,0),false)%>
				</SELECT>分
				<input type="hidden" name="hidKirikae" value="<% =agDataTbl(1,0) %>">
				</td></tr>   
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">時間端数処理</font></td>
				</tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出勤時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selSyukkinT style="HEIGHT: 22px;WIDTH: 50px;"
				onchange="frmKoushin.hidSyukkinT.value=frmKoushin.selSyukkinT.value;">
				<%call asDropbox_min(agDataTbl(5,0))%>
				</SELECT>
				<input type="hidden" name="hidSyukkinT" value="<% =agDataTbl(5,0) %>"></td></tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">休憩時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name="selKyukeiT" style="HEIGHT: 22px;WIDTH: 50px;"
				onchange="frmKoushin.hidKyukeiT.value=frmKoushin.selKyukeiT.value;">
				<%call asDropbox_min(agDataTbl(11,0))%>
				</SELECT>
				<input type="hidden" name="hidKyukeiT" value="<% =agDataTbl(11,0) %>"></td></tr>    
				
<%'項目追加 2009/01/07 by higasijima----s%>		
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">ﾛｰｶﾙﾃﾞｰﾀ取込(応援ﾃﾞｰﾀの取り扱い)</font></td>
				</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">最終更新ﾃﾞｰﾀ優先</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<%select case Kintaiouenkbn%>
				<%case "1"%>
					<input type="radio" name="radKintaiouenKbn" Value=0 onclick="hidKintaiouenKbn.value=0">最終更新ﾃﾞｰﾀ優先</input>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">多店応援対応</font>
					<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input type="radio" name="radKintaiouenKbn" Value=1 onclick="hidKintaiouenKbn.value=1" checked>全休憩</input>
					<input type="radio" name="radKintaiouenKbn" Value=2 onclick="hidKintaiouenKbn.value=2">前店応援</input>
					<input type="radio" name="radKintaiouenKbn" Value=3 onclick="hidKintaiouenKbn.value=3">後店応援</input></td></tr>

					<input type="hidden" name="hidKintaiouenKbn" value=1>

				<%case "2"%>
					<input type="radio" name="radKintaiouenKbn" Value=0 onclick="hidKintaiouenKbn.value=0">最終更新ﾃﾞｰﾀ優先</input>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">多店応援対応</font>
					<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input type="radio" name="radKintaiouenKbn" Value=1 onclick="hidKintaiouenKbn.value=1">全休憩</input>
					<input type="radio" name="radKintaiouenKbn" Value=2 onclick="hidKintaiouenKbn.value=2" checked>前店応援</input>
					<input type="radio" name="radKintaiouenKbn" Value=3 onclick="hidKintaiouenKbn.value=3">後店応援</input></td></tr>

					<input type="hidden" name="hidKintaiouenKbn" value=2>

				<%case "3"%>
					<input type="radio" name="radKintaiouenKbn" Value=0 onclick="hidKintaiouenKbn.value=0">最終更新ﾃﾞｰﾀ優先</input>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">多店応援対応</font>
					<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input type="radio" name="radKintaiouenKbn" Value=1 onclick="hidKintaiouenKbn.value=1">全休憩</input>
					<input type="radio" name="radKintaiouenKbn" Value=2 onclick="hidKintaiouenKbn.value=2">前店応援</input>
					<input type="radio" name="radKintaiouenKbn" Value=3 onclick="hidKintaiouenKbn.value=3" checked>後店応援</input></td></tr>

					<input type="hidden" name="hidKintaiouenKbn" value=3>

				<%case else%>
					<input type="radio" name="radKintaiouenKbn" Value=0 onclick="hidKintaiouenKbn.value=0" checked>最終更新ﾃﾞｰﾀ優先</input>
					<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">多店応援対応</font>
					<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input type="radio" name="radKintaiouenKbn" Value=1 onclick="hidKintaiouenKbn.value=1">全休憩</input>
					<input type="radio" name="radKintaiouenKbn" Value=2 onclick="hidKintaiouenKbn.value=2">前店応援</input>
					<input type="radio" name="radKintaiouenKbn" Value=3 onclick="hidKintaiouenKbn.value=3">後店応援</input></td></tr>
					
					<input type="hidden" name="hidKintaiouenKbn" value=0>
				<%end select%>
				</td>
			</tr> 				
			
				
<%'項目追加 2009/01/07 by higasijima----e%>

<%'▼Rev 9.12.14	add▼%>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">休憩設定支援</font>
	</td>
	<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
	<%
	if agDataTbl(33,0) = "1" and isnull(agDataTbl(33,0))=false then
		xChk0 =""
		xChk1 ="checked"
	else
		xChk0 ="checked"
		xChk1 =""
	end if
	%>
		<input type="radio" name="radKyukeiShien" Value=1 onclick="ajChangeKyukeiSettei(1);hidKyukeiShien.value=1" <%=xChk1%>>あり</input>
		<input type="radio" name="radKyukeiShien" Value=0 onclick="ajChangeKyukeiSettei(0);hidKyukeiShien.value=0" <%=xChk0%>>なし</input>
	</td>
	<%if agDataTbl(33,0) = "1" and isnull(agDataTbl(33,0))=false then%>
	<input type="hidden" name="hidKyukeiShien" Value=1>
	<%else%>
	<input type="hidden" name="hidKyukeiShien" Value=0>
	<%end if%>
</tr>
<%
	if agDataTbl(33,0) = "1" and isnull(agDataTbl(33,0))=false then
		xDisabled=""
	else
		xDisabled="disabled"
	end if
	if isnull(agDataTbl(34,0))=false then
		select case agDataTbl(34,0)
		case "15"
			xSelect0=""
			xSelect15="selected"
			xSelect30=""
			xSelect60=""
			xSelect90=""
		case "30"
			xSelect0=""
			xSelect15=""
			xSelect30="selected"
			xSelect60=""
			xSelect90=""
		case "60"
			xSelect0=""
			xSelect15=""
			xSelect30=""
			xSelect60="selected"
			xSelect90=""
		case "90"
			xSelect0=""
			xSelect15=""
			xSelect30=""
			xSelect60=""
			xSelect90="selected"
		case else
			xSelect0="selected"
			xSelect15=""
			xSelect30=""
			xSelect60=""
			xSelect90=""
		end select
	end if
%>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>">
	<font color="white">休憩設定時間</font>
	<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
	設定1
	<select name="selKyukeiSetteiTimeFirst" <%=xDisabled%> onchange="hidKyukeiSetteiTimeFirst.value=document.frmKoushin.selKyukeiSetteiTimeFirst.value;">
		<OPTION value="0"  <%=xSelect0%>></OPTION>
		<OPTION value="15" <%=xSelect15%>>15</OPTION>
		<OPTION value="30" <%=xSelect30%>>30</OPTION>
		<OPTION value="60" <%=xSelect60%>>60</OPTION>
		<OPTION value="90" <%=xSelect90%>>90</OPTION>
	</select>分
	<%if agDataTbl(34,0) <>"0" and isnull(agDataTbl(34,0))=false then%>
	<input type="hidden" name="hidKyukeiSetteiTimeFirst" Value=<%=agDataTbl(34,0)%>>
	<%else%>
	<input type="hidden" name="hidKyukeiSetteiTimeFirst" Value=0>
	<%end if%>	
<%
if isnull(agDataTbl(35,0))=false then
	select case agDataTbl(35,0)
	case "15"
		xSelect0=""
		xSelect15="selected"
		xSelect30=""
		xSelect60=""
		xSelect90=""
	case "30"
		xSelect0=""
		xSelect15=""
		xSelect30="selected"
		xSelect60=""
		xSelect90=""
	case "60"
		xSelect0=""
		xSelect15=""
		xSelect30=""
		xSelect60="selected"
		xSelect90=""
	case "90"
		xSelect0=""
		xSelect15=""
		xSelect30=""
		xSelect60=""
		xSelect90="selected"
	case else
		xSelect0="selected"
		xSelect15=""
		xSelect30=""
		xSelect60=""
		xSelect90=""
	end select
end if
%>
	設定2
	<select name="selKyukeiSetteiTimeSecond" <%=xDisabled%> onchange="hidKyukeiSetteiTimeSecond.value=document.frmKoushin.selKyukeiSetteiTimeSecond.value;">
		<OPTION value="0" <%=xSelect0%>></OPTION>
		<OPTION value="15" <%=xSelect15%>>15</OPTION>
		<OPTION value="30" <%=xSelect30%>>30</OPTION>
		<OPTION value="60" <%=xSelect60%>>60</OPTION>
		<OPTION value="90" <%=xSelect90%>>90</OPTION>
	</select>分
	<%if agDataTbl(35,0) <>"0" and isnull(agDataTbl(35,0))=false then%>
	<input type="hidden" name="hidKyukeiSetteiTimeSecond" Value=<%=agDataTbl(35,0)%>>
	<%else%>
	<input type="hidden" name="hidKyukeiSetteiTimeSecond" Value=0>
	<%end if%>	
	</td>
</tr>
<%'▲by Seike		end▲%>
				  
<%'項目削除 2001/12/25 by tashiro----s %>
<%'項目復旧 2002/02/28 by hayashida----s %>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
				<TABLE BORDER=0 width="100%" CELLSPACING="0" CELLPADDING="0">
				<tr align="right" height="22">
				<td noWrap width="290px"><font color="white">時給単価処理</font></td>
				<td noWrap align="right">
				<input type="button" style="HEIGHT: 20px;WIDTH: 80px;" name="btnTanka" value="特殊設定" onclick="asOpenMenuCopySubWin();"></tr></TABLE></td>
				</tr>

<%'項目追加 2001/08/23 by yamamura----e%>
<%'項目削除 2001/12/25 by tashiro----e%>
<%'項目復旧 2002/02/28 by hayashida----s %>
<% '2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN %>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">従業員承認機能</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%select case agDataTbl(32,0)%>
				<%case "1"%>
					<input type="radio" name="radJugyoinShonin" Value="0">使用しない</input>
					<input type="radio" name="radJugyoinShonin" Value="1" checked>使用する</input>
				<%case else%>
					<input type="radio" name="radJugyoinShonin" Value="0" checked>使用しない</input>
					<input type="radio" name="radJugyoinShonin" Value="1">使用する</input>
				<%end select%>
<% '2006/05/10 Ver 6.5.11 by T.Yoshimura----END %>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">金額計算端数処理</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKingakuKeisan style="HEIGHT: 22px;WIDTH: 90px;"
				onchange="frmKoushin.hidKingakuKeisan.value=frmKoushin.selKingakuKeisan.value;">
				<%call asDropbox_3(agDataTbl(2,0))%>
				</SELECT>
				<input type="hidden" name="hidKingakuKeisan" value="<% =agDataTbl(2,0) %>"></td></tr> 
<% 'Rev 2.0.0 2002/03/26 By J.Yamaguchi Begin%>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">WEB修正区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<%select case agDataTbl(25,0)%>
				<%case "1"%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0">修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1" checked>P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2">修正不可</input>
				<%case "2"%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0">修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2" checked>修正不可</input>
				<%case else%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0" checked>修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2">修正不可</input>
				<%end select%>
				<input type="hidden" name="hidWEBSyuseikbn" value="<% =agDataTbl(25,0) %>">
				</td>
			</tr> 
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">EXE修正区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<%select case agDataTbl(26,0)%>
				<%case "1"%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0">修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1" checked>P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2">修正不可</input>
				<%case "2"%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0">修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2" checked>修正不可</input>
				<%case else%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0" checked>修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2">修正不可</input>
				<%end select%>
				<input type="hidden" name="hidEXESyuseikbn" value="<% =agDataTbl(26,0) %>">
				</td>
			</tr>

<% 'Rev 2.0.0 2002/03/26 By J.Yamaguchi End%>
   
<% 'Rev 2.1.0 2002/06/18 By J.Yamaguchi Begin%>
			<!--<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食事単価</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input name="txtSyokujiTanka" style="HEIGHT: 22px; WIDTH: 60px;text-align:right" 
							maxlength="6" onblur="javascript:afFmtTanka();" value=<% =formatnumber(agDataTbl(27,0),0,true) %>></input>
				</td>
			</tr> -->
<% 'Rev 2.1.0 2002/06/18 By J.Yamaguchi End%>
			 <tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">退勤時間設定区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="radTaikinkbn" value="0" 
					<%
					if agDataTbl(27,0) = "0" then
						Response.Write "checked"
					end if
					%>
					>設定なし
					<input type="radio" name="radTaikinkbn" value="1" 
					<%
					if agDataTbl(27,0) = "1" then
						Response.Write "checked"
					end if
					%>				
					>従業員
					<input type="radio" name="radTaikinkbn" value="2" 
					<%
					if agDataTbl(27,0) = "2" then
						Response.Write "checked"
					end if
					%>				
					>シフト
				</td>
			</tr>
						 <tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">社員表示区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="radSyainkbn" value="0" 
					<%
					if KintaiHyoujiKbn = "0" then
						Response.Write "checked"
					end if
					%>
					>表示
					<input type="radio" name="radSyainkbn" value="1" 
					<%
					if KintaiHyoujiKbn = "1" then
						Response.Write "checked"
					end if
					%>				
					>非表示　　　　　＊店舗起動時
				</td>
			</tr>
<% '2005/04/11 人件費まるめ区分～カウント3名称の表示をシフト項目の上に移動 by goto ------s %>
<% 'ins-sta Rev 5.3.29 by nishimura agDataTbl %>
			<tr>																							
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">人件費まるめ区分</font></td>	
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">								
				    <SELECT name="selJinkenhiMarume" style="HEIGHT: 22px;WIDTH: 90px;">
                    <%if agDataTbl( 31,0) = "0" then%>
				        <OPTION value="0" selected>まるめる</OPTION>
				        <OPTION value="1">まるめない</OPTION>
                    <%else %>
				        <OPTION value="0">まるめる</OPTION>
				        <OPTION value="1" selected>まるめない</OPTION>
                    <%end if%>
				    </SELECT></td></tr>      
			<% for idx = 1 to 3 %>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｶｳﾝﾄ<% =idx%>名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" onfocus="this.select();" Style="ime-mode:abled;WIDTH:100%;text-align:left;" maxlength="10" 
						name="txtCountNm<% =idx %>" value = "<% =agDataTbl( 27 + idx,0) %>"></td>		
				</tr>
			<% next %>
<% 'ins-end Rev 5.3.29 %>
<% '2005/04/11 人件費まるめ区分～カウント3名称の表示をシフト項目の上に移動 by goto ------e %>


<%'項目追加 2001/12/25 by tashiro----s%>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">シフト項目</font></td>
				</tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出力時間単位</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selShutsuryokuTanni" style="HEIGHT: 22px;WIDTH: 90px;">
                    <%if agDataTbl_Shift(0,0)<>"1" then%>
				        <OPTION value="0" selected>精算時間</OPTION>
				        <OPTION value="1">ｵｰﾀﾞｰ時間</OPTION>
                    <%else %>
				        <OPTION value="0">精算時間</OPTION>
				        <OPTION value="1" selected>ｵｰﾀﾞｰ時間</OPTION>
                    <%end if%>
				    </SELECT></td></tr>      
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分析時間単位</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selBunsekiTanni" style="HEIGHT: 22px;WIDTH: 90px;" onchange="afChgBunsekiTanni();">
                    <%if agDataTbl_Shift(1,0)<>"1" then%>
				        <OPTION value="0" selected>時間単位</OPTION>
				        <OPTION value="1">時分単位</OPTION>
                    <%else %>
				        <OPTION value="0">時間単位</OPTION>
				        <OPTION value="1" selected>時分単位</OPTION>
                    <%end if%>
				    </SELECT></td></tr>      
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selKaishiHH" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidKaishi.value=SetTime(frmKoushin.selKaishiHH.value,frmKoushin.selKaishiMM.value);">
				    <%call asDropbox_time(0,agDataTbl_Shift(2,0),false)%>
				    </SELECT>時
				    <SELECT name="selKaishiMM" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidKaishi.value=SetTime(frmKoushin.selKaishiHH.value,frmKoushin.selKaishiMM.value);">
					<%if agDataTbl_Shift(2,0)="" or agDataTbl_Shift(2,0)=null then%>
						<option value="00" selected>00</option><option value="30">30</option>		
					<%else%>
						<%if right(agDataTbl_Shift(2,0),2) <> 30 then%>
							<option value="00" selected>00</option><option value="30">30</option>		
						<%else%>
							<option value="00">00</option><option value="30" selected>30</option>
						<%end if%>
					<%end if%>
<!--				    <%call asDropbox_time(1,agDataTbl_Shift(2,0),false)%>-->
				    </SELECT>分</td></tr>      
				    <input type="hidden" name="hidKaishi" value="<% =agDataTbl_Shift(2,0) %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selShuuryouHH" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidShuuryou.value=SetTime(frmKoushin.selShuuryouHH.value,frmKoushin.selShuuryouMM.value);">
				    <%call asDropbox_time(0,agDataTbl_Shift(3,0),false)%>
				    </SELECT>時
				    <SELECT name="selShuuryouMM" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidShuuryou.value=SetTime(frmKoushin.selShuuryouHH.value,frmKoushin.selShuuryouMM.value);">
					<%if agDataTbl_Shift(3,0)="" or agDataTbl_Shift(3,0)=null then%>
						<option value="00" selected>00</option><option value="30">30</option>		
					<%else%>
						<%if right(agDataTbl_Shift(3,0),2) <> 30 then%>
							<option value="00" selected>00</option><option value="30">30</option>		
						<%else%>
							<option value="00">00</option><option value="30" selected>30</option>
						<%end if%>
					<%end if%>
<!--				    <%call asDropbox_time(1,agDataTbl_Shift(3,0),false)%>-->
				    </SELECT>分</td></tr>
				    <input type="hidden" name="hidShuuryou" value="<% =agDataTbl_Shift(3,0) %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">必要人数計算区分</font></td>
				<td noWrap width="350px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="radNinzu" value="0" 
<%	if agDataTbl_Shift(4,0) = "0" then
					Response.Write "checked"
	end if %>
				>標準生産性
				<input type="radio" name="radNinzu" value="1" 
<%	if agDataTbl_Shift(4,0) = "1" then
					Response.Write "checked"
	end if %>
				>勤怠実績
				<input type="radio" name="radNinzu" value="2" 
<%	if agDataTbl_Shift(4,0) = "2" then
					Response.Write "checked"
	end if %>
				>確定人数
				<input type="radio" name="radNinzu" value="3"
<%	If agDataTbl_Shift(4, 0) = "3" Then
					Response.Write "checked"
	end if %>
				>全員配置
				</td>
			</tr>

			</table>
		</form></td></tr>
	</table>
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
Dim i
Dim j

	select case xSelect
	case 0
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for i=0 to 23
			if len(i) = 1 then
				j = "0" & i
			else
				j = i
			end if
			if cstr(j) = left(xDefTime,2) then%>
				<OPTION SELECTED value="<%=j%>"><%=j%></OPTION>
			<%else%>
				<OPTION value="<%=j%>"><%=j%></OPTION>
			<%end if
		next
	case 1
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for i=0 to 45 step 15
			if len(i) = 1 then
				j = "0" & i
			else
				j = i
			end if
			if cstr(j) = right(xDefTime,2) then%>
				<OPTION SELECTED value="<%=j%>"><%=j%></OPTION>
			<%else%>
				<OPTION value="<%=j%>"><%=j%></OPTION>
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
'*  更新履歴　: 2005/02/23 Ver 5.3.29 1,5,6,10を追加 by nishimura
'************************************************************************
	
	select case xDefTime
	
	'ins-sta Rev 5.3.29 by nishimura
	case "1"
		%><OPTION SELECTED value="01">01</OPTION><OPTION value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "5"
		%><OPTION value="01">01</OPTION><OPTION SELECTED value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "6"
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION><OPTION SELECTED value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "10"
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION SELECTED value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "15"
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION></OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION SELECTED value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "30"
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION></OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION SELECTED value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "60"
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION></OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION SELECTED value="60">60</OPTION><%
	case else
		%><OPTION value="01">01</OPTION><OPTION value="05">05</OPTION></OPTION><OPTION value="06">06</OPTION><OPTION value="10">10</OPTION><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%

	'case "15"
	'	%><!--<OPTION SELECTED value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION>--><%
	'case "30"
	'	%><!--<OPTION value="15">15</OPTION><OPTION value="30" SELECTED>30</OPTION><OPTION value="60">60</OPTION>--><%
	'case "60"
	'	%><!--<OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION SELECTED value="60">60</OPTION>--><%
	'case else
	'	%><!--<OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION>--><%
	'ins-end Rev 5.3.29 by nishimura
	
	end select

End sub
%>

<%
Sub asDropbox_3(xDef)
'************************************************************************
'*  関数名　　: asDropbox_3() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(0 or 1 or 2)
'*  引数　　　: xDef:デフォルト値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	
	select case xDef
	case "0"
		%><OPTION SELECTED value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
	case "1"
		%><OPTION value="0">切上げ</OPTION><OPTION SELECTED value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
	case "2"
		%><OPTION value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION SELECTED value="2">四捨五入</OPTION><%
	case else
		%><OPTION value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2006/05/11 Ver 6.5.11 単価時間設定マスタとの同期 by T.Yoshimura
'************************************************************************
    Dim apintRecCont
    Dim apintMsgCd
    
    asDataTouroku = false
	
	'データベース接続
'	call cfConnectDatabase

	''ins-sta Rev 5.3.29 by nishimura
	''単価時間設定マスタ取得
	'if asDataGet_TankaTime = false then
	'	exit function
	'end if
	''ins-end Rev 5.3.29
	
    objConn.BeginTrans

'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
	'単価１～４開始時間と深夜区分１～４を取得
	if asDataGet_TankaTime = false then
        objConn.RollbackTrans
		exit function
	end if
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END

    '勤怠基本マスタ更新
    if asDataTouroku_Kintai = false then
        objConn.RollbackTrans
        exit function
    end if    
	
	'シフト基本マスタ更新
	if asDataTouroku_Shift = false then
        objConn.RollbackTrans
        exit function
    end if    
	
	'企業修正マスタ更新
	if afDataTouroku_Syusei = false then
        objConn.RollbackTrans
        exit function
    end if   
    
    objConn.CommitTrans

	'データベース接続解除
'	call cfCloseDatabase
	 
	asDataTouroku = true 
	
end function

function asDataGet_TankaTime()
'************************************************************************
'*  関数名　　: function asDataGet_TankaTime() 
'*  版数　　　: 001
'*  機能概要　: M_単価時間設定から単価１～４開始時間と深夜１～４区分を取得
'*              及び、M_単価時間設定のロック
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Rev 5.3.29 版数を001とする by nishimura
'*            : 2006/05/11 Ver 6.5.11 単価時間設定マスタと勤怠基本マスタを同期 by T.Yoshimura
'************************************************************************
    Dim apIdx
    Dim apRecCnt
 
 
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataGet_TankaTime(meisai.asp):明細ﾃﾞｰﾀ(単価時間)取得", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
   
    asDataGet_TankaTime = false
    
on error resume next    
	
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
	' 規定値
'	for apIdx = 0 to 3
'		agTime(apIdx) = ""
'	next
	agTime(0) = "05:00"
	agShinnyaKubun(0) = "0"
	agTime(1) = "22:00"
	agShinnyaKubun(1) = "1"
	agTime(2) = ""
	agShinnyaKubun(2) = "0"
	agTime(3) = ""
	agShinnyaKubun(3) = "0"

	xStr = "SELECT COUNT([適用区分]) FROM [M_単価時間設定]"
	xStr = xStr & " WHERE [企業CD] = " & Session("wk_ComCD")
	xStr = xStr & " AND [業態CD] =0 AND [店舗CD] = 0"
	xStr = xStr & " AND [適用区分] = 0"
	
	if cfGetSearchData(xStr,apRecCnt,false) <> SQL_SUCCESS then
		'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataGet_TankaTime(meisai.asp):単価時間ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	end if
	
	if apRecCnt > 0 then
		'M_単価時間設定ロック
		xStr = "UPDATE [M_単価時間設定] SET [適用区分] = 0"
		xStr = xStr & " WHERE [企業CD] = " & Session("wk_ComCD")
		xStr = xStr & " AND [業態CD] =0 AND [店舗CD] = 0"
		xStr = xStr & " AND [適用区分] = 0"

		objConn.EXECUTE xStr,apRecCnt
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(err.number, "asDataGet_TankaTime(meisai.asp):単価時間設定ﾃﾞｰﾀﾛｯｸ[" & ERR.DESCRIPTION & "]", "Error","gmf590")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit function
		else
			'2006/05/22 by T.Yoshimura ----DELETE CALL csInsLog(1,xStr,apRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

		'M_単価時間設定からデータ取得
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END

		'SQL文作成
		xStr = "SELECT [単価1開始時間], [単価2開始時間],  [単価3開始時間], [単価4開始時間] "
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & ", [深夜区分1], [深夜区分2], [深夜区分3], [深夜区分4] "
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		xStr = xStr & "FROM [M_単価時間設定] "
		xStr = xStr & "WHERE 企業CD = " & Session("wk_ComCD")
		xStr = xStr & " AND [業態CD] =0 AND [店舗CD] = 0"
		xStr = xStr & " AND [適用区分] = 0"

		select case cfMkArraySearchData(xStr,apRecCnt,agDataTbl_Time,false)
		case SQL_SUCCESS
			for apIdx = 0 to 3
				agTime(apIdx) = agDataTbl_Time(apIdx,0)
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
				agShinnyaKubun(apIdx) = agDataTbl_Time(apIdx+4,0)
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
			next
		case SQL_DATA_NONE
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
'			agTime(0) = "00:00"
			if asDataGet_TankaTime2 = false then
				exit function
			end if
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		case SQL_NG 
		'エラー
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(err.number, "asDataGet_TankaTime(meisai.asp):単価時間設定ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    call asDisplayMsg(99)
		    exit function
		end select
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
	else
		'M_単価時間設定の代わりにM_勤怠基本からデータ取得
		if asDataGet_TankaTime2 = false then
			exit function
		end if
	end if
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
	
	asDataGet_TankaTime = true
	
end function


'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
function asDataGet_TankaTime2()
'************************************************************************
'*  関数名　　: function asDataGet_TankaTime2() 
'*  版数　　　: 001
'*  機能概要　: 勤怠基本マスタから単価１～４開始時間と深夜１～４区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/05/11 Ver 6.5.11 版数を001とする by T.Yoshimura
'************************************************************************
    Dim apIdx
    Dim apRecCnt

    asDataGet_TankaTime2 = false

on error resume next

 	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataGet_TankaTime2(meisai.asp):ﾃﾞｰﾀ(単価時間設定)更新", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'SQL文作成
	xStr = "SELECT 単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間"
	xStr = xStr & ",深夜区分1,深夜区分2,深夜区分3,深夜区分4"
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")

	select case cfMkArraySearchData(xStr,apRecCnt,agDataTbl_Time,false)
	case SQL_SUCCESS
		for apIdx = 0 to 3
			agTime(apIdx) = agDataTbl_Time(apIdx,0)
			agShinnyaKubun(apIdx) = agDataTbl_Time(apIdx+4,0)
		next
	case SQL_DATA_NONE
	case SQL_NG 
	'エラー
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataGet_TankaTime2(meisai.asp):ﾃﾞｰﾀ(勤怠基本)取得[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    call asDisplayMsg(99)
	    exit function
	end select
'2006/05/22 Ver 6.5.11 by T.Yoshimura----BEGIN
	'M_単価時間設定:追加
	xStr = "INSERT INTO M_単価時間設定 ("
	xStr = xStr & "企業CD,業態CD,店舗CD,適用区分"
	xStr = xStr & ",単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1"
	xStr = xStr & ",単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2"
	xStr = xStr & ",単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3"
	xStr = xStr & ",単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4"
	xStr = xStr & ",残業UP設定,残業UP設定区分,特殊日付FROM,特殊日付TO,基本単価UP設定,基本単価UP設定区分"
	xStr = xStr & ",ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("wk_ComCD") & ",0,0,0"
	xStr = xStr & ",'" & agTime(0) & "',0,1," & agShinnyaKubun(0)
	xStr = xStr & ",'" & agTime(1) & "',0,1," & agShinnyaKubun(1)
	xStr = xStr & ",'" & agTime(2) & "',0,1," & agShinnyaKubun(2)
	xStr = xStr & ",'" & agTime(3) & "',0,1," & agShinnyaKubun(3)
	xStr = xStr & ",0,1,'','',0,0"
	xStr = xStr & ",'" & Session("LogonID")  & "','" & cfSetDatetime()  & "')"
	'M_単価時間設定更新
	objConn.EXECUTE xStr,apRecCnt
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataGet_TankaTime2(meisai.asp):ﾃﾞｰﾀ(単価時間設定)更新[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
'2006/05/22 Ver 6.5.11 by T.Yoshimura----END
	asDataGet_TankaTime2 = true
	
end function
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END

function asDataTouroku_Kintai()
'************************************************************************
'*  関数名　　: function asDataTouroku_Kintai() 
'*  版数　　　: 001
'*  機能概要　: データ更新(勤怠基本)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2005/02/25 Rev 5.3.29 by nishimura M_単価時間設定の単価１～４開始時間を更新
'*            : 2006/05/11 Ver 6.5.11 従業員承認機能の設定項目追加
'*                                    単価時間設定マスタとの同期 by T.Yoshimura
'*            : 2009/12/14 Rev 9.12.14 休憩自動打刻対応 by Seike
'************************************************************************
    Dim apintRecCont
    Dim apIdx
    Dim apRecCnt

 	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataTouroku_Kintai(meisai.asp):ﾃﾞｰﾀ(勤怠基本)更新", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
    
    asDataTouroku_Kintai = false
    
on error resume next    
	
	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_勤怠基本 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_勤怠基本 ("
'項目削除 2004/11/09 by Motono----s
'		xStr = xStr & "企業CD,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,金額計算端数,"
		xStr = xStr & "企業CD,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替時刻,金額計算端数,"
'項目削除 2004/11/09 by Motono----e
		xStr = xStr & "深夜残業率,休出残業率,出勤時間,出勤まるめ,遅刻時間,遅刻まるめ,早退時間,早退まるめ,"
		xStr = xStr & "休憩時間,休憩まるめ,普通残業上限,深夜残業上限,休出残業上限,普通残業端数,"
		xStr = xStr & "普通残業まるめ,深夜残業端数,深夜残業まるめ,休出残業端数,休出残業まるめ,WEB修正区分,EXE修正区分,"
		'xStr = xStr & "食事単価,"
		xStr = xStr & "退勤時間設定区分,"
		xStr = xStr & "ﾕｰｻﾞID,更新日付"
		
		'ins-sta Rev 5.3.29 by nishimura
		for apIdx = 1 to 4
			xStr = xStr & ",単価" & apIdx & "開始時間 "
			xStr = xStr & ",深夜区分" & apIdx 
		next
		for apIdx = 1 to 3
			xStr = xStr & ",ｶｳﾝﾄ" & apIdx & "名称 "
		next
		xStr = xStr & ",人件費まるめ区分"
		'ins-end Rev 5.3.29
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & ",本部承認区分"
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
		xStr = xStr & ",新旧勤怠管理区分"
'▼Rev 9.12.14	add▼
		xStr = xStr & ",休憩打刻区分"
		xStr = xStr & ",休憩設定時間1"
		xStr = xStr & ",休憩設定時間2"
'▲by Seike	end▲
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & Request("hidKintai") & ","
		xStr = xStr & Request("radGetudo") & ","
		xStr = xStr & Request("hidKintaiPA") & ","
		xStr = xStr & Request("radGetudoPA") & ","
		xStr = xStr & "'" & Request("hidKirikae") & "',"
'項目削除(画面上) 2001/12/25 by tashiro----s
'画面上項目復旧 2002/02/28 by hayashida----s
'画面上項目削除 2004/11/09 by Motono----s
'		xStr = xStr & "'" & Request("hidJikyuTanka1") & "',"
'		xStr = xStr & "'" & Request("hidJikyuTanka2") & "',"
'		xStr = xStr & "'" & Request("hidJikyuTanka3") & "',"
'		xStr = xStr & "'" & Request("hidJikyuTanka4") & "',"
'		xStr = xStr & "'','','','',"
'項目削除(画面上) 2001/12/25 by tashiro----e
'画面上項目復旧 2002/02/28 by hayashida----s
'画面上項目削除 2004/11/09 by Motono----e
		xStr = xStr & Request("hidKingakuKeisan") & ","
		xStr = xStr & "0,0,"
		xStr = xStr & Request("hidSyukkinT") & ","
		xStr = xStr & "0,15,0,15,0,"
		xStr = xStr & Request("hidKyukeiT") & ","
		xStr = xStr & "0,0,0,0,0,0,0,0,0,0,"
		xStr = xStr & Request("hidWEBSyuseiKbn") & ","		
		xStr = xStr & Request("hidEXESyuseiKbn") & ","		
		'食事コメント＆退勤時間設定区分追加 02/09/10 miyagi
		'xStr = xStr & clng(Request("txtSyokujiTanka")) & ","		
		xStr = xStr & clng(Request("radTaikinkbn")) & ","	
		
		xStr = xStr & "'" & Session("LogonID") & "',"
		
		'ins-sta Rev 5.3.29 by nishimura
		'xStr = xStr & "'" & cfSetDateTime() & "')"
		xStr = xStr & "'" & cfSetDateTime() & "'"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
'		'深夜時間を初期設定
'		xStr = xStr & ",'" & "05:00" & "'"
'		xStr = xStr & ",0"
'		xStr = xStr & ",'" & "22:00" & "'"
'		xStr = xStr & ",1"
'		for apIdx = 2 to 3
'			xStr = xStr & ",'',0"
'		next 
		' 単価n開始時間、深夜区分nに取得した時間を設定
		for apIdx = 0 to 3
			xStr = xStr & ",'" & agTime(apIdx) & "'"
			xStr = xStr & "," & agShinnyaKubun(apIdx)
		next
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		for apIdx = 1 to 3
			xStr = xStr & ",'" & Request("txtCountNm" & apIdx) & "'"
		next 
		xStr = xStr & ",'" & Request("selJinkenhiMarume") & "'"
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & ",'" & Request("radJugyoinShonin") & "'"
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
		xStr = xStr & ",1 "
		'▼Rev 9.12.14	add▼
		xStr = xStr & " , " & Request("radKyukeiShien")
		xStr = xStr & " , " & Request("hidKyukeiSetteiTimeFirst")
		xStr = xStr & " , " & Request("hidKyukeiSetteiTimeSecond")
		'▲by Seike	end▲
		xStr = xStr & " ) "
		'ins-end Rev 5.3.29
	else
	'更新
		xStr = "UPDATE M_勤怠基本 SET "
		xStr = xStr & "締日 = " & Request("hidKintai") & ","
		xStr = xStr & "月度ﾌﾗｸﾞ = " & Request("radGetudo") & ","
		xStr = xStr & "締日PA = " & Request("hidKintaiPA") & ","
		xStr = xStr & "月度ﾌﾗｸﾞPA = " & Request("radGetudoPA") & ","
		xStr = xStr & "日付切替時刻 = '" & Request("hidKirikae") & "',"
		'▼Rev 9.12.14 ▼
		xStr = xStr & "休憩打刻区分	= " & Request("radKyukeiShien") & ","
		xStr = xStr & "休憩設定時間1 = " & Request("hidKyukeiSetteiTimeFirst") & ","
		xStr = xStr & "休憩設定時間2 = " & Request("hidKyukeiSetteiTimeSecond") & ","
		'▲by Seike	end▲
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
''画面上項目復旧 2002/02/28 by hayashida----s
''項目削除(画面上) 2001/12/25 by tashiro----s
'		xStr = xStr & "単価1開始時間 = '05:00',"
'		xStr = xStr & "単価2開始時間 = '22:00',"
'		xStr = xStr & "単価3開始時間 = '',"
'		xStr = xStr & "単価4開始時間 = '',"
''		xStr = xStr & "単価1開始時間 = '',"
''		xStr = xStr & "単価2開始時間 = '',"
''		xStr = xStr & "単価3開始時間 = '',"
''		xStr = xStr & "単価4開始時間 = '',"
''項目削除(画面上) 2001/12/25 by tashiro----e
''画面上項目復旧 2002/02/28 by hayashida----s
'		xStr = xStr & "深夜区分1 = 0,"
'		xStr = xStr & "深夜区分2 = 1,"
'		xStr = xStr & "深夜区分3 = 0,"
'		xStr = xStr & "深夜区分4 = 0,"
		' 単価n開始時間、深夜区分nに取得した時間を設定
		for apIdx = 0 to 3
			xStr = xStr & "単価" & (apIdx+1) & "開始時間 = '" & agTime(apIdx) & "',"
			xStr = xStr & "深夜区分" & (apIdx+1) & " = " & agShinnyaKubun(apIdx) & ","
		next
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END


		xStr = xStr & "金額計算端数 = " & Request("hidKingakuKeisan") & ","
		xStr = xStr & "出勤時間 = " & Request("hidSyukkinT") & ","
		xStr = xStr & "休憩時間 = " & Request("hidKyukeiT") & ","
		xStr = xStr & "WEB修正区分 = " & Request("hidWEBSyuseiKbn") & ","
		xStr = xStr & "EXE修正区分 = " & Request("hidEXESyuseiKbn") & ","
		
		'xStr = xStr & "食事単価 = " & clng(Request("txtSyokujiTanka")) & ","
		xStr = xStr & "退勤時間設定区分 = " & clng(Request("radTaikinkbn")) & ","	
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		
		'ins-sta Rev 5.3.29 by nishimura
		'for apIdx = 0 to 3
		'	xStr = xStr & ",単価" & apIdx + 1 & "開始時間 = '" & agTime(apIdx) & "'"
		'next 
		for apIdx = 1 to 3
			xStr = xStr & ",ｶｳﾝﾄ" & apIdx & "名称 = '" & Request("txtCountNm" & apIdx) & "'"
		next 
		xStr = xStr & ",人件費まるめ区分 = " & Request("selJinkenhiMarume")
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & ",本部承認区分 = " & Request("radJugyoinShonin")
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
		'ins-end Rev 5.3.29
		xStr = xStr & ",新旧勤怠管理区分 = 1" 
		
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataTouroku_Kintai(meisai.asp):ﾃﾞｰﾀ(勤怠基本)更新[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objRS.Close
	
	asDataTouroku_Kintai = true
	
end function

function asDataTouroku_Shift()
'************************************************************************
'*  関数名　　: function asDataTouroku_Shift() 
'*  版数　　　: 001
'*  機能概要　: データ更新(シフト基本)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 1.0.0 版数を001とする  by 田代
'*            : 2006/05/11 Ver 6.5.11 単価時間設定マスタとの同期 by T.Yoshimura
'************************************************************************
    Dim apintRecCont

 	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDataTouroku_Shift(meisai.asp):ﾃﾞｰﾀ(ｼﾌﾄ基本)更新", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
    
    asDataTouroku_Shift = false
    
on error resume next    

	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_ｼﾌﾄ基本 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_ｼﾌﾄ基本 ("
		xStr = xStr & "企業CD,出力時間区分,分析時間単位,開始時間,終了時間,必要人数区分,ﾕｰｻﾞID,更新日付"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & ",単価1時間,単価2時間,単価3時間,単価4時間"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & Request("selShutsuryokuTanni") & ","
		xStr = xStr & Request("selBunsekiTanni") & ","
		xStr = xStr & "'" & Request("hidKaishi") & "',"
		xStr = xStr & "'" & Request("hidShuuryou") & "',"
		xStr = xStr & Request("radNinzu") & ","
		xStr = xStr & "'" & Session("LogonID") & "',"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
'		xStr = xStr & "'" & cfSetDateTime() & "')"
		xStr = xStr & "'" & cfSetDateTime() & "',"
		xStr = xStr & "'" & agTime(0) & "',"
		xStr = xStr & "'" & agTime(1) & "',"
		xStr = xStr & "'" & agTime(2) & "',"
		xStr = xStr & "'" & agTime(3) & "'"
		xStr = xStr & ")"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
	else
	'更新
		xStr = "UPDATE M_ｼﾌﾄ基本 SET "
		xStr = xStr & "出力時間区分 = " & Request("selShutsuryokuTanni") & ","
		xStr = xStr & "分析時間単位 = " & Request("selBunsekiTanni") & ","
		xStr = xStr & "開始時間 = '" & Request("hidKaishi") & "',"
		xStr = xStr & "終了時間 = '" & Request("hidShuuryou") & "',"
		xStr = xStr & "必要人数区分 = " & Request("radNinzu") & ","
'2006/05/11 Ver 6.5.11 by T.Yoshimura----BEGIN
		xStr = xStr & "単価1時間 = '" & agTime(0) & "',"
		xStr = xStr & "単価2時間 = '" & agTime(1) & "',"
		xStr = xStr & "単価3時間 = '" & agTime(2) & "',"
		xStr = xStr & "単価4時間 = '" & agTime(3) & "',"
'2006/05/11 Ver 6.5.11 by T.Yoshimura----END
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asDataTouroku_Shift(meisai.asp):ﾃﾞｰﾀ(ｼﾌﾄ基本)更新[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objRS.Close
	
	asDataTouroku_Shift = true

end function

function afDataTouroku_Syusei
'************************************************************************
'*  関数名　　: function afDataTouroku_Syusei() 
'*  版数　　　: 001
'*  機能概要　: データ更新(企業修正)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
    Dim apintRecCont
 
 	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDataTouroku_Syusei(meisai.asp):ﾃﾞｰﾀ(企業修正)更新", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
   
    afDataTouroku_Syusei = false
    
on error resume next
	
	xStr = "SELECT 企業CD FROM M_企業修正 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		xStr = "insert into M_企業修正 (企業CD,勤怠修正区分,勤怠応援区分) values(" & Session("wk_ComCD") & "," & cint(request("radSyainkbn"))& "," & cint(request("hidKintaiouenKbn")) & ")"	
	else
		xStr = "update M_企業修正 set 勤怠修正区分 = " & cint(request("radSyainkbn")) & ", 勤怠応援区分 = " & cint(request("hidKintaiouenKbn")) & " where 企業CD = " & Session("wk_ComCD")
	end if
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDataTouroku_Syusei(meisai.asp):ﾃﾞｰﾀ(企業修正)更新[" & ERR.DESCRIPTION & "]", "Error","gmf590")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	afDataTouroku_Syusei = true
	
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
    Dim apstrMsg

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asDisplayMsg(meisai.asp):ﾒｯｾｰｼﾞHTML作成", CON_DEBUG,"gmf590")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	function CommandRedrawKoushinNG(){
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";}
	history.forward();
	-->
	</script>
	</head>
	<body onLoad="CommandRedrawKoushinNG();">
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
<script language="JavaScript">
<!--
function afChgBunsekiTanni()
{
    //分の入力制御
    if (frmKoushin.selBunsekiTanni.value == "0"){
        frmKoushin.selKaishiMM.disabled = true;
        frmKoushin.selKaishiMM.selectedIndex = 0;
        frmKoushin.hidKaishi.value = frmKoushin.selKaishiHH.value + ":00";
        frmKoushin.selShuuryouMM.disabled = true;
        frmKoushin.selShuuryouMM.selectedIndex = 0;
        frmKoushin.hidShuuryou.value = frmKoushin.selShuuryouHH.value + ":00";
    }else{
        frmKoushin.selShuuryouMM.disabled = false;
        frmKoushin.selKaishiMM.disabled = false;
    }
}

var subWin

function asOpenMenuCopySubWin(){

	var url	
	var option
	
	url = 'pop.asp'

	option = 'width=965,height=590,'
	option = option + 'toolbar=no,menubar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
-->
</script>




