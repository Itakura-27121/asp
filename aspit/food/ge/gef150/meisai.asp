<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*  更新履歴        : 2009/04/17 Ver 9.4.17  合計シフト時間（ｈ）表示,クリア時不具合対応  by Katahira
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle,xMsg){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle + '&str_msg=' + xMsg;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}

//検索方向、ﾌｪｰｽﾞのセット
function asChgKensakuhoukou(apintKey)
{
	frmMeisai.hidPageIdx.value=frmMeisai.selPage.selectedIndex;
	frmMeisai.hidKensakuHoukou.value=apintKey;
	frmMeisai.hidPhase.value=1;
}

//データ更新チェック
function afUpdate()
{
var xRow;
var xCol;
var xCnt;

	if (afCheck()==false){return false;}

	if(! confirm("更新します。よろしいですか？")) {
		parent.fraCommand.asDisable(1);
		return true;
	}

	document.frmMeisai.hidPhase.value=3
	afDisFalse();
	frmMeisai.submit();
	return true;
}

-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim agstrSessionID          'SESSION
	Dim agstrSystemDate         'システム日付
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrKaisiTime			'開始時間
	Dim agintBunseki			'分析時間単位
	Dim agintPhase              'ﾌｪｰｽﾞ
	
	'検索部
	Dim aglngSelTenpoCd			'選択店舗
	Dim aglngSelBusyoCd			'選択部署
	Dim agstrDate			    '検索日付
	Dim aglngSyainCd			'従業員CD
	Dim agstrSyainNm			'氏名
	Dim agstrErrMD              'エラー月日
	
	Dim agstrTblData()			'検索結果データ
	Dim aglngDataCnt			'検索データ総数
	Dim agintRcdNum
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrNinzuTblData()		'必要人数結果データ
	Dim agintKensakuHoukou	    '検索方向
	Dim agstrHaichiF()			'人員配置F,申請F
	Dim agstrHaichiCnt			'件数
	Dim agstrJinin()			'必要人員数
	Dim agintJininCnt			'件数
	Dim agstrShifuto()          'シフト人数配列
'2009/04/17:ADD-start by katahira
	Dim agstrShifuto_time()     'シフト時間配列		
'2009/04/17:ADD-end by katahira		
	Dim agintSort				'表示順
	Dim agintKensu              '表示件数
	
	Const KIRIAGE = 0
	Const KIRISUTE = 1
	
	'メイン
	call asMain
	
	'DB接続解除
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名          : asMain
'*  版数            : 001
'*  機能概要        : メイン処理
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'SESSIONID
	if Request("hidSessionid") = "" then
		agstrSessionID = Session.SessionID
	else
		agstrSessionID = Request("hidSessionid")
	end if
	'システム日付
	if Request("hidSysDate") = "" then
		agstrSystemDate = cfSetDatetime()
	else
		agstrSystemDate = Request("hidSysDate")
	end if
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'選択店舗
	aglngSelTenpoCd = Request("selTenpo")					
	'選択店舗
	aglngSelBusyoCd = Request("selBusyo")					
	'従業員
	aglngSyainCd = Request("txtSyainCd")
	'対象日付の取得
	agstrDate = Request("hidDate")
	'表示順
	agintSort = Request("hidSort")
	'表示件数
	agintKensu = request("selKensu")
	
	'検索方向
	if Request("hidKensakuHoukou")="" then
		'初期画面
		agintKensakuHoukou = 0	
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	'ﾚｺｰﾄﾞ番号
	agintRcdNum = Request("hidRcdNumber")
	
	'開始時間取得
    apstrSQL = "SELECT 企業CD FROM M_ｼﾌﾄ基本 "
    apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd 
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
    case SQL_DATA_NONE
		Call asDispHTML(2)
		exit sub
    case SQL_NG
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
        exit sub
    end select

	'ﾌｪｰｽﾞ
	agintPhase = Request("hidPhase")

	if aglngSyainCd <> "" then
		'社員名を取得
		if Not(afGetData_SyainName()) then exit sub
	end if
		
	select case agintPhase
	case 0		
		'表示用ワーク作成
		if Not(afBatchExe(0)) then exit sub
		'hiddenHTML作成
		Call asEditHTML_hidden()
		
	'【前へ次へボタン押下時】
	case 1
		'データをワークに更新
		if Not(afUpdData_Work()) then exit sub
		'検索データ表示
		Call asEditHTML_Jugyoin()
	
	'【検索ボタン押下時(バッチにてデータ作成成功)】
	case 2
		'検索データ表示
		Call asEditHTML_Jugyoin()
		
	'【更新ボタン押下時】
	case 3
		'データをワークに更新
		if Not(afUpdData_Work()) then exit sub
		'人員配置F更新
		if Not(afBatchExe(1)) then exit sub
		'hiddenHTML作成
		Call asEditHTML_hidden()
		
	'【更新OK】
	case 4
		Call asDispHTML(4)
		
	'【勤怠基本マスタなし】
	case 5
		Call asDispHTML(2)
	
	'【クリア処理】
	case 6
		'データをワークに更新
		if Not(afUpdData_Work()) then exit sub
		'指定日付のデータをクリア
		if Not(afClear_Work()) then exit sub
		'検索データ表示
		Call asEditHTML_Jugyoin()	

	'【バッチにてDBエラー】
	case 9
		Call asDispHTML(99)
	end select
	
end sub

function afBatchExe(xFlg)
'************************************************************************
'*  関数名          : afBatchExe
'*  版数            : 001
'*  機能概要        : バッチ起動
'*  引数　　　      : xFlg 0:表示用ワーク作成 1:人員配置F更新
'*  戻り値　　      : true:成功 False:失敗
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
Dim apstrCommand		'引数
Dim xExe
Dim apstrSQL
Dim xRcdCount
	
	afBatchExe = false
	
	on error resume next
	
	if aglngSelBusyoCd = "NOSELECT" then
		aglngSelBusyoCd = ""
	end if
	
    apstrSQL = " DELETE FROM W_処理状況 "
    apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemDate & "'"
    
	objConn.EXECUTE apstrSQL,xRcdCount
	If Err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afBatchExe(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
		exit function
	End if
	
	' EXE引数文字列を作成
	apstrCommand = CStr(ASPIT_TYPE)
	apstrCommand = apstrCommand & CStr(xFlg) '処理フラグ「0:表示用ワーク作成 1:人員配置F更新」
	apstrCommand = apstrCommand & CStr(right("00000000000000000000" & agstrSessionID,20))'ｾｯｼｮﾝID
	apstrCommand = apstrCommand & CStr(agstrSystemdate)						'作成日時
	apstrCommand = apstrCommand & Right("00000000" & CStr(aglngKigyoCd), 8) '企業CD
	apstrCommand = apstrCommand & Right("0000" & CStr(aglngSelTenpoCd), 4)  '店舗CD
	apstrCommand = apstrCommand & Right("0000" & CStr(aglngSelBusyoCd), 4)  '部署CD
	apstrCommand = apstrCommand & Right("00000000" & CStr(aglngSyainCd), 8) '社員CD
	apstrCommand = apstrCommand & CStr(agstrDate)                           '基点日
	apstrCommand = apstrCommand & Session("LogonID")					    'ﾕｰｻﾞID
	
	xExe="gep180.exe " & apstrCommand
	
%>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=agstrSessionID%>','<%=agstrSystemdate%>',5,'<%=xExe%>','<%=GE_STYLESHEET%>','データ表示中です。表示までしばらくお待ちください。');
 -->
</script>
<%	
		
	afBatchExe = true
		
end function

function afUpdData_Work()
'************************************************************************
'*  関数名          : afUpdData_Work
'*  版数            : 001
'*  機能概要        : ワーク更新
'*  引数　　　      : 無し
'*  戻り値　　      : true:成功 False:失敗
'*  備考            :
'*  更新履歴        : 2007/12/05 Ver 7.11.30 新規作成  by Iiduka
'*  更新履歴        : 2009/04/17 Ver 9.4.17  退勤時間未入力でクリア時エラーとなる不具合対応  by Katahira
'************************************************************************
Dim apstrSQL      'SQL
Dim xRcdCount     '処理件数
Dim xIdx
Dim xDataShainCd  '社員名
Dim xDataFNm1     '出勤時間
Dim xDataFNm2     '出勤時間
Dim xDataFNm3     '出勤時間
Dim xDataFNm4     '出勤時間
Dim xDataFNm5     '出勤時間
Dim xDataFNm6     '出勤時間
Dim xDataFNm7     '出勤時間
Dim xDataTNm1     '退勤時間
Dim xDataTNm2     '退勤時間
Dim xDataTNm3     '退勤時間
Dim xDataTNm4     '退勤時間
Dim xDataTNm5     '退勤時間
Dim xDataTNm6     '退勤時間
Dim xDataTNm7     '退勤時間
Dim xDataFlgNm1   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm2   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm3   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm4   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm5   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm6   '更新ﾌﾗｸﾞ(1:更新有)
Dim xDataFlgNm7   '更新ﾌﾗｸﾞ(1:更新有)

	afUpdData_Work = false
	
	on error resume next

	for xIdx = 0 to Request("hidDispKensu")
		xDataShainCd = "hidShainCd" & xIdx
		xDataFNm1 = "txtZikan1F" & xIdx
		xDataFNm2 = "txtZikan2F" & xIdx
		xDataFNm3 = "txtZikan3F" & xIdx
		xDataFNm4 = "txtZikan4F" & xIdx
		xDataFNm5 = "txtZikan5F" & xIdx
		xDataFNm6 = "txtZikan6F" & xIdx
		xDataFNm7 = "txtZikan7F" & xIdx
		xDataTNm1 = "txtZikan1T" & xIdx
		xDataTNm2 = "txtZikan2T" & xIdx
		xDataTNm3 = "txtZikan3T" & xIdx
		xDataTNm4 = "txtZikan4T" & xIdx
		xDataTNm5 = "txtZikan5T" & xIdx
		xDataTNm6 = "txtZikan6T" & xIdx
		xDataTNm7 = "txtZikan7T" & xIdx
		xDataFlgNm1 = "hidKoushinFlg1" & xIdx
		xDataFlgNm2 = "hidKoushinFlg2" & xIdx
		xDataFlgNm3 = "hidKoushinFlg3" & xIdx
		xDataFlgNm4 = "hidKoushinFlg4" & xIdx
		xDataFlgNm5 = "hidKoushinFlg5" & xIdx
		xDataFlgNm6 = "hidKoushinFlg6" & xIdx
		xDataFlgNm7 = "hidKoushinFlg7" & xIdx
		'SQL文
		apstrSQL = "UPDATE WE_週間ｼﾌﾄ入力 SET"
'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm1) <> ""  then
		if Request(xDataFNm1) <> "" and  Request(xDataTNm1) <> "" then			
'2009/04/17:UPD-end by katahira		

			if Request(xDataFNm1) >= Request(xDataTNm1) then
				apstrSQL = apstrSQL & " 労働時間1 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm1),2))*60 + CCur(right(Request(xDataFNm1),2))) - CCur((CCur(left(Request(xDataTNm1),2))+24)*60 + CCur(right(Request(xDataTNm1),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間1 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm1),2))*60 + CCur(right(Request(xDataFNm1),2))) - CCur(CCur(left(Request(xDataTNm1),2))*60 + CCur(right(Request(xDataTNm1),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間1 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間1 = '" & Request(xDataFNm1) & "',"
		apstrSQL = apstrSQL & " 退勤時間1 = '" & Request(xDataTNm1) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 1) then
			if Request(xDataFlgNm1) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ1 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ1 = " & Request(xDataFlgNm1) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm1) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ1 = " & Request(xDataFlgNm1) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm2) <> ""  then
		if Request(xDataFNm2) <> "" and  Request(xDataTNm2) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm2) >= Request(xDataTNm2) then
				apstrSQL = apstrSQL & " 労働時間2 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm2),2))*60 + CCur(right(Request(xDataFNm2),2))) - CCur((CCur(left(Request(xDataTNm2),2))+24)*60 + CCur(right(Request(xDataTNm2),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間2 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm2),2))*60 + CCur(right(Request(xDataFNm2),2))) - CCur(CCur(left(Request(xDataTNm2),2))*60 + CCur(right(Request(xDataTNm2),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間2 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間2 = '" & Request(xDataFNm2) & "',"
		apstrSQL = apstrSQL & " 退勤時間2 = '" & Request(xDataTNm2) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 2) then
			if Request(xDataFlgNm2) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ2 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ2 = " & Request(xDataFlgNm2) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm2) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ2 = " & Request(xDataFlgNm2) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm3) <> ""  then
		if Request(xDataFNm3) <> "" and  Request(xDataTNm3) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm3) >= Request(xDataTNm3) then
				apstrSQL = apstrSQL & " 労働時間3 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm3),2))*60 + CCur(right(Request(xDataFNm3),2))) - CCur((CCur(left(Request(xDataTNm3),2))+24)*60 + CCur(right(Request(xDataTNm3),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間3 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm3),2))*60 + CCur(right(Request(xDataFNm3),2))) - CCur(CCur(left(Request(xDataTNm3),2))*60 + CCur(right(Request(xDataTNm3),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間3 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間3 = '" & Request(xDataFNm3) & "',"
		apstrSQL = apstrSQL & " 退勤時間3 = '" & Request(xDataTNm3) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 3) then
			if Request(xDataFlgNm3) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ3 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ3 = " & Request(xDataFlgNm3) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm3) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ3 = " & Request(xDataFlgNm3) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm4) <> ""  then
		if Request(xDataFNm4) <> "" and  Request(xDataTNm4) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm4) >= Request(xDataTNm4) then
				apstrSQL = apstrSQL & " 労働時間4 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm4),2))*60 + CCur(right(Request(xDataFNm4),2))) - CCur((CCur(left(Request(xDataTNm4),2))+24)*60 + CCur(right(Request(xDataTNm4),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間4 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm4),2))*60 + CCur(right(Request(xDataFNm4),2))) - CCur(CCur(left(Request(xDataTNm4),2))*60 + CCur(right(Request(xDataTNm4),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間4 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間4 = '" & Request(xDataFNm4) & "',"
		apstrSQL = apstrSQL & " 退勤時間4 = '" & Request(xDataTNm4) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 4) then
			if Request(xDataFlgNm4) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ4 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ4 = " & Request(xDataFlgNm4) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm4) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ4 = " & Request(xDataFlgNm4) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm5) <> ""  then
		if Request(xDataFNm5) <> "" and  Request(xDataTNm5) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm5) >= Request(xDataTNm5) then
				apstrSQL = apstrSQL & " 労働時間5 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm5),2))*60 + CCur(right(Request(xDataFNm5),2))) - CCur((CCur(left(Request(xDataTNm5),2))+24)*60 + CCur(right(Request(xDataTNm5),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間5 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm5),2))*60 + CCur(right(Request(xDataFNm5),2))) - CCur(CCur(left(Request(xDataTNm5),2))*60 + CCur(right(Request(xDataTNm5),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間5 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間5 = '" & Request(xDataFNm5) & "',"
		apstrSQL = apstrSQL & " 退勤時間5 = '" & Request(xDataTNm5) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 5) then
			if Request(xDataFlgNm5) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ5 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ5 = " & Request(xDataFlgNm5) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm5) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ5 = " & Request(xDataFlgNm5) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm6) <> ""  then
		if Request(xDataFNm6) <> "" and  Request(xDataTNm6) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm6) >= Request(xDataTNm6) then
				apstrSQL = apstrSQL & " 労働時間6 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm6),2))*60 + CCur(right(Request(xDataFNm6),2))) - CCur((CCur(left(Request(xDataTNm6),2))+24)*60 + CCur(right(Request(xDataTNm6),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間6 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm6),2))*60 + CCur(right(Request(xDataFNm6),2))) - CCur(CCur(left(Request(xDataTNm6),2))*60 + CCur(right(Request(xDataTNm6),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間6 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間6 = '" & Request(xDataFNm6) & "',"
		apstrSQL = apstrSQL & " 退勤時間6 = '" & Request(xDataTNm6) & "',"
		if (agintPhase = 6 and Request("hidClearNo") = 6) then
			if Request(xDataFlgNm6) = "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ6 = 0,"
			else
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ6 = " & Request(xDataFlgNm6) & ","
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm6) <> "" then
				apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ6 = " & Request(xDataFlgNm6) & ","
			end if
		end if

'2009/04/17:UPD-start by katahira
'退勤時間未入力でクリア時エラーとなる不具合対応
'		if Request(xDataFNm7) <> ""  then
		if Request(xDataFNm7) <> "" and  Request(xDataTNm7) <> "" then			
'2009/04/17:UPD-end by katahira
			if Request(xDataFNm7) >= Request(xDataTNm7) then
				apstrSQL = apstrSQL & " 労働時間7 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm7),2))*60 + CCur(right(Request(xDataFNm7),2))) - CCur((CCur(left(Request(xDataTNm7),2))+24)*60 + CCur(right(Request(xDataTNm7),2))))/60 & ","
			else
				apstrSQL = apstrSQL & " 労働時間7 = "
				apstrSQL = apstrSQL & Abs(CCur(CCur(left(Request(xDataFNm7),2))*60 + CCur(right(Request(xDataFNm7),2))) - CCur(CCur(left(Request(xDataTNm7),2))*60 + CCur(right(Request(xDataTNm7),2))))/60 & ","
			end if
		else
			apstrSQL = apstrSQL & " 労働時間7 = 0,"
		end if
		apstrSQL = apstrSQL & " 出勤時間7 = '" & Request(xDataFNm7) & "',"
		apstrSQL = apstrSQL & " 退勤時間7 = '" & Request(xDataTNm7) & "'"
		if (agintPhase = 6 and Request("hidClearNo") = 7) then
			if Request(xDataFlgNm7) = "" then
				apstrSQL = apstrSQL & " ,更新ﾌﾗｸﾞ7 = 0"
			else
				apstrSQL = apstrSQL & " ,更新ﾌﾗｸﾞ7 = " & Request(xDataFlgNm7)
			end if
		end if
		if (agintPhase <> 6) then
			if Request(xDataFlgNm7) <> "" then
				apstrSQL = apstrSQL & " ,更新ﾌﾗｸﾞ7 = " & Request(xDataFlgNm7)
			end if
		end if
		apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemDate & "'"
		apstrSQL = apstrSQL & " AND 企業CD = " & aglngKigyoCd
		apstrSQL = apstrSQL & " AND 社員CD = " & Request(xDataShainCd)
		
		objConn.EXECUTE apstrSQL,xRcdCount
		If Err<>0 Then
			'エラー
			Call csOutputLogTxt(err.number, "afUpdData_Work(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
			Call asDispHTML(99)
			exit function
		End If
	next
		
	afUpdData_Work = true
		
end function

function afClear_Work()
'************************************************************************
'*  関数名          : afClear_Work
'*  版数            : 001
'*  機能概要        : 指定日付のデータをクリア
'*  引数　　　      : 無し
'*  戻り値　　      : true:成功 False:失敗
'*  備考            :
'*  更新履歴        : 2007/12/09 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
Dim apstrSQL
Dim xRcdCount

	afClear_Work = false
	
	on error resume next
	
    apstrSQL = "UPDATE WE_週間ｼﾌﾄ入力 SET"
    apstrSQL = apstrSQL & " 労働時間" & Request("hidClearNo") & " = 0,"
    apstrSQL = apstrSQL & " 出勤時間" & Request("hidClearNo") & " = '',"
    apstrSQL = apstrSQL & " 退勤時間" & Request("hidClearNo") & " = '',"
    apstrSQL = apstrSQL & " 更新ﾌﾗｸﾞ" & Request("hidClearNo") & " = 1"
    apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemDate & "'"
    apstrSQL = apstrSQL & " AND 所在ﾌﾗｸﾞ" & Request("hidClearNo") & " = 0"
    
	objConn.EXECUTE apstrSQL,xRcdCount
	If Err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afClear_Work(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
		exit function
	End if
		
	afClear_Work = true
		
end function

function afGetData_SyainName()
'************************************************************************
'*  関数名          : afGetData_SyainName
'*  版数            : 001
'*  機能概要        : 社員名の取得
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
Dim apstrSQL        'SQL
Dim apstrResult     '結果
    
    afGetData_SyainName = false

	apstrSQL = "SELECT 氏名 FROM M_社員 "
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 社員CD = " & aglngSyainCd

    select case cfGetSearchData(apstrSQL,apstrResult,false)
    case SQL_SUCCESS
        agstrSyainNm = apstrResult
    case SQL_DATA_NONE
		Call asDispHTML(3)
		exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetData_SyainName(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
        exit function
    end select
    
    afGetData_SyainName = true
    
end function

Sub asEditHTML_Jugyoin()
'************************************************************************
'*  関数名          : asEditHTML_Jugyoin
'*  版数            : 001
'*  機能概要        : 明細表示HTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*  更新履歴        : 2009/04/17 Ver 9.4.17  合計シフト時間（ｈ）表示  by Katahira
'************************************************************************
Dim apstrBackHtml	'HTML作成用
Dim apstrNextHtml	'HTML作成用
Dim xIdx
Dim xIdx2
Dim apstrSQL
Dim apstrTemp()
Dim apintTemp

	'エラーチェック
	apstrSQL = "SELECT 店舗CD,部署CD,社員CD,更新日付"
	apstrSQL = apstrSQL & " FROM WE_週間ｼﾌﾄ入力"
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
	apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
	apstrSQL = apstrSQL & " AND 更新日付 like '%ERROR%'"
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
    case SQL_NG
		Call csOutputLogTxt(err.number, "asEditHTML_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
        exit sub
    case SQL_SUCCESS
		'他店舗登録有
		if apstrTemp(0,0) <> "0" and apstrTemp(1,0) = "0" then
			aglngSyainCd = apstrTemp(2,0)
			agstrErrMD = Mid(apstrTemp(3,0), 6, 5)
			Call asDispHTML(6)
		end if
		'他部署登録有
		if apstrTemp(0,0) = "0" and apstrTemp(1,0) <> "0" then
			aglngSyainCd = apstrTemp(2,0)
			agstrErrMD = Mid(apstrTemp(3,0), 6, 5)
			Call asDispHTML(7)
		end if
		'複数シフト登録有	
		if apstrTemp(0,0) <> "0" and apstrTemp(1,0) <> "0" then
			aglngSyainCd = apstrTemp(2,0)
			agstrErrMD = Mid(apstrTemp(3,0), 6, 5)
			Call asDispHTML(8)
		end if
		exit sub
    end select

	'シフト人数取得
	redim agstrShifuto(6)
	for xIdx = 0 to 6
		apstrSQL = "SELECT 社員CD"
		apstrSQL = apstrSQL & " FROM WE_週間ｼﾌﾄ入力"
		apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
		apstrSQL = apstrSQL & " AND 出勤時間" & xIdx + 1 & " <> ''"
		select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
		case SQL_NG
			Call csOutputLogTxt(err.number, "asEditHTML_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
			Call asDispHTML(99)
		    exit sub
		end select
		agstrShifuto(xIdx) = apintTemp
	next

'2009/04/17:ADD-start by katahira
	'シフト時間取得
	redim agstrShifuto_time(6)
	for xIdx = 0 to 6
		apstrSQL = "SELECT SUM(労働時間" & xIdx + 1 & ")"
		apstrSQL = apstrSQL & " FROM WE_週間ｼﾌﾄ入力"
		apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
		apstrSQL = apstrSQL & " AND 出勤時間" & xIdx + 1 & " <> ''"
		select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
		case SQL_NG
			Call csOutputLogTxt(err.number, "asEditHTML_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
			Call asDispHTML(99)
		    exit sub
		end select
		
		if isnull(apstrTemp(0,0)) then
			agstrShifuto_time(xIdx) = FormatNumber(0.00,2,-1,0,-1)
		else
			agstrShifuto_time(xIdx) = FormatNumber(apstrTemp(0,0),2,-1,0,-1)
		end if

	next
'2009/04/17:ADD-end by katahira	

	'必要人数取得
	apstrSQL = "SELECT 年月日,SUM(人数)"
	apstrSQL = apstrSQL & " FROM E_日別時間別人員F"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 時間=99"
	apstrSQL = apstrSQL & " AND 分=99"
	apstrSQL = apstrSQL & " AND 年月日 >= '" & agstrDate & "'"
	apstrSQL = apstrSQL & " AND 年月日 <= '" & Format(DateAdd("d", 6, agstrDate), "yyyy/mm/dd") & "'"
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngSelTenpoCd
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & " AND 部署CD = " & aglngSelBusyoCd
	end if
	apstrSQL = apstrSQL & " GROUP BY 年月日"
	apstrSQL = apstrSQL & " ORDER BY 年月日"
	
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
    case SQL_NG
		Call csOutputLogTxt(err.number, "asEditHTML_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
        exit sub
    case SQL_DATA_NONE,SQL_DATA_DEL
		redim agstrNinzuTblData(6)
	case SQL_SUCCESS
		redim agstrNinzuTblData(6)
		for xIdx = 0 to 6
			for xIdx2 = 0 to apintTemp - 1
				if Format(DateAdd("d", xIdx, agstrDate), "yyyy/mm/dd") = apstrTemp(0,xIdx2) then
					agstrNinzuTblData(xIdx)=apstrTemp(1,xIdx2)
				end if
			next
		next
    end select

	apstrSQL = "SELECT 部署CD,社員CD,氏名,社員区分"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ1,労働時間1,出勤時間1,退勤時間1"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ2,労働時間2,出勤時間2,退勤時間2"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ3,労働時間3,出勤時間3,退勤時間3"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ4,労働時間4,出勤時間4,退勤時間4"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ5,労働時間5,出勤時間5,退勤時間5"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ6,労働時間6,出勤時間6,退勤時間6"
	apstrSQL = apstrSQL & ",所在ﾌﾗｸﾞ7,労働時間7,出勤時間7,退勤時間7"
	apstrSQL = apstrSQL & " FROM WE_週間ｼﾌﾄ入力"
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
	apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
	if agintSort = "0" then		
		apstrSQL = apstrSQL & " ORDER BY (CASE WHEN 更新日付 IS NULL THEN 1 ELSE 0 END),社員CD"
	else
		apstrSQL = apstrSQL & " ORDER BY 部署CD,社員CD"
	end if
	
    agstrResultFlg=cfMkSearchTbl(apstrSQL,agintKensakuHoukou,agintKensu,agintRcdNum,aglngDataCnt,agstrTblData,false)
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		Call asDispHTML(1)
		exit sub
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asEditHTML_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef150")
		Call asDispHTML(99)
		exit sub
	end select

	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		apstrBackHtml=""
		apstrNextHtml=""
	case BUTTON_BACK
	'最後のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='asChgKensakuhoukou(2);if(afCheck()){afDisFalse();frmMeisai.submit();}'>"
		apstrNextHtml=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='asChgKensakuhoukou(2);if(afCheck()){afDisFalse();frmMeisai.submit();}'>"
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='asChgKensakuhoukou(1);if(afCheck()){afDisFalse();frmMeisai.submit();}'>"
	case BUTTON_NEXT
		apstrBackHtml=""
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='asChgKensakuhoukou(1);if(afCheck()){afDisFalse();frmMeisai.submit();}'>"
	end select
		%>
<script Language="JavaScript">
<!--	
//オンロード時処理
function afOnload(){
var xIdx;
var xIdx2;
var xColumn;
var xFlgNm;
var xCount;

	if(frmMeisai.txtZikan1F0.disabled==false){
		frmMeisai.txtZikan1F0.focus();
	}else{
		for (xIdx=1;xIdx<8;xIdx++){
			for (xIdx2=0;xIdx2<<%=UBound(agstrTblData,2)+1%>;xIdx2++){
				xColumn = "txtZikan" + xIdx + "F" + xIdx2;
				if(frmMeisai[xColumn].disabled==false){
					frmMeisai[xColumn].focus();
					return true;
				}
			}
		}
	}
	<% if agintPhase = 6 then %>
		<% if aglngDataCnt < 10 then %>
			xCount = <%=aglngDataCnt%>;
		<% else %>
			xCount = 10;
		<% end if %>
		for (xIdx=0;xIdx<xCount;xIdx++){
			xFlgNm = "hidKoushinFlg" + <%=Request("hidClearNo")%> + xIdx;
			document.frmMeisai[xFlgNm].value="1";
		}
	<% end if%>
}
-->
</script>

<body onload="afOnload();parent.fraCommand.asDisable(1);frmMeisai.hidPageIdx.value=frmMeisai.selPage.selectedIndex;">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<table WIDTH="900px" height="30px" ALIGN="center" BORDER="0" 
	CELLSPACING="0" CELLPADDING="0" STYLE="margin:0px;padding:0px"
	bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="35%" align="right" height="25px" valign="center">
			<%=apstrBackHtml%>&nbsp;</td>
		<td WIDTH="30%" align="center">
			<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0">
			<tr><td NOWRAP bgcolor="<% = PURCHASE_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngDataCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(aglngDataCnt)+clng(agintKensu)-1)\clng(agintKensu)
					if xIdx = clng(agintRcdNum)/clng(agintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aglngDataCnt)+clng(agintKensu)-1)\clng(agintKensu) %>ページ）
				</font></td></tr>
			</table>
		</td>
		<td WIDTH="35%" align="left" height="25px" valign="center">&nbsp;<%=apstrNextHtml%></td>
	</tr>
	</table>
	<%
	'検索結果データ表示
	call asKekkaTbl
	%>

<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	if (afCheck()==false){
		frmMeisai.selPage.selectedIndex=frmMeisai.hidPageIdx.value;
		return false;
	}
	afDisFalse();
	frmMeisai.hidPageIdx.value=frmMeisai.selPage.selectedIndex;
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=1;
	frmMeisai.hidRcdNumber.value=<% = agintKensu %> * (xNum - 2);
	frmMeisai.submit();
}

//enter時、タブ移動処理
function afChgTab(xNo,xTF,xIdx)
{
var xColumn;
var xCount;
var xExitFlg;

xExitFlg=0;

	//表示行
	xCount = <%=UBound(agstrTblData,2)%>;

	//[日毎]
	if(frmMeisai.hidTabSort.value==0){
		do{
			if(xTF=="F"){
				xColumn = "txtZikan" + xNo + "T" + xIdx;
				xNo = xNo;
				xTF = "T";
				xIdx = xIdx;
			}else{
				if(xIdx==xCount){
					if(xNo==7){
						xColumn = "txtZikan1F0";
						xNo = 1;
						xTF = "F";
						xIdx = 0;
					}else{
						xColumn = "txtZikan" + (xNo+1) + "F0";
						xNo = xNo + 1;
						xTF = "F";
						xIdx = 0;
					}
				}else{
					xColumn = "txtZikan" + xNo + "F" + (xIdx+1);
					xNo = xNo;
					xTF = "F";
					xIdx = xIdx + 1;
				}
			}
			if(frmMeisai[xColumn].disabled==false){
				frmMeisai[xColumn].focus();
				xExitFlg = 1;
			}
		}while(xExitFlg==0)
	//[従業員毎]
	}else{
		do{
			if(xTF=="F"){
				xColumn = "txtZikan" + xNo + "T" + xIdx;
				xNo = xNo;
				xTF = "T";
				xIdx = xIdx;
			}else{
				if(xNo==7){
					if(xIdx==xCount){
						xColumn = "txtZikan" + "1F0";
						xNo = 1;
						xTF = "F";
						xIdx = 0;
					}else{
						xColumn = "txtZikan" + "1F" + (xIdx+1);
						xNo = 1;
						xTF = "F";
						xIdx = xIdx + 1;
					}
				}else{
					xColumn = "txtZikan" + (xNo+1) + "F" + xIdx;
					xNo = xNo + 1;
					xTF = "F";
					xIdx = xIdx;
				}
			}
			if(frmMeisai[xColumn].disabled==false){
				frmMeisai[xColumn].focus();
				xExitFlg = 1;
			}
		}while(xExitFlg==0)
	}
}

//データ変更時処理
function afChgData(xIdx,xIdx2)
{
var xColumn;
var xShifutoCnt;	
var xShifuto;
var xFrom;
var xTo;
var xHFrom;
var xHTo;
var xFlg;
var xHFlg;

//2009/04/17:ADD-start by katahira	
var xShifutoCnt_time;

	//画面項目格納用変数
	var xSyukkin;			
	var xTaikin;
	var xSyukkin_old;			
	var xTaikin_old;


	var xTimes;
	var xTimes_old;
	
	xTimes = 0;
	xTimes_old = 0;	
//2009/04/17:ADD-end by katahira
	
	//更新ﾌﾗｸﾞの設定（何かしらの更新があった）
	xColumn = "hidKoushinFlg" + xIdx + xIdx2;
	document.frmMeisai[xColumn].value = 1;
	
	//シフト人数を再設定
	xFrom = "txtZikan" + xIdx + "F" + xIdx2;
	xTo   = "txtZikan" + xIdx + "T" + xIdx2;
	xHFrom = "hidZikan" + xIdx + "F" + xIdx2;
	xHTo   = "hidZikan" + xIdx + "T" + xIdx2;
	xShifuto = "hidShifuto" + (xIdx - 1);
	if(document.frmMeisai[xFrom].value == "" || document.frmMeisai[xTo].value == ""){
		xFlg = 0;
	}else{
		xFlg = 1;
	
//2009/04/17:ADD-start by katahira	
		//出勤時間・退勤時間チェック
		if(afTimeRound(document.frmMeisai[xFrom],15,0)==false){return;}	
		if(afTimeRound(document.frmMeisai[xTo],15,1)==false){return;}	
	
		//出勤時間・退勤時間取得
		xSyukkin = document.frmMeisai[xFrom].value;
		xTaikin = document.frmMeisai[xTo].value;
	
		//変更時間・・・15分=0.25
		xTimes = 0	
		//時間数を加算
		xTimes += afGetTimes(xSyukkin,xTaikin);

		if(xTimes==0){
			xTimes = 24
		}
//2009/04/17:ADD-end by katahira		
	}
	if(document.frmMeisai[xHFrom].value == "" || document.frmMeisai[xHTo].value == ""){
		xHFlg = 0;
	}else{
		xHFlg = 1;
		
//2009/04/17:ADD-start by katahira	
		//出勤時間・退勤時間チェック
//		if(afTimeRound(document.frmMeisai[xHFrom],15,0)==false){return;}		
//		if(afTimeRound(document.frmMeisai[xHTo],15,1)==false){return;}	
	
		//出勤時間・退勤時間取得
		xSyukkin_old = document.frmMeisai[xHFrom].value;
		xTaikin_old = document.frmMeisai[xHTo].value;
	
		//変更時間・・・15分=0.25
		xTimes_old = 0	
		//時間数を加算
		xTimes_old += afGetTimes(xSyukkin_old,xTaikin_old);

		if(xTimes_old==0){
			xTimes_old = 24
		}
//2009/04/17:ADD-end by katahira	
		
		
	}

	if(xFlg!=xHFlg){

		if(xFlg==1){

			xShifutoCnt = lblShifuto[xIdx-1].innerText;
			xShifutoCnt = eval(xShifutoCnt) + 1;
			lblShifuto[xIdx-1].innerText = xShifutoCnt;
			
//2009/04/17:ADD-start by katahira	
			xShifutoCnt_time = lblShifuto_time[xIdx-1].innerText;
			xShifutoCnt_time = eval(xShifutoCnt_time) + eval(xTimes);
			lblShifuto_time[xIdx-1].innerText = xShifutoCnt_time.toFixed(2);
//2009/04/17:ADD-end by katahira	
			
		}else{

			xShifutoCnt = lblShifuto[xIdx-1].innerText;
			xShifutoCnt = eval(xShifutoCnt) - 1;
			lblShifuto[xIdx-1].innerText = xShifutoCnt;
			
//2009/04/17:ADD-start by katahira		
			xShifutoCnt_time = lblShifuto_time[xIdx-1].innerText;
			xShifutoCnt_time = eval(xShifutoCnt_time) + eval(xTimes - xTimes_old);
			lblShifuto_time[xIdx-1].innerText = xShifutoCnt_time.toFixed(2);			
//2009/04/17:ADD-end by katahira
			
		}
		document.frmMeisai[xShifuto].value=xShifutoCnt;


//2009/04/17:ADD-start by katahira			
	//両方入力時数値のみ変更
	}else{	
		xShifutoCnt_time = lblShifuto_time[xIdx-1].innerText;
		xShifutoCnt_time = eval(xShifutoCnt_time) + eval(xTimes - xTimes_old);		
		lblShifuto_time[xIdx-1].innerText = xShifutoCnt_time.toFixed(2);
//2009/04/17:ADD-end by katahira	
		
	}
		document.frmMeisai[xHFrom].value=document.frmMeisai[xFrom].value;
		document.frmMeisai[xHTo].value=document.frmMeisai[xTo].value;
		
		

		
}

//2009/04/17:ADD-start by katahira	
//時間計算
function afGetTimes(xTime_Fr,xTime_To){	
	var xTimes
	var xTimes_4
	var xDate
	
	//system日付取得
	Date_Fr = new Date();
	Date_To = new Date();

	//時間範囲をセット
	Date_Fr.setHours(Number(xTime_Fr.substr(0,2)),Number(xTime_Fr.substr(3,2)),0,0);
	Date_To.setHours(Number(xTime_To.substr(0,2)),Number(xTime_To.substr(3,2)),0,0);
		
	//日跨ぎの場合
	if (Date_Fr > Date_To){
		//前日をｾｯﾄ
		xDate = Date_Fr.getDate();
		xDate -= 1;
		Date_Fr.setDate(xDate);
	}

	//時間差取得
	xTimes = (Date_To - Date_Fr) / (60*60*1000);

	//小数第5位を四捨五入
	xTimes_4 = Math.round(xTimes * 10000) / 10000;
	
	return xTimes_4;
	
}
//2009/04/17:ADD-end by katahira	


//時間丸め
function afTimeRound(xCtl,xRndTime,xRndFlg)
{
var xCnt;
var xMin;
var xHour;
var xFlg;
var xTmpH;
var xTmpM;

	if (xCtl.value.substr(0,1)=="."){
		xCtl.value= "0" + xCtl.value;}

	if (xCtl.value.search(":")!=-1){
		var tmpTime = xCtl.value.split(":");
		xTmpH=tmpTime[0];
		xTmpM=tmpTime[1];}
	else{
		switch (xCtl.value.length){
		case 1:
			xTmpH=xCtl.value;
			xTmpM=0;
			break;
		case 2:
			xTmpH=xCtl.value;
			xTmpM=0;
			break;
		case 3:
			xTmpH=xCtl.value.substr(0,1);
			xTmpM=xCtl.value.substr(1,2);
			break;
		case 4:
			xTmpH=xCtl.value.substr(0,2);
			xTmpM=xCtl.value.substr(2,2);
			break;
		default :
			xTmpH=99;
			xTmpM=99;
		}}

	xFlg=false;
	
	if (xCtl.value==""){return true}
	if (isNaN(xTmpH) || isNaN(xTmpM)){xFlg=true}
	if (Number(xTmpH)<0 || Number(xTmpH)>23){xFlg=true}
	if (Number(xTmpM)<0 || Number(xTmpM)>59){xFlg=true}
	if (xFlg){	
		alert("正しい時間を入力してください")
		xCtl.value="";
		xCtl.focus();
		return false;}
	
	xHour = Number(xTmpH);
	xCnt = 60 / xRndTime;
	
	for (i=0;i<xCnt;i++){
		
		if (xRndFlg==1){
			if (Number(xTmpM)>=i*xRndTime && Number(xTmpM)<(i+1)*xRndTime){							
				xMin = i*xRndTime;
				break;}}
		else{
			xMin=0;
			if (Number(xTmpM)>i*xRndTime && Number(xTmpM)<=(i+1)*xRndTime){
				xMin = (i+1)*xRndTime;
				if (Number(xMin)==60){
					xHour = xHour + 1;
					xMin = 0;
					if (Number(xHour)==24){xHour=0}}
				break;}}
	}
	xHour = "0" + String(xHour);
	xMin = "0" + String(xMin);
	xCtl.value = xHour.substr(xHour.length-2,2) + ":" + xMin.substr(xMin.length-2,2);
	
	return true;
}

//入力ﾁｪｯｸ
function afCheck()
{
var xKensu;
var xColumnF;
var xColumnT;
var xColumnFlg;
var xCol;
var xCol2;

	xKensu = document.frmMeisai.hidDispKensu.value;
	for(xCol=0;xCol<=xKensu;xCol++){
		for(xCol2=0;xCol2<=6;xCol2++){
			xColumnF = "txtZikan" + (xCol2 + 1) + "F" + xCol;
			xColumnT = "txtZikan" + (xCol2 + 1) + "T" + xCol;

//2009/04/17:ADD-start by katahira	
			//入力エラー後更新ボタン押下時にエラーチェックを抜ける不具合対応
			//出勤時間・退勤時間チェック
			if(afTimeRound(document.frmMeisai[xColumnF],15,0)==false){
				document.frmMeisai[xColumnF].focus();
				parent.fraCommand.asDisable(1);			
				return false;
			}	
			if(afTimeRound(document.frmMeisai[xColumnT],15,1)==false){
				document.frmMeisai[xColumnT].focus();
				parent.fraCommand.asDisable(1);			
				return false;
			}	
//2009/04/17:ADD-end by katahira				
			if(document.frmMeisai[xColumnF].value=="" && document.frmMeisai[xColumnT].value!=""){
				alert("退勤時間を入力する場合、出社時間を入力してください")
				document.frmMeisai[xColumnF].focus();
				parent.fraCommand.asDisable(1);
				return false;
			}
			if(document.frmMeisai[xColumnF].value!="" && document.frmMeisai[xColumnT].value==""){
				alert("出社時間を入力する場合、退勤時間を入力してください")
				document.frmMeisai[xColumnT].focus();
				parent.fraCommand.asDisable(1);
				return false;
			}
		}
	}
	for(xCol=0;xCol<=xKensu;xCol++){
		for(xCol2=0;xCol2<=6;xCol2++){
			xColumnF = "txtZikan" + (xCol2 + 1) + "F" + xCol;
			xColumnT = "txtZikan" + (xCol2 + 1) + "T" + xCol;
			xColumnFlg = "hidKoushinFlg" + (xCol2 + 1)  + xCol;
			if(document.frmMeisai[xColumnFlg].value=="1"){
				if((document.frmMeisai[xColumnF].value==document.frmMeisai[xColumnT].value)
					&&(document.frmMeisai[xColumnF].value!="")){
					if(document.frmMeisai[xColumnF].disabled==false){
						if(! confirm("出勤/退勤が同時刻の場合、24時間勤務となります。よろしいですか？")) {
							document.frmMeisai[xColumnF].focus();
							parent.fraCommand.asDisable(1);
							return false;
						}
					}
					xCol = xKensu + 1;
					xCol2 = 7;
				}
			}
		}
	}		
	
	return true;
}

//値クリア
function afClear(xIndex,xDate){
	var xIdx;
	var xJdx;
	var xFlgNm;
	var xCount;
	var xColumnF;
	var xColumnT;
	
	if(confirm(xDate + " のデータをクリアします。よろしいですか？")) {
		document.frmMeisai.hidKensakuHoukou.value=0;
		document.frmMeisai.hidClearNo.value=xIndex;
		document.frmMeisai.hidPhase.value="6";
		afDisFalse();
		document.frmMeisai.submit();
	}
}
//値クリア
function afDisFalse(){
	<% if UBound(agstrTblData,2) < 10 then %>
		xCount = <%=aglngDataCnt%>;
	<% else %>
		xCount = 10;
	<% end if %>
	xCount = <%=UBound(agstrTblData,2)%> + 1;
	for (xIdx=0;xIdx<xCount;xIdx++){
		for (xJdx=1;xJdx<8;xJdx++){
			xColumnF = "txtZikan" + xJdx + "F" + xIdx;
			xColumnT = "txtZikan" + xJdx + "T" + xIdx;
			document.frmMeisai[xColumnF].disabled=false;
			document.frmMeisai[xColumnT].disabled=false;
		}
	}
}

-->
</script>

</body>
</html>

<%
end sub

Sub asKekkaTbl()
'************************************************************************
'*  関数名          : asKekkaTbl
'*  版数            : 001
'*  機能概要        : 検索結果のテーブルHTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*  更新履歴        : 2009/04/17 Ver 9.4.17  合計シフト時間（ｈ）表示  by Katahira
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim xDay
Dim xWeek
Dim xShainKbn
Dim xZikanKei
Dim xChecked()
Dim xNextTab()

Redim xChecked(1)


'2009/04/17:UPD-start 次ページ不具合対応 by katahira
'if Request("hidTabSort")="1" then
'	xChecked(1)="checked"
'else
'	xChecked(0)="checked"
'end if

if Request("hidTabSort")="" then
	xChecked(0)="checked"
else
	if Request("hidTabSort")="1" then
		xChecked(1)="checked"
	else
		xChecked(0)="checked"
	end if
end if
'2009/04/17:UPD-end   次ページ不具合対応 by katahira
			



%>
	<table WIDTH="900px" ALIGN="center" STYLE="margin:0px;padding:0px"><tr height="22px">
		<td WIDTH="100px" ALIGN="right">入力方向切替：</td>
		<td WIDTH="800px" ALIGN="left">
			<input type="radio" name="rdoTabSort" value="0" <%=xChecked(0)%> onclick="hidTabSort.value=0">日毎
			<input type="radio" name="rdoTabSort" value="1" <%=xChecked(1)%> onclick="hidTabSort.value=1">従業員毎
<%
'2009/04/17:UPD-start 次ページに引き継がない不具合対応 by katahira
%>			
			<!--<input type="hidden" name="hidTabSort" value = "0"></td>-->
			<input type="hidden" name="hidTabSort" value = "<%=Request("hidTabSort")%>"></td>			
<%
'2009/04/17:UPD-end   次ページに引き継がない不具合対応 by katahira
%>				

	</tr></table>
	<table WIDTH="900px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr><td>
		<%'ヘッダー部%>
		<table BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td colspan="3"><font color="white">必要合計人数</font></td>
			<!--
			<td rowspan="2">
				<input type="button" value="計算" name="btnReKeisan" style="width:100%" onclick="afKeisanNinzu(2);"></td></tr>
			-->
		<tr height="22px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td colspan="3"><font color="white">合計シフト人数</font></td></tr>
<%
'2009/04/13:ADD-start 合計シフト時間（ｈ）表示 by katahira
%>			
		<tr height="22px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td colspan="3"><font color="white">合計シフト時間（ｈ）</font></td></tr>	
<%
'2009/04/13:ADD-end   合計シフト時間（ｈ）表示 by katahira
%>					
		<tr height="22px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td width="130px"><font color="white">従業員</font></td>
			<td width="20px"><font color="white">区</font></td>
			<td width="50px"><font color="white">労働</font></td></tr></table></div>
		</td>
		<td>
		<table BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px" bgcolor=<% = GE_TABLE_FIELD %> align="center">
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(0))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(1))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(2))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(3))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(4))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(5))%></td>
			<td width="100px"><%=cfSetSpace(agstrNinzuTblData(6))%></td>
		</tr>
		<tr height="22px" bgcolor=<% = GE_TABLE_FIELD %> align="center">
			<%for xIdx = 0 to 6%>
			<td width="100px"><label id="lblShifuto"><%=agstrShifuto(xIdx)%></label></td>
			<input type="hidden" name="hidShifuto<%=xIdx%>" value=<%=agstrShifuto(xIdx)%>>
			<%next%>
		</tr>
<%
'2009/04/13:ADD-start 合計シフト時間（ｈ）表示 by katahira
%>			
		<tr height="22px" bgcolor=<% = GE_TABLE_FIELD %> align="center">
			<%for xIdx = 0 to 6%>
			<td width="100px"><label id="lblShifuto_time"><%=agstrShifuto_time(xIdx)%></label></td>
			<input type="hidden" name="hidShifuto_time<%=xIdx%>" value=<%=agstrShifuto_time(xIdx)%>>
			<%next%>
		</tr>	
<%
'2009/04/13:ADD-end   合計シフト時間（ｈ）表示 by katahira
%>			
		<tr height="22px" bgcolor=<% = GE_TABLE_TITLE %> align="center">
			<%for xIdx = 0 to 6
				xDay = Format(DateAdd("d", xIdx, agstrDate), "mm/dd")
				xWeek = Weekday(Format(DateAdd("d", xIdx, agstrDate), "yyyy/mm/dd"))
				select case xWeek
				case 1
					xWeek = "(日)"
				case 2
					xWeek = "(月)"
				case 3
					xWeek = "(火)"
				case 4
					xWeek = "(水)"
				case 5
					xWeek = "(木)"
				case 6 
					xWeek = "(金)"
				case 7
					xWeek = "(土)"
				end select
			%>
			<td width="100px">
				<a href='javascript:afClear(<%=xIdx+1%>,"<%=xDay%><%=xWeek%>")'>
					<font color="darkorange"><%=xDay%><%=xWeek%></font>
				</a>
			</td>
			<%next%>
		</tr>
		</table>
		</td></tr>
	</table>
	<table WIDTH="900px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<%for xIdx = 0 to UBound(agstrTblData,2) %>
		<tr><td>
		<table BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<%
				'社員区分の名称設定
				select case agstrTblData(3,xIdx)
				case "0"
					xShainKbn = "社"
				case "1"
					xShainKbn = "Ｐ"
				case "2"
					xShainKbn = "Ａ"
				end select
				
				'社員ごと/労働時間計
				xZikanKei = CCur(agstrTblData(5,xIdx)) + CCur(agstrTblData(9,xIdx)) + CCur(agstrTblData(13,xIdx))
				xZikanKei = CCur(xZikanKei) + CCur(agstrTblData(17,xIdx)) + CCur(agstrTblData(21,xIdx))
				xZikanKei = CCur(xZikanKei) + CCur(agstrTblData(25,xIdx)) + CCur(agstrTblData(29,xIdx))
			%>
			<tr height="22px" bgcolor=<% = GE_TABLE_FIELD %>>
				<input type="hidden" name="hidShainCd<%=xIdx%>" value="<%=agstrTblData(1,xIdx)%>">
				<td width="130px"><%=agstrTblData(2,xIdx)%></td>
				<td width="20px" align="center"><%=xShainKbn%></td>
				<td width="50px" align="right"><%=xZikanKei%></td>
				<%if agstrTblData(4,xIdx) = "1" then%>				
					<td width="48px" align="center">
						<input type="text" name="txtZikan1F<%=xIdx%>" value="<%=agstrTblData(6,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg1<%=xIdx%>" value=<%=Request("hidKoushinFlg1" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan1T<%=xIdx%>" value="<%=agstrTblData(7,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan1F<%=xIdx%>" value="<%=agstrTblData(6,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							 onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							 onkeyup="if(window.event.keyCode==13){afChgTab(1,'F',<%=xIdx%>);}"
							 onchange="afChgData(1,<%=xIdx%>);">
						<input type="hidden" name="hidZikan1F<%=xIdx%>" value="<%=agstrTblData(6,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg1<%=xIdx%>" value=<%=Request("hidKoushinFlg1" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan1T<%=xIdx%>" value="<%=agstrTblData(7,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(1,'T',<%=xIdx%>);}"
							onchange="afChgData(1,<%=xIdx%>);">
						<input type="hidden" name="hidZikan1T<%=xIdx%>" value="<%=agstrTblData(7,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(8,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan2F<%=xIdx%>" value="<%=agstrTblData(10,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg2<%=xIdx%>" value=<%=Request("hidKoushinFlg2" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan2T<%=xIdx%>" value="<%=agstrTblData(11,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan2F<%=xIdx%>" value="<%=agstrTblData(10,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(2,'F',<%=xIdx%>);}"
							onchange="afChgData(2,<%=xIdx%>);">
						<input type="hidden" name="hidZikan2F<%=xIdx%>" value="<%=agstrTblData(10,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg2<%=xIdx%>" value=<%=Request("hidKoushinFlg2" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan2T<%=xIdx%>" value="<%=agstrTblData(11,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(2,'T',<%=xIdx%>);}"
							onchange="afChgData(2,<%=xIdx%>);">
						<input type="hidden" name="hidZikan2T<%=xIdx%>" value="<%=agstrTblData(11,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(12,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan3F<%=xIdx%>" value="<%=agstrTblData(14,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg3<%=xIdx%>" value=<%=Request("hidKoushinFlg3" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan3T<%=xIdx%>" value="<%=agstrTblData(15,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan3F<%=xIdx%>" value="<%=agstrTblData(14,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(3,'F',<%=xIdx%>);}"
							onchange="afChgData(3,<%=xIdx%>);">
						<input type="hidden" name="hidZikan3F<%=xIdx%>" value="<%=agstrTblData(14,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg3<%=xIdx%>" value=<%=Request("hidKoushinFlg3" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan3T<%=xIdx%>" value="<%=agstrTblData(15,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(3,'T',<%=xIdx%>);}"
							onchange="afChgData(3,<%=xIdx%>);">
						<input type="hidden" name="hidZikan3T<%=xIdx%>" value="<%=agstrTblData(15,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(16,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan4F<%=xIdx%>" value="<%=agstrTblData(18,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg4<%=xIdx%>" value=<%=Request("hidKoushinFlg4" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan4T<%=xIdx%>" value="<%=agstrTblData(19,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan4F<%=xIdx%>" value="<%=agstrTblData(18,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(4,'F',<%=xIdx%>);}"
							onchange="afChgData(4,<%=xIdx%>);">
						<input type="hidden" name="hidZikan4F<%=xIdx%>" value="<%=agstrTblData(18,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg4<%=xIdx%>" value=<%=Request("hidKoushinFlg4" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan4T<%=xIdx%>" value="<%=agstrTblData(19,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(4,'T',<%=xIdx%>);}"
							onchange="afChgData(4,<%=xIdx%>);">
						<input type="hidden" name="hidZikan4T<%=xIdx%>" value="<%=agstrTblData(19,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(20,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan5F<%=xIdx%>" value="<%=agstrTblData(22,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg5<%=xIdx%>" value=<%=Request("hidKoushinFlg5" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan5T<%=xIdx%>" value="<%=agstrTblData(23,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan5F<%=xIdx%>" value="<%=agstrTblData(22,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(5,'F',<%=xIdx%>);}"
							onchange="afChgData(5,<%=xIdx%>);">
						<input type="hidden" name="hidZikan5F<%=xIdx%>" value="<%=agstrTblData(22,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg5<%=xIdx%>" value=<%=Request("hidKoushinFlg5" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan5T<%=xIdx%>" value="<%=agstrTblData(23,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(5,'T',<%=xIdx%>);}"
							onchange="afChgData(5,<%=xIdx%>);">
						<input type="hidden" name="hidZikan5T<%=xIdx%>" value="<%=agstrTblData(23,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(24,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan6F<%=xIdx%>" value="<%=agstrTblData(26,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg6<%=xIdx%>" value=<%=Request("hidKoushinFlg6" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan6T<%=xIdx%>" value="<%=agstrTblData(27,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan6F<%=xIdx%>" value="<%=agstrTblData(26,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(6,'F',<%=xIdx%>);}"
							onchange="afChgData(6,<%=xIdx%>);">
						<input type="hidden" name="hidZikan6F<%=xIdx%>" value="<%=agstrTblData(26,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg6<%=xIdx%>" value=<%=Request("hidKoushinFlg6" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan6T<%=xIdx%>" value="<%=agstrTblData(27,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(6,'T',<%=xIdx%>);}"
							onchange="afChgData(6,<%=xIdx%>);">
						<input type="hidden" name="hidZikan6T<%=xIdx%>" value="<%=agstrTblData(27,xIdx)%>">
					</td>
				<%end if%>
				<%if agstrTblData(28,xIdx) = "1" then%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan7F<%=xIdx%>" value="<%=agstrTblData(30,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
						<input type="hidden" name="hidKoushinFlg7<%=xIdx%>" value=<%=Request("hidKoushinFlg7" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan7T<%=xIdx%>" value="<%=agstrTblData(31,xIdx)%>" disabled
							style="width:45px;height:20px;background-color:#D3D3D3" maxlength=5>
					</td>
				<%else%>
					<td width="48px" align="center">
						<input type="text" name="txtZikan7F<%=xIdx%>" value="<%=agstrTblData(30,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRIAGE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(7,'F',<%=xIdx%>);}"
							onchange="afChgData(7,<%=xIdx%>);">
						<input type="hidden" name="hidZikan7F<%=xIdx%>" value="<%=agstrTblData(30,xIdx)%>">
						<input type="hidden" name="hidKoushinFlg7<%=xIdx%>" value=<%=Request("hidKoushinFlg7" & xIdx)%>>
					</td>
					<td width="48px" align="center">
						<input type="text" name="txtZikan7T<%=xIdx%>" value="<%=agstrTblData(31,xIdx)%>"
							style="width:45px;height:20px" maxlength=5 align="left"
							onblur="afTimeRound(this,15,<%=KIRISUTE%>);"
							onkeyup="if(window.event.keyCode==13){afChgTab(7,'T',<%=xIdx%>);}"
							onchange="afChgData(7,<%=xIdx%>);">
						<input type="hidden" name="hidZikan7T<%=xIdx%>" value="<%=agstrTblData(31,xIdx)%>">
					</td>
				<%end if%>
			</tr>
		</table>
		</td></tr>
		<%next%>
	</table>
	<input type="hidden" name="hidSessionid" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSysDate" value="<%=agstrSystemDate%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
	<input type="hidden" name="selBusyo" value="<%=request("selBusyo")%>">
	<input type="hidden" name="txtSyainCd" value="<%=request("txtSyainCd")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	<input type="hidden" name="selKensu" value="<%=request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%= agintKensakuHoukou%>">
	<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
	<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
	<input type="hidden" name="hidDispKensu" value="<%=UBound(agstrTblData,2)%>">
	<input type="hidden" name="hidPageIdx" value=0>
	<input type="hidden" name="hidClearNo" value=0>
	</form>
	</center>
	<%
end sub

Sub asEditHTML_hidden()
'************************************************************************
'*  関数名          : asEditHTML_hidden
'*  版数            : 001
'*  機能概要        : hiddenHTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
%>
<body>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidSessionid" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSysDate" value="<%=agstrSystemDate%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
	<input type="hidden" name="selBusyo" value="<%=request("selBusyo")%>">
	<input type="hidden" name="txtSyainCd" value="<%=request("txtSyainCd")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	<input type="hidden" name="selKensu" value="<%=request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%= agintKensakuHoukou%>">
	<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
	<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
	</form>
</body>
</html>

<%
end sub
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 結果情報
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/12/04 Rev 7.12.3 新規作成  by Iiduka
'************************************************************************
%>
<script language="JavaScript">
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:   //表示データ作成OK(他店舗・他部署エラー等含む)
			document.frmMeisai.hidPhase.value="2";
			break;
		case 200:   //更新OK
			document.frmMeisai.hidPhase.value="4";
			break;
		case 300:   //勤怠基本マスタがない
			document.frmMeisai.hidPhase.value="5";
			break;
		case 999:	//データベースエラー
			document.frmMeisai.hidPhase.value="9";
	}
		document.frmMeisai.submit();
	
}
</script>
<%
Sub asDispHTML(apintErrorCd)
'************************************************************************
'*  関数名          : asDispHTML
'*  版数            : 001
'*  機能概要        : エラー表示時のHTML文作成
'*  引数　　　      : apintErrorCd :エラーの種類
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
	Dim apstrMsg			'メッセージ
	
	'エラー分別
	select case apintErrorCd
	case 1
		if aglngSyainCd <> "" then
			apstrMsg = "従業員『" & agstrSyainNm & "』さんは配置できません"
		else
			apstrMsg = "配置できる従業員が存在しません<br>申請入力後、再度配置してください"
		end if
	case 2
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 3
		apstrMsg = "従業員コード『" & aglngSyainCd & "』の従業員は存在しません"
	case 4
		apstrMsg = "更新が終了しました"
	case 6
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に他店舗へのシフトが設定されています"
	case 7
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に他部署へのシフトが設定されています"
	case 8
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に複数の時間帯に対してシフトが設定されています"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
<body onload="afDispSyainNm();parent.fraCommand.location.href='command.asp';">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
<script language="JavaScript">
<!--
//検索部の社員名を表示
function afDispSyainNm()
{
	parent.fraSearch.idSyainNm.innerText = "<%=agstrSyainNm%>";
}
//-->
</script>
</body>
</html>
<%
end sub

%>
