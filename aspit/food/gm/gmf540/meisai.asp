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
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 001 版数を001とする  by 山村
'*  　　　　	  : 2003/07/28 Rev 3.7.28	勤怠予定出力区分追加  by 藤田
'*  　　　　	  : 2004/07/02 Rev 4.7.2	業態別基本マスタ対応  by 藤田
'*  　　　　	  : 2009/10/09 Rev 9.10.9	入力制御対応		by Seike
'*  　　　　	  : 2009/10/26 Rev 9.10.26	【入力可能時刻】	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
<%
	call csFuncIsBlank
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
%>
//開始時間終了時間制御 by Shido 2001/08/24
function LockTime(jpKbn){
	if (jpKbn==0){
		frmMeisai.selKaishimin.disabled = true;
		frmMeisai.selSyuryomin.disabled = true;
	}else{
		frmMeisai.selKaishimin.disabled = false;
		frmMeisai.selSyuryomin.disabled = false;}
}

//■Rev9.10.26■
//入力制御日数のコントロール by seike
function ControlSeigyoDate(Kbn){
	if (Kbn==0){
		//念の為制御日付を0にする
		//日数
		frmMeisai.selSeigyoDate.selectedIndex = 0;
		frmMeisai.selSeigyoDate.value=0;
		//時間
		frmMeisai.selSeigyoHour.selectedIndex = 0;
		frmMeisai.selSeigyoHour.value='00';
		//分
		frmMeisai.selSeigyoMin.selectedIndex = 0;
		frmMeisai.selSeigyoMin.value='00';
		//制御無し用の表示
		//入力制御日数
		document.getElementById('divNOSeigyoDate').style.display = 'inline';
		document.getElementById('divSeigyoDate').style.display = 'none';
		//入力可能時刻
		document.getElementById('divNOSeigyoTime').style.display = 'inline';
		document.getElementById('divSeigyoTime').style.display = 'none';
	}else{
		//制御有用の表示
		frmMeisai.selSeigyoDate.style.display = 'inline';
		//入力制御日数
		document.getElementById('divNOSeigyoDate').style.display = 'none';
		document.getElementById('divSeigyoDate').style.display = 'inline';
		//入力可能時刻
		document.getElementById('divNOSeigyoTime').style.display = 'none';
		document.getElementById('divSeigyoTime').style.display = 'inline';
		}
}
//■by Seike■
<% if Request("hidPhase")<>"1" then	%>
//出力順セット
function afSetJuni(apintId)
{
var i
var apFlg
var apValue
	if (frmMeisai.txtJikanRank[apintId].value>24 || frmMeisai.txtJikanRank[apintId].value<1){return false}
	for (i=0;i<=23;i++){
		if (i!=apintId){
			if (frmMeisai.txtJikanRank[i].value!=""){
				apFlg=true;}
		}
	}
	if (apFlg!=true){
		for (i=0;i<=23;i++){
			apValue=Number(frmMeisai.txtJikanRank[apintId].value)-(apintId-i);
			if (apValue<1){
				apValue=apValue+24;}
			if (apValue>24){
				apValue=apValue-24;}
			frmMeisai.txtJikanRank[i].value=apValue;
		}
	}
}
//abcﾗﾝｸﾁｪｯｸ
function afChkABC()
{
	if (csFuncIsBlank(frmMeisai.txtARank,"Ａランク")==false){return false};		//ブランクチェック
	if (csFuncToHankaku(frmMeisai.txtARank)==false){return false};				//全角⇒半角
	if (csFuncIsNumeric(frmMeisai.txtARank)==false){return false};				//数値チェック
	if (frmMeisai.txtARank.value>98 || frmMeisai.txtARank.value<0){
		alert("1～98までの数値を入力してください");
		frmMeisai.txtARank.focus();
		return false;}
	if (csFuncChkLength(frmMeisai.txtARank,2)==false){return false};			//桁数チェック

	if (csFuncIsBlank(frmMeisai.txtBRank,"Ｂランク")==false){return false};		//ブランクチェック
	if (csFuncToHankaku(frmMeisai.txtBRank)==false){return false};				//全角⇒半角
	if (csFuncIsNumeric(frmMeisai.txtBRank)==false){return false};				//数値チェック
	if (frmMeisai.txtBRank.value>99 || frmMeisai.txtBRank.value<0){
		alert("1～99までの数値を入力してください");
		frmMeisai.txtBRank.focus();
		return false;}
	if (csFuncChkLength(frmMeisai.txtBRank,2)==false){return false};			//桁数チェック
	
	if (Number(frmMeisai.txtBRank.value)<=Number(frmMeisai.txtARank.value)){	//大小チェック
		alert("Ａランクより大きい数値を入力してください");
		frmMeisai.txtBRank.focus();
		return false;}
		
	return true;
}

//ABCﾗﾝｸ開始率セット
function afChgRank()
{
	var i;
	var Aflg=true;
	var Bflg=true;
	for (i=0; i<frmMeisai.txtARank.value.length; i++){
		if ("0123456789".indexOf(frmMeisai.txtARank.value.charAt(i),0) < 0){
			idBRank.innerText = " %";Aflg=false;}
	}
	for (i=0; i<frmMeisai.txtBRank.value.length; i++){
		if ("0123456789".indexOf(frmMeisai.txtBRank.value.charAt(i),0) < 0){
			idCRank.innerText = " %";Bflg=false;}
	}
	if (Aflg == true){
	idBRank.innerText=Number(frmMeisai.txtARank.value)+0.1+" %";}
	if (Bflg == true){
	idCRank.innerText=Number(frmMeisai.txtBRank.value)+0.1+" %";}
}
//時間帯ﾁｪｯｸ
function afChkJikantai()
{
var i
var j
var apFlg
var apTime
var apTimeSpan
var apSMin
var apEMin

apTimeArry = new Array

	for (i=0;i<=23;i++){
		apTimeArry[i]=0;}
	if (afChkABC()==false){return false};		//ABCﾗﾝｸﾁｪｯｸ
	for (i=0;i<=9;i++){
		csFuncChkSQL(frmMeisai.txtTimeNm[i]);		//シングルクォーテーション削除
		if (csFuncChkLength(frmMeisai.txtTimeNm[i],20)==false){return false};		//桁数チェック
		if (frmMeisai.txtTimeNm[i].value==""){
			apFlg=true;}
		else{
			//時間帯重複チェック
			apSMin = 0;
			apEMin = 0;
			if (frmMeisai.selSTimeMin[i].value == '30'){apSMin = 0.5;}
			if (frmMeisai.selETimeMin[i].value == '30'){apEMin = 0.5;}
			apTime = (Number(frmMeisai.selSTime[i].value) + apSMin) * 2
			if (Number(frmMeisai.selSTime[i].value) + apSMin>=Number(frmMeisai.selETime[i].value) + apEMin){
				apTimeSpan=48+((Number(frmMeisai.selETime[i].value) + apEMin) * 2 -(Number(frmMeisai.selSTime[i].value) + apSMin) * 2);}
			else{
				apTimeSpan=(Number(frmMeisai.selETime[i].value) + apEMin) * 2 - (Number(frmMeisai.selSTime[i].value) + apSMin) * 2;}
			for (j=0;j<=apTimeSpan-1;j++){
				if (apTimeArry[apTime]==1){
					alert("時間帯が重複しないように入力してください");
					frmMeisai.selSTime[i].focus();
					return false;}
				else{
					apTimeArry[apTime]=1;
					apTime++;
					if (apTime>47){apTime=apTime-48;}
				}
			}
		}
	}

	if (apFlg){
		if (confirm("時間帯名称の未入力行は削除されます、更新してもよろしいですか？")==false){
			return false;}
		else{
			return true;}
	}else{
		if (confirm("更新します、よろしいですか？")==false){
			return false;
		}else{
			return true;}
	}
}
<% end if	%>
//-->
</script>
<%	
	Dim agintIdx			'ｶｳﾝﾀ
	Dim agintIdx2			'ｶｳﾝﾀ
	'変数宣言
	Dim agintARank			'Aランク最大率
	Dim agintBRank			'Bランク最大率
	Dim agintTimeKbn		'出力時間区分(0:精算時間,1:ｵｰﾀﾞｰ時間)
	Dim agintBunsekiKbn		'分析時間単位(0:時間単位,1:時分単位)
	Dim agstrUriKihonM()	'売上基本マスタ取得配列(2次元)
	Dim agintUriCnt			'売上基本マスタ検索結果件数
	Dim agstrJikanM()		'時間帯マスタ取得配列(2次元)
	Dim agintJikanCnt		'時間帯マスタ検索結果件数
	Dim agintKaishihour		'開始時間
	Dim agintKaishimin		'開始分
	Dim agintSyuryohour		'終了時間
	Dim agintSyuryomin		'終了分
	Dim	aglngKigyoCd		'企業CD
	Dim agintPhase			'フェーズ
	Dim	aglngGyotaiCd		'業態CD
	
	Dim agintHasu			'端数値引区分  2001/11/08追加 宮城
	
	Dim agintMenuUpKbn		'ﾒﾆｭｰ更新区分
	Dim agintDefDay			'初期日付
	Dim agintTenDefDay		'店舗初期日付
	Dim agintKintaiYotei	'勤怠予定出力区分
	
	'■Rev9.10.9 by Seike■
	Dim agintSeigyokbn		'入力制御区分
	Dim agintSeigyoDate		'入力制御日数
	'■End by Seike■
	'■Rev9.10.26	add-sta■
	Dim agintSeigyoHour		'入力可能時
	Dim agintSeigyoMin		'入力可能分
	'■by Seike		add-end■
	call Main
%>

<%
'ﾒｲﾝ処理
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("Wk_ComCD")	'企業CD
	agintPhase = Request("hidPhase")	'フェーズ
	aglngGyotaiCd = Request("hidGyotaiCd")	'業態CD
	
	select case cint(agintPhase)
	case 1
	'更新時
		call asUpdate
	case 9
		call asDelete
	case else
	'明細表示時
		call asGetData		'ﾃﾞｰﾀ取得
	end select

end sub
%>

<%
Sub asDelete
'************************************************************************
'*  関数名　　: asDelete
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xCnt

	On error Resume Next

	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "asDelete(Meisai.asp):データベース接続エラー " &  err.Description, "Error","GMF540")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	xSql = "DELETE FROM M_時間帯業態 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
	'M_時間帯業態削除
	objConn.EXECUTE xSql
	
	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asDelete(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","GMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if

	xSql = "DELETE FROM M_売上業態基本 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
	'M_売上業態基本削除
	objConn.EXECUTE xSql,xCnt

	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asDelete(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","GMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.CommitTrans
	
	call asDisplayMsg(9)

	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
Sub asUpdate
'************************************************************************
'*  関数名　　: asUpdate
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/11/08 Ver 002? 端数値引区分追加 by 宮城
'************************************************************************
Dim apintJikanJun(47)	'時間出力順位
Dim apstrJikanNm		'時間帯名称
Dim apintSTime			'開始時間
Dim apintETime			'終了時間
Dim apintSTimeMin		'開始分
Dim apintETimeMin		'終了分
Dim apstrTemp			'検索結果格納変数
Dim apintRecCnt			'実行件数
Dim apblnResultFlg		'検索結果
Dim i
Dim j
Dim Cnt
Dim CntEnd
Dim apintHasuKbn		'端数値引区分

	agintARank = Request("txtARank")
	agintBRank = Request("txtBRank")
	agintTimeKbn = Request("selTimeKbn")
	agintBunsekiKbn = Request("selBunsekiKbn")
	'apintJikanJun = Split(Request("txtJikanRank"),",")   by Shido
	apstrJikanNm = Split(Request("txtTimeNm"),",")
	apintSTime = Split(Request("selSTime"),",")
	apintETime = Split(Request("selETime"),",")
	apintSTimeMin = Split(Request("selSTimeMin"),",")
	apintETimeMin = Split(Request("selETimeMin"),",")
	
	apintHasuKbn = Request("selHasuKbn")		' by miyagi
	
	'Begin-------------------------------------------- Begin by Shido	
	'初期化
	j = 0
	for i=0 to 47
		apintJikanJun(i) = 0
	next
	if agintBunsekiKbn = "1" then
	'分指定あり
		'開始時間終了時間設定
		Cnt = cint(Request("selKaishihour")) * 2
		if Request("selKaishimin") = "30" then
			Cnt = Cnt + 1
		end if
		CntEnd = cint(Request("selSyuryohour")) * 2
		if Request("selSyuryomin") = "30" then
			CntEnd = CntEnd + 1
		end if
		if Cnt = CntEnd then
		'24時間営業
			for i=Cnt to 47
				j = j + 1
				apintJikanJun(i) = j
			next
			for i=0 to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt < CntEnd then
		'日を跨がない営業
			for i=Cnt to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt > CntEnd then
		'日を跨ぐ営業
			for i=Cnt to 47
				j = j + 1
				apintJikanJun(i) = j
			next
			for i=0 to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
	else
	'時間指定のみ
		'開始時間終了時間設定
		Cnt = cint(Request("selKaishihour")) * 2
		CntEnd = cint(Request("selSyuryohour")) * 2
		if Cnt = CntEnd then
		'24時間営業
			for i=Cnt to 47 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
			if apintJikanJun(47) = 0 then
				for i=0 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			else
				for i=1 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			end if
		end if
		if Cnt < CntEnd then
		'日を跨がない営業
			for i=Cnt to CntEnd - 1 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt > CntEnd then
		'日を跨ぐ営業
			for i=Cnt to 47 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
			if apintJikanJun(47) = 0 then
				for i=0 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			else
				for i=1 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			end if
		end if
	end if
	'End---------------------------------------------- End by Shido
	
	if aglngGyotaiCd="" then
		'M_売上基本存在チェック
		xStr ="SELECT 企業CD FROM M_売上基本 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
		apblnResultFlg = cfGetSearchData(xStr,apstrTemp,true) 
		select case apblnResultFlg
		case SQL_SUCCESS
			xStr = "UPDATE M_売上基本 SET " & _
			       " ABCﾗﾝｸ_A = " & agintARank & _
			       ",ABCﾗﾝｸ_B = " & agintBRank & _
			       ",出力時間区分 = " & agintTimeKbn & _
			       ",分析時間単位 = " & agintBunsekiKbn & _
			       ",出力順0 = " & apintJikanJun(0) & ",出力順1 = " & apintJikanJun(1) & _
			       ",出力順2 = " & apintJikanJun(2) & ",出力順3 = " & apintJikanJun(3) & _
			       ",出力順4 = " & apintJikanJun(4) & ",出力順5 = " & apintJikanJun(5) & _
			       ",出力順6 = " & apintJikanJun(6) & ",出力順7 = " & apintJikanJun(7) & _
			       ",出力順8 = " & apintJikanJun(8) & ",出力順9 = " & apintJikanJun(9) & _
			       ",出力順10 = " & apintJikanJun(10) & ",出力順11 = " & apintJikanJun(11) & _
			       ",出力順12 = " & apintJikanJun(12) & ",出力順13 = " & apintJikanJun(13) & _
			       ",出力順14 = " & apintJikanJun(14) & ",出力順15 = " & apintJikanJun(15) & _
			       ",出力順16 = " & apintJikanJun(16) & ",出力順17 = " & apintJikanJun(17) & _
			       ",出力順18 = " & apintJikanJun(18) & ",出力順19 = " & apintJikanJun(19) & _
			       ",出力順20 = " & apintJikanJun(20) & ",出力順21 = " & apintJikanJun(21) & _
			       ",出力順22 = " & apintJikanJun(22) & ",出力順23 = " & apintJikanJun(23)
			for i=24 to 47
				xStr = xStr & ",出力順" & i & " = " & apintJikanJun(i) 
			next
			xStr = xStr & ",端数値引区分 = " & apintHasuKbn & ",ﾕｰｻﾞID = '" & Session("LogonID") & "',更新日付 = '" & cfSetDatetime() & "'" & _
			       " WHERE 企業CD = " & aglngKigyoCd 
		case SQL_DATA_NONE,SQL_DATA_DEL

			xStr = "INSERT INTO M_売上基本 (" & _
				   " 企業CD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,出力時間区分" & _
			       ",出力順0,出力順1,出力順2,出力順3,出力順4,出力順5 " & _
			       ",出力順6,出力順7,出力順8,出力順9,出力順10,出力順11 " & _
			       ",出力順12,出力順13,出力順14,出力順15,出力順16,出力順17 " & _
			       ",出力順18,出力順19,出力順20,出力順21,出力順22,出力順23 " 
			for i=24 to 47
				xStr = xStr & ",出力順" & i 
			next 
			xStr = xStr & ",端数値引区分,ﾕｰｻﾞID,更新日付,分析時間単位) VALUES (" & _
			       aglngKigyoCd & "," & agintARank & "," & agintBRank & "," & agintTimeKbn & _
			       "," & apintJikanJun(0) & "," & apintJikanJun(1) & "," & apintJikanJun(2) & _
			       "," & apintJikanJun(3) & "," & apintJikanJun(4) & "," & apintJikanJun(5) & _
			       "," & apintJikanJun(6) & "," & apintJikanJun(7) & "," & apintJikanJun(8) & _
			       "," & apintJikanJun(9) & "," & apintJikanJun(10) & "," & apintJikanJun(11) & _
			       "," & apintJikanJun(12) & "," & apintJikanJun(13) &"," & apintJikanJun(14) & _
			       "," & apintJikanJun(15) & "," & apintJikanJun(16) & "," & apintJikanJun(17) & _
			       "," & apintJikanJun(18) & "," & apintJikanJun(19) & "," & apintJikanJun(20) & _
			       "," & apintJikanJun(21) & "," & apintJikanJun(22) & "," & apintJikanJun(23) 
			for i=24 to 47
				xStr = xStr & "," & apintJikanJun(i) 
			next    
			xStr = xStr & "," & apintHasuKbn & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "'," & agintBunsekiKbn & ")" 		 

		case SQL_NG
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
			call asDisplayMsg(99)
			exit sub
		end select
	else
		'M_売上業態基本存在チェック
		xStr ="SELECT 企業CD FROM M_売上業態基本 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
		xStr = xStr & "AND 業態CD = " & aglngGyotaiCd 
		apblnResultFlg = cfGetSearchData(xStr,apstrTemp,true) 
		select case apblnResultFlg
		case SQL_SUCCESS
			xStr = "UPDATE M_売上業態基本 SET " & _
			       " ABCﾗﾝｸ_A = " & agintARank & _
			       ",ABCﾗﾝｸ_B = " & agintBRank & _ 
			       ",出力時間区分 = " & agintTimeKbn & _
			       ",分析時間単位 = " & agintBunsekiKbn
			for i=0 to 47
				xStr = xStr & ",出力順" & i & " = " & apintJikanJun(i) 
			next
			xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "',更新日付 = '" & cfSetDatetime() & "'" & _
			       " WHERE 企業CD = " & aglngKigyoCd & _
			       " AND 業態CD= " & aglngGyotaiCd
		case SQL_DATA_NONE,SQL_DATA_DEL

			xStr = "INSERT INTO M_売上業態基本 (" & _
				   " 企業CD,業態CD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,出力時間区分,分析時間単位" 
			for i=0 to 47
				xStr = xStr & ",出力順" & i 
			next 
			xStr = xStr & ",ﾕｰｻﾞID,更新日付) VALUES (" & _
			       aglngKigyoCd & "," & aglngGyotaiCd & "," & agintARank & "," & agintBRank & _
			       "," & agintTimeKbn & "," & agintBunsekiKbn
			for i=0 to 47
				xStr = xStr & "," & apintJikanJun(i) 
			next    
			xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')" 		 

		case SQL_NG
			call asDisplayMsg(99)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
			exit sub
		end select
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asDelete(Meisai.asp):データベース接続エラー " &  err.Description, "Error","GMF540")
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	'M_売上基本更新・追加	
'	Response.Write xstr
'	Response.End
	objConn.EXECUTE xStr,apintRecCnt

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	if aglngGyotaiCd="" then
		xStr = "DELETE FROM M_時間帯 WHERE 企業CD = " & aglngKigyoCd
		'M_時間帯削除(一旦全削除)
		objConn.EXECUTE xStr,apintRecCnt	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		agintIdx2=1
		for agintIdx=0 to 9
			if trim(apstrJikanNm(agintIdx))<>"" then
				xStr = "INSERT INTO M_時間帯(企業CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
					   "VALUES (" & aglngKigyoCd & "," & agintIdx2 & "," & cint(apintSTime(agintIdx)) & _
					   "," & cint(apintETime(agintIdx)) & ",'" & trim(apstrJikanNm(agintIdx)) & _
					   "','" & Session("LogonID") & "','" & cfSetDatetime() & _
					   "'," & cint(apintSTimeMin(agintIdx)) & "," & cint(apintETimeMin(agintIdx)) & ")"
				objConn.EXECUTE xStr,apintRecCnt
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
					call asDisplayMsg(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					'データベース接続解除
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
				agintIdx2 = agintIdx2 + 1
			end if
		next
	
		if afDataTouroku_Syusei = false then
			exit sub
		end if
	else
		xStr = "DELETE FROM M_時間帯業態 WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
		'M_時間帯削除(一旦全削除)
		objConn.EXECUTE xStr,apintRecCnt	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		agintIdx2=1
		for agintIdx=0 to 9
			if trim(apstrJikanNm(agintIdx))<>"" then
				xStr = "INSERT INTO M_時間帯業態 (企業CD,業態CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
					   "VALUES (" & aglngKigyoCd & "," & aglngGyotaiCd & "," & agintIdx2 & "," & cint(apintSTime(agintIdx)) & _
					   "," & cint(apintETime(agintIdx)) & ",'" & trim(apstrJikanNm(agintIdx)) & _
					   "','" & Session("LogonID") & "','" & cfSetDatetime() & _
					   "'," & cint(apintSTimeMin(agintIdx)) & "," & cint(apintETimeMin(agintIdx)) & ")"
				objConn.EXECUTE xStr,apintRecCnt
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
					call asDisplayMsg(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					'データベース接続解除
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
				agintIdx2 = agintIdx2 + 1
			end if
		next
		call asDisplayMsg(1)
	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
		
end sub
%>
<%
function afDataTouroku_Syusei
'************************************************************************
'*  関数名　　: function afDataTouroku_Syusei() 
'*  版数　　　: 001
'*  機能概要　: データ更新(企業修正)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする  by 宮城
'*  　　　　　: 2009/10/09 Rev 9.10.09 入力制御対応   by Seike
'*  　　　　　: 2009/10/26 Rev 9.10.26 項目【入力可能時刻】追加  by Seike
'************************************************************************
    Dim apintRecCont

    afDataTouroku_Syusei = false
    
on error resume next
	
	xStr = "SELECT 企業CD FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
'■Rev9.10.9 by Seike■
	if objRS.EOF then
		'入力制御区分、入力制御日数追加
		'xStr = "insert into M_企業修正 (企業CD,ﾒﾆｭｰ設定区分) values(" & aglngKigyoCd & "," & cint(request("rdoMenuUpKbn")) & ")"	
		'xStr = "insert into M_企業修正 (企業CD,ﾒﾆｭｰ設定区分,売上初期日付,店舗売上初期日付,勤怠予定出力区分,入力制御区分,入力制御日数) values(" & aglngKigyoCd & "," & cint(request("rdoMenuUpKbn")) & "," & cint(request("selDefDay")) & "," & cint(request("selTenDefDay")) & "," & cint(request("selKintaiYotei")) & "," & cint(request("rdoSeigyoKbn")) & "," & cint(request("selSeigyoDate")) & ")"	
		xStr = "insert into M_企業修正 (企業CD,ﾒﾆｭｰ設定区分,売上初期日付,店舗売上初期日付,勤怠予定出力区分,入力制御区分,入力制御日数,入力可能時刻) values(" & aglngKigyoCd & "," & cint(request("rdoMenuUpKbn")) & "," & cint(request("selDefDay")) & "," & cint(request("selTenDefDay")) & "," & cint(request("selKintaiYotei")) & "," & cint(request("rdoSeigyoKbn")) & "," & cint(request("selSeigyoDate")) & ",'" & request("selSeigyoHour") & ":" & request("selSeigyoMin") & "')"	
	else
		'xStr = "update M_企業修正 set ﾒﾆｭｰ設定区分 = " & cint(request("rdoMenuUpKbn")) & " where 企業CD = " & aglngKigyoCd
		'xStr = "update M_企業修正 set ﾒﾆｭｰ設定区分 = " & cint(request("rdoMenuUpKbn")) & ",売上初期日付 = " & cint(request("selDefDay")) & ",店舗売上初期日付 = " & cint(request("selTenDefDay")) & ",勤怠予定出力区分 = " & cint(request("selKintaiYotei")) & ",入力制御区分 = " & cint(request("rdoSeigyoKbn")) & ",入力制御日数 = " & cint(request("selSeigyoDate")) & " where 企業CD = " & aglngKigyoCd
		xStr = "update M_企業修正 set ﾒﾆｭｰ設定区分 = " & cint(request("rdoMenuUpKbn")) & ",売上初期日付 = " & cint(request("selDefDay")) & ",店舗売上初期日付 = " & cint(request("selTenDefDay")) & ",勤怠予定出力区分 = " & cint(request("selKintaiYotei")) & ",入力制御区分 = " & cint(request("rdoSeigyoKbn")) & ",入力制御日数 = " & cint(request("selSeigyoDate")) & ",入力可能時刻 = '" & request("selSeigyoHour") & ":" & request("selSeigyoMin") & "' where 企業CD = " & aglngKigyoCd
	end if
	objConn.EXECUTE xStr,apintRecCont
'■End by Seike■
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "afDataTouroku_Syusei(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(1)
	end if
	
	afDataTouroku_Syusei = true
	
end function

function afDataGet_Syusei()
'************************************************************************
'*  関数名　　: afDataGet_Syusei() 
'*  版数　　　: 001
'*  機能概要　: 企業修正データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする	by 宮城
'*  　　　　　: 2009/10/09 Rev 9.10.09 入力制御対応		by Seike
'************************************************************************
    Dim xTemp()

    afDataGet_Syusei = false

    xStr = "SELECT ﾒﾆｭｰ設定区分,売上初期日付,店舗売上初期日付,勤怠予定出力区分,入力制御区分,入力制御日数,入力可能時刻 FROM M_企業修正 WHERE 企業CD=" & aglngKigyoCd
    
	Select Case cfMkArraySearchData(xStr,agintUriCnt,xTemp,True)
	case SQL_DATA_NONE
		agintMenuUpKbn = 0
		agintDefDay = 0
		agintTenDefDay = 0
		agintKintaiYotei = 0
		'■Rev9.10.26	add-sta■
		agintSeigyokbn = 0
		agintSeigyoDate = 0
		agintSeigyoHour = 0
		agintSeigyoMin = 0
		'■By Seike		add-end■
		afDataGet_Syusei = true
		exit function
	case SQL_NG
	'エラー
	    call asDisplayMsg(99)
		Call csOutputLogTxt(Err.Number, "afDataGet_Syusei(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
	    exit function
	end select
	
	agintMenuUpKbn = xTemp(0,0)
	if xTemp(1,0)="" or isnull(xTemp(1,0)) then
		agintDefDay = 0
	else
		agintDefDay = xTemp(1,0)
	end if
	if xTemp(2,0)="" or isnull(xTemp(2,0)) then
		agintTenDefDay = 0
	else
		agintTenDefDay = xTemp(2,0)
	end if
	if xTemp(3,0)="" or isnull(xTemp(3,0)) then
		agintKintaiYotei = 0
	else
		agintKintaiYotei = xTemp(3,0)
	end if
	
	'■Rev9.10.9 by Seike■
	'■入力制御区分■
	if xTemp(4,0)="" or isnull(xTemp(4,0)) then
		agintSeigyokbn = 0
	else
		agintSeigyokbn = xTemp(4,0)
	end if
	'■入力制御日数■
	if xTemp(5,0)="" or isnull(xTemp(5,0)) then
		agintSeigyoDate = 0
	else
		agintSeigyoDate = xTemp(5,0)
	end if
	'■End by Seike■
	'■Rev9.10.9	add-sta■
	'■入力可能時刻■
	if xTemp(6,0)="" or isnull(xTemp(6,0)) then
		agintSeigyoHour = 0
		agintSeigyoMin = 0
	else
		agintSeigyoHour = left(xTemp(6,0),2)
		agintSeigyoMin = right(xTemp(6,0),2)
	end if
	'■by Seike		add-end■	
    afDataGet_Syusei = true

end function
%>
<%
Sub asGetData
'************************************************************************
'*  関数名　　: asGetData
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apblnResultFlg
Dim i
Dim xIdx
Dim apintSyuryoNo(1)

on error resume next

	'M_売上基本
	'SQL文
	xStr = "SELECT "
	For xIdx = 0 To 47
		xStr = xStr & "IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & "),"
	Next
	xStr = xStr & " IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A)"
	xStr = xStr & ",IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B)"
	xStr = xStr & ",IsNull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分)"
	xStr = xStr & ",IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位)"
	xStr = xStr & ",端数値引区分,M_売上業態基本.企業CD " 
	xStr = xStr & " FROM M_売上基本 "
	xStr = xStr & " LEFT JOIN M_売上業態基本"
	xStr = xStr & " ON M_売上基本.企業CD=M_売上業態基本.企業CD"
	if aglngGyotaiCd="" then
		xStr =xStr & " AND M_売上業態基本.業態CD = 0" 
	else
		xStr =xStr & " AND M_売上業態基本.業態CD = " & aglngGyotaiCd 
	end if	
	xStr = xStr & " WHERE M_売上基本.企業CD = " & aglngKigyoCd 

	'検索データの取得
	apblnResultFlg = cfMkArraySearchData(xStr,agintUriCnt,agstrUriKihonM,True)
	select case apblnResultFlg
	case SQL_SUCCESS
		agintARank=agstrUriKihonM(48,0)
		agintBRank=agstrUriKihonM(49,0)
		agintTimeKbn=agstrUriKihonM(50,0)
		agintBunsekiKbn = agstrUriKihonM(51,0)
		agintHasu = agstrUriKihonM(52,0)		'2001/11/08 miyagi
		'開始時間終了時間設定
		for i=0 to 47
			if agstrUriKihonM(i,0) = "1" then
			'開始時間
				select case i
				case 0
					agintKaishihour = 0
					agintKaishimin = 0
				case 1
					agintKaishihour = 0
					agintKaishimin = 30
				case else
					agintKaishihour = i \ 2
					if cint(i) mod 2 <> 0 then
						agintKaishimin = 30
					else
						agintKaishimin = 0
					end if
				end select
			end if
			if i = 0 then
			'終了時間取得
				apintSyuryoNo(0) = 0
				apintSyuryoNo(1) = agstrUriKihonM(0,0)
			else
				if cint(apintSyuryoNo(1)) < cint(agstrUriKihonM(i,0)) then
				'終了時間取得
					apintSyuryoNo(0) = i
					apintSyuryoNo(1) = agstrUriKihonM(i,0)
				end if
			end if
		next
		'終了時間
		if (agintBunsekiKbn = "0" and apintSyuryoNo(1) = "24") or (agintBunsekiKbn = "1" and apintSyuryoNo(1) = "48") then
		'24時間営業
			agintSyuryohour = agintKaishihour
			agintSyuryomin = agintKaishimin
		else
			if agintBunsekiKbn = "0" then
				apintSyuryoNo(0) = apintSyuryoNo(0) + 2
			else
				apintSyuryoNo(0) = apintSyuryoNo(0) + 1
			end if
			if apintSyuryoNo(0) > 47 then
				apintSyuryoNo(0) = apintSyuryoNo(0) - 47
			end if
			select case apintSyuryoNo(0)
			case 0
				agintSyuryohour = 0
				agintSyuryomin = 0
			case 1
				agintSyuryohour = 0
				agintSyuryomin = 30
			case else
				agintSyuryohour = apintSyuryoNo(0) \ 2
				if cint(apintSyuryoNo(0)) mod 2 <> 0 then
					agintSyuryomin = 30
				else
					agintSyuryomin = 0
				end if
			end select
		end if
		
	case SQL_DATA_NONE,SQL_DATA_DEL
		erase agstrUriKihonM
		redim preserve agstrUriKihonM(51,0)
		agintARank=""
		agintBRank=""
		agintTimeKbn=0
		agintBunsekiKbn = 0
		agintKaishihour = 0
		agintKaishimin = 0
		agintSyuryohour = 0
		agintSyuryomin = 0
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
		call asDisplayMsg(99)
		exit sub
	end select
	'M_時間帯
	'SQL文

	if aglngGyotaiCd="" or isNull(agstrUriKihonM(53,0)) then
		xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
			   "FROM M_時間帯 WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "ORDER BY 出力順"
	else
		xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
			   "FROM M_時間帯業態 WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "AND 業態CD = " & aglngGyotaiCd & " " & _
			   "ORDER BY 出力順"
	end if
	
	'検索データの取得
	apblnResultFlg = cfMkArraySearchData(xStr,agintJikanCnt,agstrJikanM,True)
	select case apblnResultFlg
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
		call asDisplayMsg(99)
		exit sub
	case else
		redim preserve agstrJikanM(5,9)
	end select
	
	if afDataGet_Syusei = false then
		exit sub
	end if
	
	call asEditHTML		'明細表示
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/07/02 Ver 001 業態基本マスタ対応  by 山村
'			　: 2009/10.09 Rev9.10.9 入力制御対応	by Seike
'************************************************************************
Dim xBRank
Dim xCRank
Dim xDisable
'Rev9.9.11
Dim xIdx	'Index変数
Dim xChk1	'CheckBox変数
Dim xChk2	
'by Seike

	On error Resume Next
	
	if agintARank="" then
		xBRank=""
		xCRank=""
	else
		xBRank=ccur(agintARank)+0.1
		xCRank=ccur(agintBRank)+0.1
	end if

	if isNull(agstrUriKihonM(53,0)) then
		xDisable="disabled"
	else
		xDisable=""
	end if
%>

<%if aglngGyotaiCd="" then		'企業基本%> 
<body onload="frmMeisai.txtARank.focus();afChgRank();LockTime(<%=agintBunsekiKbn%>);ControlSeigyoDate(<%=agintSeigyokbn%>)">
<%else							'業態基本%> 
<body onload="frmMeisai.txtARank.focus();afChgRank();LockTime(<%=agintBunsekiKbn%>);">
<%end if%>


<% if Request("hidGyotaiNM")<>"" then	%>
	<table><tr><td>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" >
		<tr height="24px">
			<td width="90px" align="center">
				<input type="button" name="btnDel" value="削除" style="width:80px" onclick="frmMeisai.hidPhase.value=9;frmMeisai.submit();" <%=xDisable%>></td>
			<td width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">業態設定</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>&nbsp;<%=Request("hidGyotaiNM")%>&nbsp;</td></tr>
		</table></td>
		<td align="left"><font color="red">※削除した場合は企業基本のマスタと同一設定になります</font></td></tr>
	</table>
<%	end if	%>		
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="400px">
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">
		<td width="120px" rowspan="3" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ＡＢＣランク</font></td>
		<td width="30px" align="center">Ａ</td>
		<td><table BORDER="0" CELLSPACING="0" CELLPADDING="0"  width="100%">
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<td width="25%" align="right">0 %</td>
				<td width="40%" align="center">～</td>         
				<td width="*" align="left" valign="center">
					<input type="text" name="txtARank" onblur="afChgRank();" onfocus="this.focus();" style="width:30px; height:90%; text-align:right" value="<%=agintARank%>"  maxlength="2">&nbsp;%</td></tr>  
			</table></td></tr>   
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">
		<td width="30px" align="center">Ｂ</td>
		<td><table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<td width="25%" align="right" id="idBRank"><%=xBRank%> %</td>
				<td width="40%" align="center">～</td>         
				<td width="*" align="left">
					<input type="text" name="txtBRank" onblur="afChgRank();" onfocus="this.focus();" style="width:30px; height:90%; text-align:right" value="<%=agintBRank%>"  maxlength="2">&nbsp;%</td></tr>  
			</table></td></tr>   
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">
		<td width="30px" align="center" >Ｃ</td>
		<td><table BORDER="0" CELLSPACING="0" CELLPADDING="0"  width="100%">
			<tr>
				<td width="25%" align="right" id="idCRank"><%=xCRank%> %</td>
				<td width="40%" align="center">～</td>         
				<td width="45%" align="left">&nbsp;&nbsp;100 %</td></tr>  
			</table></td></tr>   
	</table><br> 
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="400px">
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">出力時間区分</font></td>  
		<td><select name="selTimeKbn" size="1" style="HEIGHT: 90%;WIDTH: 90px;" >
<%	if cint(agintTimeKbn)=1 then	%>
			<option value="0">精算時間</option>
			<option value="1" selected>ｵｰﾀﾞｰ時間</option>	
<%	else	%>
			<option value="0" selected>精算時間</option>
			<option value="1">ｵｰﾀﾞｰ時間</option>				
<%	end if	%>
		</select></td></tr>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">分析時間単位</font></td>  
		<td><select name="selBunsekiKbn" size="1" style="HEIGHT: 90%;WIDTH: 90px;" onclick="LockTime(this.value);">  
<%	if cint(agintBunsekiKbn)=1 then		%>
			<option value="0">時間単位</option>
			<option value="1" selected>時分単位</option>	
<%	else	%>
			<option value="0" selected>時間単位</option>
			<option value="1">時分単位</option>				
<%	end if	%>
			</select></td></tr>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">端数値引処理</font></td>  
<%	if aglngGyotaiCd="" then		'企業基本%>
		<td>売上より減算
			<select name="selHasuKbn" size="1" style="HEIGHT: 90%;">
<%		if cint(agintHasu)=1 then	%>
			<option value="0">しない</option>
			<option value="1" selected>する</option>
<%		else		%>
			<option value="0" selected>しない</option>
			<option value="1">する</option>				
<%		end if		%>
		</select></td></tr>
<%	else	%>
		<td>&nbsp;
<%		if cint(agintHasu)=1 then	%>
			売上より減算する
<%		else	%>
			売上より減算しない
<%		end if
	end if		%>	

	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">開始時間</font></td>  
		<td><select name="selKaishihour" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%	call asTimeSet(agintKaishihour)	%>
			</select>時
			<select name="selKaishimin" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%	if agintKaishimin <> 30 then	%>
				<option value="0" selected>00</option><option value="30">30</option>		
<%	else	%>
				<option value="0">00</option><option value="30" selected>30</option>
<%	end if	%>
			</select>分
		</td></tr>
    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">終了時間</font></td>  
		<td><select name="selSyuryohour" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%	call asTimeSet(agintSyuryohour)	%>
		</select>時
		<select name="selSyuryomin" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%	if agintSyuryomin <> 30 then	%>
			<option value="0" selected>00</option><option value="30">30</option>		
<%	else	%>
			<option value="0">00</option><option value="30" selected>30</option>
<%	end if	%>
		</select>分
		</td></tr>
<%	if aglngGyotaiCd="" then		'企業基本%> 
     <tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー設定区分</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoMenuUpKbn" value="0" 
<%		if cint(agintMenuUpKbn) = 0 then
			Response.Write "checked"
		end if	%>
			>ローカル優先
			<input type="radio" name="rdoMenuUpKbn" value="1" 
<%		if cint(agintMenuUpKbn) = 1 then
			Response.Write "checked"
		end if	%>				
			>サーバー優先
		</td></tr>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">初期表示日付</font></td>  
		<td><select name="selDefDay" size="1" style="HEIGHT: 90%;">  
<%		if cint(agintDefDay)=1 then		%> 
				<option value="0">当日</option>
				<option value="1" selected>前日</option>	
<%		else	%>
				<option value="0" selected>当日</option>
				<option value="1">前日</option>				
<%		end if	%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗初期表示日付</font></td>  
		<td><select name="selTenDefDay" size="1" style="HEIGHT: 90%;" >  
<%		if cint(agintTenDefDay)=1 then	%>
				<option value="0">当日</option>
				<option value="1" selected>前日</option>	
<%		else	%>
				<option value="0" selected>当日</option>
				<option value="1">前日</option>				
<%		end if	%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">勤怠予定出力区分</font></td>  
		<td><select name="selKintaiYotei" size="1" style="HEIGHT: 90%;" >  
<%		if cint(agintKintaiYotei)=1 then	%>
			<option value="0">入力</option>
			<option value="1" selected>ｼﾌﾄ</option>
<%		else	%>
			<option value="0" selected>入力</option>
			<option value="1">ｼﾌﾄ</option>				
<%		end if
	else			'業態基本%> 
    <tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー設定区分</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
<%		if cint(agintMenuUpKbn) = 0 then
			Response.Write "ローカル優先"
		else
			Response.Write "サーバー優先"
		end if		%>
		</td></tr>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">初期表示日付</font></td>  
		<td>&nbsp;
<%		if cint(agintDefDay)=0 then	%>
			<font>当日</font>
<%		else	%>
			<font>前日</font>				
<%		end if	%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗初期表示日付</font></td>  
		<td>&nbsp;
<%		if cint(agintTenDefDay)=0 then	%>
			<font>当日</font>
<%		else	%>
			<font>前日</font>
<%		end if	%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
      <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">勤怠予定出力区分</font></td>  
      <td>&nbsp;
<%		if cint(agintKintaiYotei)=0 then	%>
			<font>入力</font>
<%		else	%>
			<font>ｼﾌﾄ</font>				
<%		end if
	end if	%>
<%'■Rev9.10.9■%>
<%	if aglngGyotaiCd="" then		'企業基本%> 
	<%'■入力制御区分■%>
	<%
		if agintSeigyokbn = "1" then
			xChk1=""
			xChk2="checked"
		else
			xChk1="checked"
			xChk2=""
		end if
	%>
	     <tr height="24px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力制御区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="rdoSeigyoKbn" value="0" <%=xChk1%> 
				onClick="ControlSeigyoDate(0)">制御なし
				<input type="radio" name="rdoSeigyoKbn" value="1" <%=xChk2%> 
				onClick="ControlSeigyoDate(1)">日数指定
			</td>
		</tr>
	<%'■入力制御日数■%>
	    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
			<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力制御日数</font></td>
			<td>
	<%if agintSeigyokbn = "0" then%>
	<div id="divNOSeigyoDate">
		入力制御なし
	</div>
	<div id="divSeigyoDate">
			<select name="selSeigyoDate" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
			<%for xidx=0 to 99%>
				<%if cstr(xidx) = "0" then%>
				<option value="<%=xidx%>" selected><%=xidx%></option>
				<%else%>
				<option value="<%=xidx%>"><%=xidx%></option>
				<%end if%>
			<%next%>
			</select>日
	</div>
	<%else%>
	<div id="divNOSeigyoDate">
		入力制御なし
	</div>
	<div id="divSeigyoDate">
			<select name="selSeigyoDate" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
			<%for xidx=0 to 99%>
				<%if cstr(xidx) = cstr(agintSeigyoDate) then%>
					<option value="<%=xidx%>" selected><%=xidx%></option>
				<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
				<%end if%>
			<%next%>
			</select>日
	</div>
	<%end if%>
			</td></tr>
<%'■Rev10.26■	add-sta%>
	<%'■入力可能時刻■%>
	    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
			<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力可能時刻</font></td>
			<td>
	<%if agintSeigyokbn = "0" then%>
	<div id="divNOSeigyoTime">
		入力制御なし
	</div>
	<div id="divSeigyoTime">
			<select name="selSeigyoHour" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
			<%for xidx=0 to 23%>
				<%if cstr(xidx) = "0" then%>
				<option value="<%= "0" & xidx%>" selected><%="0" & xidx%></option>
				<%else%>
					<%if len(xidx)=1 then%>
					<option value="<%= "0" & xidx%>"><%="0" & xidx%></option>
					<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
					<%end if%>
				<%end if%>
			<%next%>
			</select>時
			<select name="selSeigyoMin" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
				<option value="00" selected>00</option>
				<option value="30">30</option>
			</select>分
	</div>
	<%else%>
	<div id="divNOSeigyoTime">
		入力制御なし
	</div>
	<div id="divSeigyoTime">
			<select name="selSeigyoHour" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
			<%for xidx=0 to 23%>
				<%if cint(xidx) = cint(agintSeigyoHour) then%>
				<option value="<%=cstr(agintSeigyoHour)%>" selected><%=cstr(agintSeigyoHour)%></option>
				<%else%>
					<%if len(xidx)=1 then%>
					<option value="<%= "0" & xidx%>"><%="0" & xidx%></option>
					<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
					<%end if%>
				<%end if%>
			<%next%>
			</select>時
			<select name="selSeigyoMin" size="1" style="HEIGHT: 90%;WIDTH: 40px;">
			<%if cstr(agintSeigyoMin) ="00" then%>
				<option value="00" selected>00</option>
				<option value="30">30</option>
			<%else%>
				<option value="00">00</option>
				<option value="30" selected>30</option>
			<%end if%>
			</select>分
	</div>
	<%end if%>
			</td>
		</tr>
<%'by Seike	add-end%>
<%	else			'業態基本%>
	<%'■入力制御区分■%>
	     <tr height="24px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力制御区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
	<%	if agintSeigyokbn = "1" then%>
				<font> 日数指定</font>
	<%	else%>
				<font> 制御なし</font>
	<%	end if%>
			</td>
		</tr>
	<%'■入力制御日数■%>
	    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
			<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力制御日数</font></td>
			<td>&nbsp;
	<%if agintSeigyokbn = "1" then%>
			<font> <%=cstr(agintSeigyoDate)%>日</font>
	<%else%>
			<font> 入力制御なし</font>
	<%end if%>
			</td>
		</tr>
	<%'■入力可能時刻■%>
	    <tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="24px">  
			<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">入力可能時刻</font></td>
			<td>&nbsp;
	<%if agintSeigyokbn = "1" then%>
			<font> <%=cstr(agintSeigyoHour) & "時" & cstr(agintSeigyoMin)%>分</font>
	<%else%>
			<font> 入力制御なし</font>
	<%end if%>
			</td>
		</tr>
<%end if%>
<%'■by seike■%>
	</td></tr></table>
	<br>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="550px">
	<tr height="22px">
		<td width="550px" colspan="4" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">時間帯</font></td></tr>
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="100px" align="center"><font color="white">出力順</font></td>
		<td width="200px" align="center"><font color="white">時間帯名称</font></td>
		<td width="150px" align="center"><font color="white">開始時間</font></td>
		<td width="150px" align="center"><font color="white">終了時間</font></td></tr>	
<%	for agintIdx=1 to 10	%>
	<tr height="24px">
		<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white"><%=agintIdx%></font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtTimeNm" style="width:200px; height:90% text-align:left" onfocus="this.focus();" value="<%=agstrJikanM(3,agintIdx-1)%>" maxlength="20"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selSTime">	
<%		call asTimeSet(agstrJikanM(1,agintIdx-1))	%>
		</select>時
		<select name="selSTimeMin" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%		if agstrJikanM(4,agintIdx-1) <> "30" then%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if%>
		</select>分</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selETime">	
<%		call asTimeSet(agstrJikanM(2,agintIdx-1))	%>
		</select>時
		<select name="selETimeMin" size="1" style="HEIGHT: 90%;WIDTH: 40px;" >  
<%		if agstrJikanM(5,agintIdx-1) <> "30" then	%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else	%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if	%>
		</select>分</td></tr>		
<%	next	%>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
	</table></form></center>
</body>

</html>

<%
end sub
%>

<%
Sub asTimeSet(apintTime)
'************************************************************************
'*  関数名　　: asTimeSet
'*  版数　　　: 001
'*  機能概要　: 時間コンボHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 001 版数を001とする  by 山村
'************************************************************************
	if apintTime="" then apintTime=0
	for agintIdx2=0 to 23
		if cint(apintTime)=cint(agintIdx2) then	
%>			<option value="<%=agintIdx2%>" selected><%=right("0" & agintIdx2,2)%></option>	<%
		else
%>			<option value="<%=agintIdx2%>"><%=right("0" & agintIdx2,2)%></option>	<%
		end if		 
	next
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 9
		apstrMsg = "削除が終了しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body onload="parent.fraList.frmList.submit();parent.fraCommand.afSetUpdEna(0);">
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

